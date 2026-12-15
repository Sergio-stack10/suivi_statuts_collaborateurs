#!/usr/bin/env python3
"""Construit la page web « index.html » à partir du modèle et de l'outil Python.

La page obtenue est autonome : elle incorpore, en texte, l'outil de conversion
« suivi_statuts_collaborateurs.py », la colle « glue_web.py » qui l'adapte à la page et le
moteur JavaScript « moteur_web.js ». Elle s'ouvre telle quelle dans un navigateur et se publie
sans construction sur un hébergement de fichiers statiques (Cloudflare Pages, par exemple).

Le modèle, la colle et le moteur JavaScript sont lus dans le dossier de ce script. Par défaut,
l'outil Python est cherché à côté de ce dossier (« ../suivi_statuts_collaborateurs.py ») et la
page est écrite à côté de lui aussi (« ../index.html »).

Usage : python3 construire_page_web.py [--outil FICHIER] [--sortie FICHIER] [--moteur ADRESSE]

  --outil FICHIER     outil Python à incorporer (par défaut ../suivi_statuts_collaborateurs.py) ;
  --sortie FICHIER    page à écrire (par défaut ../index.html) ;
  --moteur ADRESSE    adresse du dossier qui contient le moteur Python (Pyodide). Par défaut,
                      celle du réseau de diffusion jsDelivr ; indiquer « moteur/ » pour que la
                      page le demande au site lui-même (voir le README, section « Version web »).
"""
import argparse
import json
import pathlib
import subprocess
import sys

DOSSIER = pathlib.Path(__file__).resolve().parent
MODELE = DOSSIER / "modele_page.html"
GLUE = DOSSIER / "glue_web.py"
MOTEUR_JS = DOSSIER / "moteur_web.js"
MOTEUR_DISTANT = "https://cdn.jsdelivr.net/pyodide/v314.0.8/full/"

# Chaque marqueur est remplacé par le contenu du fichier indiqué.
MARQUEURS = {
    "/*@@OUTIL@@*/": (DOSSIER.parent / "suivi_statuts_collaborateurs.py", True),
    "/*@@GLUE@@*/": (GLUE, True),
    "/*@@MOTEUR@@*/": (MOTEUR_JS, False),
}
# Adresse du dossier qui contient le moteur Python ; elle remplace une chaîne littérale.
MARQUEUR_ADRESSE = '"/*@@MOTEUR_URL@@*/"'


def chaine_javascript(texte):
    """Source Python sous forme de chaîne littérale JavaScript (syntaxe JSON).

    Tous les caractères non ASCII sont écrits \\uXXXX, de même que « < » : le navigateur ne peut
    alors pas trouver dans le code Python une fin de balise <script>, et les caractères U+2028 et
    U+2029, valides en JSON mais pas dans une chaîne JavaScript, sont neutralisés.
    """
    return json.dumps(texte, ensure_ascii=True).replace("<", "\\u003c")


def scripts_en_ligne(page):
    """Contenu des balises <script> de la page, dans leur ordre d'apparition."""
    decoupe = page.split("<script>")
    return [bloc.split("</script>", 1)[0] for bloc in decoupe[1:]]


def verifier_syntaxe_scripts(page):
    """Fait vérifier la syntaxe de chaque script de la page par Node, s'il est disponible."""
    try:
        import shutil
        noeud = shutil.which("node")
        if not noeud:
            return "node absent : syntaxe des scripts non vérifiée"
        for numero, script in enumerate(scripts_en_ligne(page), 1):
            resultat = subprocess.run([noeud, "--check"], input=script, universal_newlines=True,
                                      capture_output=True)
            if resultat.returncode != 0:
                raise SystemExit("Script %d incorrect :\n%s" % (numero, resultat.stderr))
        return "syntaxe des %d scripts vérifiée par node" % len(scripts_en_ligne(page))
    except ImportError:
        return "shutil absent : syntaxe des scripts non vérifiée"


def analyser_arguments():
    parseur = argparse.ArgumentParser(
        description="Construit la page web index.html à partir du modèle et de l'outil Python.")
    parseur.add_argument("--outil", help="outil Python à incorporer (par défaut ../suivi_statuts_collaborateurs.py)")
    parseur.add_argument("--sortie", help="page à écrire (par défaut ../index.html)")
    parseur.add_argument("--moteur", default=MOTEUR_DISTANT,
                         help="adresse du dossier du moteur Python, terminée par une barre oblique "
                              "(par défaut %s)" % MOTEUR_DISTANT)
    arguments = parseur.parse_args()
    # Les noms des fichiers du moteur sont ajoutés à cette adresse : elle doit se terminer par
    # une barre oblique.
    if not arguments.moteur.endswith("/"):
        arguments.moteur += "/"
    return arguments


def main():
    arguments = analyser_arguments()
    sortie = pathlib.Path(arguments.sortie).resolve() if arguments.sortie else DOSSIER.parent / "index.html"
    if arguments.outil:
        MARQUEURS["/*@@OUTIL@@*/"] = (pathlib.Path(arguments.outil).resolve(), True)

    page = MODELE.read_text(encoding="utf-8")
    incorporees = {}
    for marqueur, (chemin, en_chaine) in MARQUEURS.items():
        source = chemin.read_text(encoding="utf-8")
        if "</script" in source.lower():
            raise SystemExit("%s contient une fin de balise script : incorporation impossible" % chemin)
        # Les sources Python remplacent une chaîne littérale (« "marqueur" ») ; le moteur
        # JavaScript remplace le marqueur seul, car il est incorporé tel quel.
        cible = '"' + marqueur + '"' if en_chaine else marqueur
        if page.count(cible) != 1:
            raise SystemExit("marqueur %s absent ou répété dans le modèle" % marqueur)
        incorporees[chemin] = chaine_javascript(source) if en_chaine else source
        page = page.replace(cible, incorporees[chemin])

    if page.count(MARQUEUR_ADRESSE) != 1:
        raise SystemExit("marqueur de l'adresse du moteur absent ou répété dans le modèle")
    page = page.replace(MARQUEUR_ADRESSE, json.dumps(arguments.moteur))

    for marqueur in list(MARQUEURS) + [MARQUEUR_ADRESSE.strip('"')]:
        if marqueur in page:
            raise SystemExit("marqueur %s non remplacé" % marqueur)

    sortie.parent.mkdir(parents=True, exist_ok=True)
    sortie.write_text(page, encoding="utf-8")

    # Relecture : chaque source incorporée doit figurer une fois, identique au fichier d'origine.
    lue = sortie.read_text(encoding="utf-8")
    if len(scripts_en_ligne(lue)) != 2:
        raise SystemExit("la page devrait contenir deux scripts")
    for chemin, attendu in incorporees.items():
        if lue.count(attendu) != 1:
            raise SystemExit("la source incorporée pour %s est absente ou répétée" % chemin)

    print("Page écrite : %s (%d octets)" % (sortie, len(lue.encode("utf-8"))))
    print("Outil incorporé : %s" % MARQUEURS["/*@@OUTIL@@*/"][0])
    print("Moteur Python demandé à : %s" % arguments.moteur)
    print(verifier_syntaxe_scripts(lue))


if __name__ == "__main__":
    main()
