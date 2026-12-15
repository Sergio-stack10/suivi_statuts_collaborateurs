# Code exécuté dans le navigateur, autour de l'outil de conversion.
#
# L'outil (« suivi_statuts_collaborateurs.py ») est chargé tel quel, comme un module. Le fichier
# déposé par l'utilisateur est écrit dans le disque virtuel du navigateur, converti par la
# fonction « convertir » de l'outil, puis le classeur produit est relu. Un résumé du tableau de
# suivi est rendu à la page pour affichage.

import json
import os
import traceback

DOSSIER = "/tmp/suivi_statuts_web"


def _texte(chiffre, outil):
    """Valeur d'une ligne « Chiffres de la conversion », telle qu'elle est affichée dans le classeur."""
    if chiffre.nature in ("duree", "ecart"):
        return outil.formater_hms(chiffre.valeur)
    if isinstance(chiffre.valeur, bool):
        return "oui" if chiffre.valeur else "non"
    return str(chiffre.valeur)


def resumer(modele, outil):
    """Contenu du tableau de suivi et des points d'attention, prêt à être affiché par la page."""
    points = []
    for point in modele.points:
        points.append({
            "libelle": point.libelle,
            "precision": point.precision,
            "numero": point.numero,
            "iris_id": point.iris_id,
            "nom": point.nom,
            "date": outil.formater_date(point.date),
            "statut": point.statut,
            "debut": outil.formater_hms(point.debut),
            "fin": outil.formater_hms(point.fin),
            "duree": outil.formater_hms(point.duree),
        })
    return {
        "fichier": modele.fichier,
        "format_entree": modele.format_entree,
        "format_libelle": outil.LIBELLES_FORMATS.get(modele.format_entree, modele.format_entree),
        "periode": modele.periode,
        "champs_identite": list(modele.champs_identite),
        "entetes_identite": [outil.LIBELLES_IDENTITE[champ] for champ in modele.champs_identite],
        "statuts": list(modele.statuts),
        "agents": [{
            "cle": agent.cle,
            "identite": [outil.texte_identite(agent, champ) for champ in modele.champs_identite],
            "durees": [agent.durees.get(statut, 0) for statut in modele.statuts],
            "total": agent.total,
        } for agent in modele.agents],
        "totaux_statuts": [modele.totaux_statuts[statut] for statut in modele.statuts],
        "total_general": modele.total_general,
        "marques": [[agent, statut] for agent, statut in sorted(modele.marques)],
        "points": points,
        "chiffres": [{"libelle": chiffre.libelle, "valeur": _texte(chiffre, outil),
                      "nature": chiffre.nature} for chiffre in modele.chiffres],
    }


def convertir_pour_la_page(donnees, nom_fichier, ordre_statuts="alpha", mode_duree="heure"):
    """Convertit un fichier d'extraction reçu par la page.
    Renvoie (résumé au format JSON, classeur .xlsx en octets), ou (erreur au format JSON, None)."""
    import suivi_statuts_collaborateurs as outil
    try:
        if hasattr(donnees, "to_py"):          # tableau d'octets venant de JavaScript
            donnees = donnees.to_py()
        donnees = bytes(donnees)
        nom = os.path.basename((nom_fichier or "").replace("\\", "/")) or "extraction.xls"
        os.makedirs(DOSSIER, exist_ok=True)
        chemin_entree = os.path.join(DOSSIER, nom)
        chemin_sortie = os.path.join(DOSSIER, "suivi_statuts_web.xlsx")
        with open(chemin_entree, "wb") as flux:
            flux.write(donnees)
        try:
            # La fonction « convertir » de l'outil écrit le classeur et rend le tableau de suivi.
            modele = outil.convertir(chemin_entree, chemin_sortie, ordre_statuts, mode_duree)
            resume = resumer(modele, outil)
            with open(chemin_sortie, "rb") as flux:
                classeur = flux.read()
        finally:
            for chemin in (chemin_entree, chemin_sortie):
                if os.path.exists(chemin):
                    os.remove(chemin)
    except outil.ErreurConversion as exc:
        return json.dumps({"erreur": str(exc)}, ensure_ascii=False), None
    except Exception:
        return json.dumps({
            "erreur": "Erreur inattendue pendant la conversion.",
            "detail": traceback.format_exc(),
        }, ensure_ascii=False), None
    return json.dumps(resume, ensure_ascii=False), classeur
