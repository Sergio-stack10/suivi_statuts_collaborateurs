// Moteur de conversion de la page : il fait tourner l'outil Python dans le navigateur.
//
// Ce code est incorporé tel quel dans la page (index.html) et sert aussi d'essai hors
// navigateur. Il ne dépend que de « loadPyodide », fourni par le moteur Pyodide.

function creerMoteur(chargerPyodide, sourceOutil, sourceGlue, notifier) {
  "use strict";
  var etat = { pyodide: null, promesse: null };

  // Le moteur n'est chargé qu'une fois par visite ; les appels suivants attendent le même
  // chargement.
  function demarrer() {
    if (!etat.promesse) {
      etat.promesse = (async function () {
        notifier("Chargement du moteur de conversion (environ 6 Mo, une seule fois par navigateur)…");
        var pyodide = await chargerPyodide();
        notifier("Préparation de l'outil…");
        var dossier = "/tmp/suivi_statuts_web";
        pyodide.FS.mkdirTree(dossier);
        pyodide.FS.writeFile(dossier + "/suivi_statuts_collaborateurs.py", sourceOutil);
        pyodide.FS.writeFile(dossier + "/glue_web.py", sourceGlue);
        pyodide.runPython(
          "import sys\n" +
          "if " + JSON.stringify(dossier) + " not in sys.path:\n" +
          "    sys.path.insert(0, " + JSON.stringify(dossier) + ")\n" +
          "import glue_web");
        etat.pyodide = pyodide;
        return pyodide;
      })();
    }
    etat.promesse.catch(function () { etat.promesse = null; });   // un nouvel essai reste possible
    return etat.promesse;
  }

  // Les résultats Python arrivent comme des références (« PyProxy ») : la chaîne JSON est convertie
  // d'emblée, les octets du classeur sont convertis en tableau d'octets JavaScript puis libérés.
  function lireOctets(reference) {
    if (reference instanceof Uint8Array) {
      return reference;
    }
    var octets = reference.toJs();
    reference.destroy();
    return octets;
  }

  // Convertit un fichier : « donnees » est un Uint8Array, « nomFichier » le nom affiché.
  // Rend { resume: objet, classeur: Uint8Array } ou { erreur: texte, detail: texte }.
  async function convertir(donnees, nomFichier, ordreStatuts, modeDuree) {
    var pyodide = await demarrer();
    notifier("Conversion en cours…");
    pyodide.globals.set("__donnees", donnees);
    pyodide.globals.set("__nom", String(nomFichier || ""));
    pyodide.globals.set("__ordre", String(ordreStatuts || "alpha"));
    pyodide.globals.set("__mode", String(modeDuree || "heure"));
    var brut = pyodide.runPython("glue_web.convertir_pour_la_page(__donnees, __nom, __ordre, __mode)");
    var resume = JSON.parse(brut[0]);
    var classeur = brut[1] == null ? null : lireOctets(brut[1]);   // null ou absent si erreur
    brut.destroy();
    ["__donnees", "__nom", "__ordre", "__mode"].forEach(function (nom) { pyodide.globals.delete(nom); });
    return resume.erreur ? resume : { resume: resume, classeur: classeur };
  }

  return { convertir: convertir };
}
