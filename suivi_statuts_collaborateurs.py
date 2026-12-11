#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
suivi_statuts_collaborateurs.py
===============================

Convertisseur : extraction d'activités -> tableau de suivi des statuts des
collaborateurs, dans un classeur Excel (.xlsx).

L'extraction en entrée contient une ligne par plage de statut (un
collaborateur dans un statut, d'une heure de début à une heure de fin) avec
les colonnes Date, IRIS ID, Agent's name, Agent's team, Project, Activity,
Start time, Stop time, DURATION.

Le classeur produit contient trois feuilles :

  « Suivi statuts »  une ligne par collaborateur (IRIS ID, nom, équipe,
                    projet), une colonne par statut, dans chaque case la
                    durée passée dans ce statut au format hh:mm:ss, plus un
                    total par collaborateur et un total par statut ;
  « Détail »         l'extraction source mise en forme, une ligne par plage
                    de statut, dans le même ordre que le fichier source ;
  « Contrôle »       la traçabilité de la conversion et les points
                    d'attention relevés dans le fichier source.

Utilisation :
    python suivi_statuts_collaborateurs.py extraction.xls
    python suivi_statuts_collaborateurs.py extraction.xls -o sortie.xlsx
    python suivi_statuts_collaborateurs.py extraction.csv --ordre duree
    python suivi_statuts_collaborateurs.py extraction.xls --duree texte

Lancé sans aucun argument (double-clic sur le script), l'outil ouvre une
boîte de dialogue pour choisir le fichier à convertir.

Formats d'entrée reconnus (d'après le contenu du fichier, pas son extension,
car les extractions « .xls » de la plateforme sont en réalité du XML) :
  - classeur XML « Excel 2003 »,
  - .xlsx,
  - tableau HTML enregistré en .xls (bouton « Exporter vers Excel »),
  - .csv / .tsv,
  - .xls binaire (demande le module xlrd ; sinon, l'enregistrer en .xlsx).

Le classeur .xlsx est écrit et lu directement, avec la seule bibliothèque de
Python : aucune installation n'est nécessaire. Python 3.8 ou plus.
"""

from __future__ import annotations

import argparse
import base64
import csv
import datetime as dt
import math
import os
import posixpath
import re
import subprocess
import sys
import tempfile
import traceback
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
import zlib
from collections import OrderedDict, defaultdict
from dataclasses import dataclass, field
from html.parser import HTMLParser
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Set, Tuple


def adapter_sorties() -> None:
    """Une console ou un fichier redirigé ne connaît pas toujours tous les accents : les
    caractères non représentables sont remplacés au lieu de provoquer une erreur d'encodage."""
    for flux in (sys.stdout, sys.stderr):
        if hasattr(flux, "reconfigure"):
            try:
                flux.reconfigure(errors="replace")
            except (ValueError, OSError):      # sortie déjà fermée ou non reconfigurable
                pass


adapter_sorties()

# ============================================================================
#  1. Constantes et petits utilitaires
# ============================================================================

NOM_OUTIL = "Suivi des statuts des collaborateurs"
VERSION_OUTIL = "1.2.0"

SECONDES_PAR_JOUR = 86400
DERNIERE_SECONDE_DU_JOUR = SECONDES_PAR_JOUR - 1
# Une plage de statut tenue aussi longtemps sans interruption est signalée
# dans la feuille « Contrôle » (la durée reste comptée telle quelle).
SEUIL_PLAGE_LONGUE = 12 * 3600
# Écart maximal toléré entre la durée indiquée et l'écart entre les heures.
TOLERANCE_ECART = 1

FORMAT_DUREE = "[hh]:mm:ss"      # heures cumulées, sans rebouclage à 24 h
FORMAT_HEURE = "hh:mm:ss"
FORMAT_DATE = "DD/MM/YYYY"

LIBELLE_PLAGE_LONGUE = "Plage de %d h ou plus" % (SEUIL_PLAGE_LONGUE // 3600)
LIBELLE_LIMITES_JOURNEE = "Plage aux limites de la journée"
LIBELLE_FIN_AVANT_DEBUT = "Heure de fin avant heure de début"
LIBELLE_DUREE_ECART = "Durée différente de l'écart entre les heures"
LIBELLE_CHEVAUCHEMENT = "Chevauchement de deux plages"
LIBELLE_DUREE_RECALCULEE = "Durée recalculée d'après les heures"


class ErreurConversion(Exception):
    """Erreur signalée à l'utilisateur : la conversion s'arrête sans écrire de fichier."""


_ESPACES_PARTICULIERS = str.maketrans({
    "\xa0": " ", "\u202f": " ", "\u2007": " ",      # espaces insécables
    "\u200b": "", "\ufeff": "",                     # caractères de largeur nulle et marque d'ordre d'octets
    "\t": " ", "\r": " ", "\n": " ",                # tabulations et sauts de ligne
})


def nettoyer_texte(valeur: Any) -> str:
    """Valeur d'une cellule ramenée à un texte propre : espaces insécables, tabulations
    et espaces multiples réduits à une espace, texte encadré supprimé.
    Renvoie une chaîne vide pour une cellule vide."""
    if valeur is None:
        return ""
    if isinstance(valeur, bool):
        return "Oui" if valeur else "Non"
    if isinstance(valeur, float) and valeur.is_integer() and abs(valeur) < 1e15:
        valeur = int(valeur)
    if isinstance(valeur, dt.datetime):
        valeur = "%02d/%02d/%04d %02d:%02d:%02d" % (
            valeur.day, valeur.month, valeur.year, valeur.hour, valeur.minute, valeur.second)
    elif isinstance(valeur, dt.date):
        valeur = "%02d/%02d/%04d" % (valeur.day, valeur.month, valeur.year)
    elif isinstance(valeur, dt.time):
        valeur = "%02d:%02d:%02d" % (valeur.hour, valeur.minute, valeur.second)
    return " ".join(str(valeur).translate(_ESPACES_PARTICULIERS).split())


def normaliser_en_tete(texte: str) -> str:
    """Clé de comparaison d'un en-tête : minuscules, sans accents ni ponctuation,
    pour que « Agent’s name », « agent's name » et « Nom de l'agent » se reconnaissent
    quelle que soit la graphie. Exemple : « Agent’s name » -> « agent s name »."""
    sans_accents = "".join(
        caractere for caractere in unicodedata.normalize("NFKD", nettoyer_texte(texte))
        if not unicodedata.combining(caractere))
    return " ".join(re.sub(r"[^0-9a-z]+", " ", sans_accents.lower()).split())


def formater_hms(secondes: Optional[int]) -> str:
    """Durée en secondes -> texte hh:mm:ss (« 08:21:40 » ; au-delà de 24 h les heures
    continuent d'être cumulées : « 456:28:45 »)."""
    if secondes is None:
        return ""
    secondes = int(round(secondes))
    return "%02d:%02d:%02d" % (secondes // 3600, secondes // 60 % 60, secondes % 60)


def formater_date(date_: Optional[dt.date]) -> str:
    if date_ is None:
        return ""
    return "%02d/%02d/%04d" % (date_.day, date_.month, date_.year)


def cle_tri(texte: str) -> Tuple[str, str]:
    """Clé de tri qui ignore la casse et les accents (« é » se range comme « e »)."""
    sans_accents = "".join(
        caractere for caractere in unicodedata.normalize("NFKD", texte)
        if not unicodedata.combining(caractere))
    return sans_accents.casefold(), texte.casefold()


def largeur_texte(texte: str) -> float:
    """Largeur approximative d'un texte, en unités de largeur de colonne Excel
    (police Calibri 11 : une unité correspond environ à la largeur d'un chiffre)."""
    largeur = 0.0
    for caractere in texte:
        if caractere in "iljtfr.,;:'|!()[]{} ":
            largeur += 0.5
        elif caractere in "MW@%":
            largeur += 1.6
        elif caractere in "mw":
            largeur += 1.5
        elif caractere.isupper():
            largeur += 1.2
        elif caractere.isdigit():
            largeur += 1.0
        else:
            largeur += 0.95
    return largeur


def largeur_colonne(textes: Iterable[str], minimum: float = 8.0, maximum: float = 60.0) -> float:
    """Largeur de colonne adaptée au texte le plus large à afficher, avec une marge de
    sécurité de 8 % pour qu'aucun texte ne soit rogné."""
    plus_large = max((largeur_texte(texte) for texte in textes), default=0.0)
    return min(maximum, max(minimum, round(plus_large * 1.08 + 1.6, 1)))


def hauteur_texte(texte: str, largeur: float) -> float:
    """Hauteur d'une ligne dont le texte revient à la ligne dans une plage fusionnée de la
    largeur donnée (15 points par ligne, marge de 12 % pour les mots qui ne se coupent pas)."""
    par_ligne = max(8.0, largeur - 2.0)
    return max(1, math.ceil(largeur_texte(texte) * 1.12 / par_ligne)) * 15 + 6


# ============================================================================
#  2. Classeur .xlsx : lecture et écriture avec la seule bibliothèque de Python
# ============================================================================
# Un fichier .xlsx est une archive ZIP de fichiers XML. Cette section compose et décompose
# cette archive : rien d'autre que Python n'est nécessaire pour produire le classeur de
# sortie ou en lire un en entrée.

ES_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
BALISE = "{%s}" % ES_NS        # préfixe des balises du contenu d'un classeur (« row », « c »…)
RELATION = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
ORIGINE_DATES = dt.datetime(1899, 12, 30)      # date du numéro de série 0 d'Excel (calendrier de 1900)
PAPIER_A4 = 9                                   # numéro du format de papier A4 dans un classeur
# Limites d'Excel : au-delà, il refuse d'ouvrir le classeur.
LONGUEUR_TEXTE_MAXIMALE = 32767                 # caractères dans une case
LARGEUR_COLONNE_MAXIMALE = 255.0                # unités de largeur d'une colonne
HAUTEUR_LIGNE_MAXIMALE = 409.0                  # points (hauteur d'une ligne)
MOTIF_REFERENCE = re.compile(r"([A-Za-z]{1,3})([0-9]+)")
CARACTERES_INTERDITS_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")


def lettre_colonne(indice: int) -> str:
    """Numéro de colonne -> lettre : 1 -> « A », 26 -> « Z », 27 -> « AA »."""
    lettres = ""
    while indice > 0:
        indice, reste = divmod(indice - 1, 26)
        lettres = chr(65 + reste) + lettres
    return lettres


def indice_colonne(lettres: str) -> int:
    """Lettre(s) de colonne -> numéro : « AA » -> 27."""
    indice = 0
    for caractere in lettres.upper():
        indice = indice * 26 + ord(caractere) - 64
    return indice


def convertir_reference(reference: str) -> Tuple[int, int]:
    """Référence de cellule « B12 » ou « $B$12 » -> (numéro de ligne, numéro de colonne)."""
    trouve = MOTIF_REFERENCE.fullmatch(reference.strip().replace("$", ""))
    if not trouve:
        raise ValueError("référence de cellule inconnue : %s" % reference)
    return int(trouve.group(2)), indice_colonne(trouve.group(1))


def couleur_argb(couleur: Any) -> Optional[str]:
    """Couleur donnée en « RRVVBB » -> valeur écrite dans le fichier, « FFRRVVBB » (FF :
    couleur opaque). Renvoie None sans couleur."""
    if couleur is None:
        return None
    texte = str(couleur).lstrip("#").strip().upper()
    if re.fullmatch(r"[0-9A-F]{6}", texte):
        return "FF" + texte
    return texte if re.fullmatch(r"[0-9A-F]{8}", texte) else None


# ---- Styles : chaque réglage est un objet immuable, comparable par sa valeur ----

@dataclass(frozen=True)
class Police:
    """Police d'une case : nom, taille en points, gras, italique et couleur (« RRVVBB »)."""
    nom: str = "Calibri"
    taille: float = 11
    gras: bool = False
    italique: bool = False
    couleur: Optional[str] = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "couleur", couleur_argb(self.couleur))


@dataclass(frozen=True)
class Aplat:
    """Fond d'une case : « uni » (de la couleur donnée), « aucun » ou « gris125 » (les deux
    fonds réservés par le format, toujours rangés en tête de la liste)."""
    motif: str = "aucun"
    couleur: Optional[str] = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "couleur", couleur_argb(self.couleur))


@dataclass(frozen=True)
class Trait:
    """Trait d'un côté d'une bordure : style du format (« thin », « medium »…) et couleur."""
    style: Optional[str] = None
    couleur: Optional[str] = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "couleur", couleur_argb(self.couleur))


@dataclass(frozen=True)
class Bordure:
    """Bordure d'une case : un trait pour chacun des côtés que l'on veut tracer."""
    gauche: Trait = Trait()
    droite: Trait = Trait()
    haut: Trait = Trait()
    bas: Trait = Trait()


@dataclass(frozen=True)
class Alignement:
    """Position du texte dans la case. Sens : left, center ou right ; hauteur : top, center ou
    bottom. Avec retour_ligne, un texte plus large que la case revient à la ligne."""
    horizontal: Optional[str] = None
    vertical: Optional[str] = None
    retour_ligne: bool = False


class Case:
    """Une case d'une feuille : sa valeur et son style. Une date est un objet date ou datetime
    de Python, une durée la fraction de jour correspondante, comme dans Excel."""
    __slots__ = ("valeur", "police", "aplat", "alignement", "bordure", "format_nombre")

    def __init__(self) -> None:
        self.valeur: Any = None
        self.police: Optional[Police] = None
        self.aplat: Optional[Aplat] = None
        self.alignement: Optional[Alignement] = None
        self.bordure: Optional[Bordure] = None
        self.format_nombre: Optional[str] = None      # format de nombre d'Excel (« [hh]:mm:ss »…)


class HauteurLigne:
    def __init__(self) -> None:
        self.hauteur: Optional[float] = None


class LargeurColonne:
    def __init__(self) -> None:
        self.largeur: Optional[float] = None


class Reglages(dict):
    """Réglages des lignes (ou des colonnes) d'une feuille : le réglage d'une ligne se crée
    à sa première utilisation (« feuille.hauteurs[4].hauteur = 28 »)."""

    def __init__(self, fabrique: Callable[[], Any]) -> None:
        super().__init__()
        self.fabrique = fabrique

    def __missing__(self, cle: Any) -> Any:
        reglage = self.fabrique()
        self[cle] = reglage
        return reglage


class AffichageFeuille:
    def __init__(self) -> None:
        self.grille: bool = True                  # quadrillage affiché à l'écran


class ProprietesFeuille:
    def __init__(self) -> None:
        self.couleur_onglet: Optional[str] = None


class MiseEnPage:
    """Réglages d'impression d'une feuille. Avec ajuster_a_la_page, le tableau tient dans
    ajuster_largeur page(s) de large et ajuster_hauteur page(s) de haut (0 : pas de limite)."""

    def __init__(self) -> None:
        self.orientation: str = "portrait"        # portrait ou landscape
        self.papier: Optional[int] = None         # numéro du format de papier (PAPIER_A4…)
        self.ajuster_a_la_page: bool = False
        self.ajuster_largeur: int = 1
        self.ajuster_hauteur: int = 1


class FeuilleXlsx:
    """Feuille de calcul en cours de composition : cases, hauteurs de lignes, largeurs de
    colonnes, plages fusionnées et réglages d'affichage et d'impression."""

    def __init__(self, titre: str) -> None:
        self.titre = titre
        self.cases: Dict[Tuple[int, int], Case] = {}
        self.fusions: List[Tuple[int, int, int]] = []      # (ligne, première colonne, dernière colonne)
        self.hauteurs: Dict[int, HauteurLigne] = Reglages(HauteurLigne)
        self.largeurs: Dict[int, LargeurColonne] = Reglages(LargeurColonne)
        self.affichage = AffichageFeuille()
        self.proprietes = ProprietesFeuille()
        self.mise_en_page = MiseEnPage()
        self.lignes_a_repeter: Optional[Tuple[int, int]] = None     # lignes d'en-tête répétées à l'impression
        self.volets: Optional[str] = None                           # première case libre des volets (« D5 »)
        self.filtre: Optional[str] = None                           # plage du filtre automatique (« B4:T52 »)

    def case(self, ligne: int, colonne: int) -> Case:
        """Case de la feuille, créée si elle n'existe pas encore."""
        cle = (ligne, colonne)
        case = self.cases.get(cle)
        if case is None:
            case = self.cases[cle] = Case()
        return case

    def __getitem__(self, reference: str) -> Case:
        return self.case(*convertir_reference(reference))

    def fusionner(self, ligne: int, colonne_debut: int, colonne_fin: int) -> None:
        """Réunit en une seule case les cases d'une même ligne."""
        if colonne_fin > colonne_debut and (ligne, colonne_debut, colonne_fin) not in self.fusions:
            self.fusions.append((ligne, colonne_debut, colonne_fin))


class ProprietesClasseur:
    """Auteur, titre et sujet du classeur, affichés dans les propriétés du fichier."""

    def __init__(self) -> None:
        self.auteur = ""
        self.titre = ""
        self.sujet = ""


class ClasseurXlsx:
    """Classeur .xlsx en cours de composition."""

    def __init__(self) -> None:
        self.feuilles: List[FeuilleXlsx] = []
        self.onglet_actif = 0
        self.proprietes = ProprietesClasseur()

    def ajouter_feuille(self, titre: str) -> FeuilleXlsx:
        """Ajoute une feuille à la suite des autres et la renvoie."""
        if (not titre or len(titre) > 31 or re.search(r"[\[\]:*?/\\]", titre)
                or any(feuille.titre.lower() == titre.lower() for feuille in self.feuilles)):
            raise ValueError("nom de feuille refusé : %s" % titre)
        feuille = FeuilleXlsx(titre)
        self.feuilles.append(feuille)
        return feuille

    def ecrire(self, chemin: str) -> None:
        """Écrit le classeur dans un fichier .xlsx (archive ZIP de fichiers XML)."""
        entete = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        with zipfile.ZipFile(chemin, "w", zipfile.ZIP_DEFLATED) as archive:
            for nom, contenu in composer_classeur(self):
                # Un caractère illisible dans le fichier source (résidu d'encodage) est remplacé
                # plutôt que de rendre le fichier XML invalide.
                archive.writestr(nom, (entete + contenu).encode("utf-8", "replace"))


# ---- Composition des fichiers XML de l'archive ----

class TableStyles:
    """Polices, fonds, bordures, alignements et formats de nombre réellement utilisés dans
    le classeur, chacun rangé une seule fois ; une case désigne sa combinaison de réglages
    par un numéro de style."""

    def __init__(self) -> None:
        self.polices: List[Police] = [Police()]
        self.aplats: List[Aplat] = [Aplat("aucun"), Aplat("gris125")]
        self.bordures: List[Bordure] = [Bordure()]
        self.formats: List[str] = []
        # (numéro de format, police, aplat, bordure, alignement) ; le style 0 est la case standard.
        self.styles: List[Tuple[Any, ...]] = [(0, 0, 0, 0, None)]
        self.numeros: Dict[Tuple[Any, ...], int] = {self.styles[0]: 0}

    @staticmethod
    def rang(liste: List[Any], element: Any) -> int:
        """Rang d'un réglage dans sa liste, où il est ajouté s'il manque."""
        try:
            return liste.index(element)
        except ValueError:
            liste.append(element)
            return len(liste) - 1

    def indice(self, case: Case) -> int:
        """Numéro de style d'une case."""
        numero_format = 0
        if case.format_nombre and case.format_nombre != "General":
            numero_format = 164 + self.rang(self.formats, case.format_nombre)
        style = (numero_format,
                 self.rang(self.polices, case.police) if case.police else 0,
                 self.rang(self.aplats, case.aplat) if case.aplat else 0,
                 self.rang(self.bordures, case.bordure) if case.bordure else 0,
                 case.alignement)
        if style not in self.numeros:
            self.numeros[style] = len(self.styles)
            self.styles.append(style)
        return self.numeros[style]


def echapper_xml(texte: str, dans_attribut: bool = False) -> str:
    """Caractères réservés d'un fichier XML remplacés par leur entité ; les caractères de
    commande, interdits par XML, sont retirés."""
    texte = CARACTERES_INTERDITS_XML.sub("", texte)
    texte = texte.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return texte.replace('"', "&quot;") if dans_attribut else texte


def texte_nombre(nombre: float) -> str:
    """Écriture d'un nombre dans le fichier : « 516 » ou « 0.05065972222222222 »."""
    if isinstance(nombre, int):
        return "%d" % nombre
    if nombre == int(nombre) and abs(nombre) < 1e15:
        return "%d" % int(nombre)
    return repr(nombre)


def numero_serie(valeur: Any) -> float:
    """Date, date-heure ou heure -> numéro de série d'Excel (jours écoulés depuis l'origine)."""
    if isinstance(valeur, dt.datetime):
        return (valeur - ORIGINE_DATES).total_seconds() / SECONDES_PAR_JOUR
    if isinstance(valeur, dt.date):
        return float((valeur - ORIGINE_DATES.date()).days)
    return (valeur.hour * 3600 + valeur.minute * 60 + valeur.second) / SECONDES_PAR_JOUR   # dt.time


def xml_case(case: Case, reference: str, style: int) -> str:
    """Une case telle qu'elle s'écrit dans une feuille : référence, style et valeur."""
    debut = '<c r="%s" s="%d"' % (reference, style)
    valeur = case.valeur
    if valeur is None or valeur == "":
        return debut + "/>"
    if isinstance(valeur, str):
        if len(valeur) > LONGUEUR_TEXTE_MAXIMALE:
            valeur = valeur[:LONGUEUR_TEXTE_MAXIMALE]
        return debut + ' t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % echapper_xml(valeur)
    if isinstance(valeur, bool):
        return debut + ' t="b"><v>%d</v></c>' % valeur
    if isinstance(valeur, (dt.date, dt.datetime, dt.time)):
        nombre: Any = numero_serie(valeur)
    elif isinstance(valeur, (int, float)) and (isinstance(valeur, int) or math.isfinite(valeur)):
        nombre = valeur
    else:
        # Un texte est écrit tel quel ; un nombre non calculable (division par zéro…) aussi.
        return debut + ' t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % echapper_xml(
            str(valeur)[:LONGUEUR_TEXTE_MAXIMALE])
    return debut + ' t="n"><v>%s</v></c>' % texte_nombre(nombre)


def xml_police(police: Police, rang: int) -> str:
    """Une police telle qu'elle s'écrit dans le fichier. Sans couleur donnée, la police prend la
    couleur du texte du thème, comme le fait Excel (noire par défaut, dite « automatique »)."""
    morceaux = ["<font>"]
    if police.gras:
        morceaux.append("<b/>")
    if police.italique:
        morceaux.append("<i/>")
    morceaux.append('<sz val="%s"/>' % texte_nombre(police.taille))
    if police.couleur:
        morceaux.append('<color rgb="%s"/>' % police.couleur)
    else:
        morceaux.append('<color theme="1"/>')
    morceaux.append('<name val="%s"/><family val="2"/>' % echapper_xml(police.nom, dans_attribut=True))
    if rang == 0:
        # La police standard, liée à la police « mineure » du thème comme dans tout classeur Excel.
        morceaux.append('<scheme val="minor"/>')
    morceaux.append("</font>")
    return "".join(morceaux)


def xml_aplat(aplat: Aplat) -> str:
    if aplat.motif == "uni":
        fond = '<patternFill patternType="solid"><fgColor rgb="%s"/><bgColor indexed="64"/></patternFill>' % (
            aplat.couleur or "FFFFFFFF")
    elif aplat.motif == "gris125":
        fond = '<patternFill patternType="gray125"/>'
    else:
        fond = "<patternFill/>"
    return "<fill>%s</fill>" % fond


def xml_bordure(bordure: Bordure) -> str:
    morceaux = ["<border>"]
    for nom, trait in (("left", bordure.gauche), ("right", bordure.droite),
                       ("top", bordure.haut), ("bottom", bordure.bas)):
        if trait.style:
            morceaux.append('<%s style="%s"><color rgb="%s"/></%s>' % (
                nom, echapper_xml(trait.style, dans_attribut=True), trait.couleur or "FF000000", nom))
        else:
            morceaux.append("<%s/>" % nom)
    morceaux.append("<diagonal/></border>")
    return "".join(morceaux)


def xml_styles(table: TableStyles) -> str:
    """Le fichier « styles.xml » : formats de nombre, polices, fonds, bordures et la liste des
    combinaisons de réglages utilisées par les cases."""
    morceaux = ['<styleSheet xmlns="%s">' % ES_NS]
    if table.formats:
        morceaux.append("<numFmts count=\"%d\">%s</numFmts>" % (len(table.formats), "".join(
            '<numFmt numFmtId="%d" formatCode="%s"/>' % (164 + rang, echapper_xml(code, dans_attribut=True))
            for rang, code in enumerate(table.formats))))
    for balise, liste, xml_element in (("fonts", table.polices, lambda rang: xml_police(table.polices[rang], rang)),
                                       ("fills", table.aplats, lambda rang: xml_aplat(table.aplats[rang])),
                                       ("borders", table.bordures, lambda rang: xml_bordure(table.bordures[rang]))):
        morceaux.append('<%s count="%d">%s</%s>' % (
            balise, len(liste), "".join(xml_element(rang) for rang in range(len(liste))), balise))
    morceaux.append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
    combinaisons = []
    for numero_format, police, aplat, bordure, alignement in table.styles:
        attributs = ['numFmtId="%d"' % numero_format, 'fontId="%d"' % police, 'fillId="%d"' % aplat,
                     'borderId="%d"' % bordure]
        if numero_format:
            attributs.append('applyNumberFormat="1"')
        if police:
            attributs.append('applyFont="1"')
        if aplat:
            attributs.append('applyFill="1"')
        if bordure:
            attributs.append('applyBorder="1"')
        attributs.append('xfId="0"')
        if alignement is None:
            combinaisons.append("<xf %s/>" % " ".join(attributs))
            continue
        attributs.append('applyAlignment="1"')
        reglages = "".join(
            ' %s="%s"' % (nom, valeur) for nom, valeur in (
                ("horizontal", alignement.horizontal), ("vertical", alignement.vertical),
                ("wrapText", "1" if alignement.retour_ligne else None)) if valeur)
        combinaisons.append("<xf %s><alignment%s/></xf>" % (" ".join(attributs), reglages))
    morceaux.append('<cellXfs count="%d">%s</cellXfs>' % (len(combinaisons), "".join(combinaisons)))
    morceaux.append('<cellStyles count="1"><cellStyle name="Standard" xfId="0" builtinId="0"/></cellStyles>')
    morceaux.append('<dxfs count="0"/>')
    morceaux.append('<tableStyles count="0" defaultTableStyle="TableStyleMedium2" '
                    'defaultPivotStyle="PivotStyleLight16"/>')
    morceaux.append("</styleSheet>")
    return "".join(morceaux)


def xml_feuille(feuille: FeuilleXlsx, table: TableStyles, selectionnee: bool) -> str:
    """Le fichier XML d'une feuille : réglages, colonnes, cases, plages fusionnées, impression."""
    lignes: Dict[int, List[int]] = {}
    for ligne, colonne in feuille.cases:
        lignes.setdefault(ligne, []).append(colonne)
    for ligne, reglage in feuille.hauteurs.items():
        if reglage.hauteur is not None:
            lignes.setdefault(ligne, [])
    morceaux = ['<worksheet xmlns="%s">' % ES_NS]

    reglages = []
    if feuille.proprietes.couleur_onglet:
        reglages.append('<tabColor rgb="%s"/>' % couleur_argb(feuille.proprietes.couleur_onglet))
    if feuille.mise_en_page.ajuster_a_la_page:
        reglages.append('<pageSetUpPr fitToPage="1"/>')
    if reglages:
        morceaux.append("<sheetPr>%s</sheetPr>" % "".join(reglages))
    if lignes:
        colonnes = [colonne for _, colonne in feuille.cases]
        morceaux.append('<dimension ref="%s%d:%s%d"/>' % (
            lettre_colonne(min(colonnes)), min(lignes), lettre_colonne(max(colonnes)), max(lignes)))

    attributs = ' tabSelected="1"' if selectionnee else ""
    if not feuille.affichage.grille:
        attributs += ' showGridLines="0"'
    vue = "<sheetView%s workbookViewId=\"0\">" % attributs
    if feuille.volets:
        ligne, colonne = convertir_reference(feuille.volets)
        decoupes = [decalage for decalage in (colonne - 1, ligne - 1) if decalage]
        actif = {2: "bottomRight", 1: ("bottomLeft" if ligne > 1 else "topRight")}[len(decoupes)]
        partage = "".join(' %s="%d"' % (nom, decalage) for nom, decalage in zip(("xSplit", "ySplit"), (colonne - 1, ligne - 1)) if decalage)
        vue += '<pane%s topLeftCell="%s" activePane="%s" state="frozen"/>' % (partage, feuille.volets, actif)
        vue += '<selection pane="%s" activeCell="%s" sqref="%s"/>' % (actif, feuille.volets, feuille.volets)
    morceaux.append("<sheetViews>%s</sheetView></sheetViews>" % vue)
    morceaux.append('<sheetFormatPr defaultRowHeight="15"/>')

    if any(reglage.largeur is not None for reglage in feuille.largeurs.values()):
        morceaux.append("<cols>%s</cols>" % "".join(
            '<col min="%d" max="%d" width="%s" customWidth="1"/>' % (
                indice, indice, texte_nombre(min(max(reglage.largeur, 0.0), LARGEUR_COLONNE_MAXIMALE)))
            for indice, reglage in sorted(feuille.largeurs.items()) if reglage.largeur is not None))

    morceaux.append("<sheetData>")
    for numero in sorted(lignes):
        hauteur = feuille.hauteurs.get(numero)
        attributs = ""
        if hauteur is not None and hauteur.hauteur is not None:
            attributs = ' ht="%s" customHeight="1"' % texte_nombre(
                min(max(hauteur.hauteur, 0.0), HAUTEUR_LIGNE_MAXIMALE))
        cases = "".join(
            xml_case(feuille.cases[(numero, colonne)], "%s%d" % (lettre_colonne(colonne), numero),
                     table.indice(feuille.cases[(numero, colonne)]))
            for colonne in sorted(lignes[numero]))
        morceaux.append('<row r="%d"%s>%s</row>' % (numero, attributs, cases))
    morceaux.append("</sheetData>")

    if feuille.filtre:
        morceaux.append('<autoFilter ref="%s"/>' % feuille.filtre)
    if feuille.fusions:
        morceaux.append('<mergeCells count="%d">%s</mergeCells>' % (
            len(feuille.fusions), "".join('<mergeCell ref="%s%d:%s%d"/>' % (
                lettre_colonne(debut), ligne, lettre_colonne(fin), ligne)
                for ligne, debut, fin in feuille.fusions)))
    morceaux.append('<pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>')
    mise_en_page = feuille.mise_en_page
    reglages = ['orientation="%s"' % mise_en_page.orientation]
    if mise_en_page.papier is not None:
        reglages.append('paperSize="%d"' % mise_en_page.papier)
    if mise_en_page.ajuster_a_la_page:
        reglages += ['fitToHeight="%d"' % mise_en_page.ajuster_hauteur,
                     'fitToWidth="%d"' % mise_en_page.ajuster_largeur]
    morceaux.append("<pageSetup %s/>" % " ".join(reglages))
    morceaux.append("</worksheet>")
    return "".join(morceaux)


def reference_absolue(reference: str) -> str:
    """« B4:T52 » -> « $B$4:$T$52 », comme dans les noms réservés d'Excel."""
    return MOTIF_REFERENCE.sub(lambda trouve: "$%s$%s" % trouve.groups(), reference)


def xml_classeur(classeur: ClasseurXlsx) -> str:
    """Le fichier « workbook.xml » : liste des feuilles, lignes d'en-tête à répéter à
    l'impression et plages des filtres automatiques."""
    morceaux = ['<workbook xmlns="%s" xmlns:r="%s"><workbookPr/>' % (ES_NS, RELATION[1:-1]),
                '<bookViews><workbookView activeTab="%d"/></bookViews><sheets>' % classeur.onglet_actif]
    morceaux += ['<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (
        echapper_xml(feuille.titre, dans_attribut=True), rang, rang)
                 for rang, feuille in enumerate(classeur.feuilles, start=1)]
    morceaux.append("</sheets>")
    noms = []
    for rang, feuille in enumerate(classeur.feuilles):
        nom_feuille = "'" + feuille.titre.replace("'", "''") + "'!"
        if feuille.lignes_a_repeter:
            noms.append('<definedName name="_xlnm.Print_Titles" localSheetId="%d">%s$%d:$%d</definedName>' % (
                rang, nom_feuille, feuille.lignes_a_repeter[0], feuille.lignes_a_repeter[1]))
        if feuille.filtre:
            noms.append('<definedName name="_xlnm._FilterDatabase" localSheetId="%d" hidden="1">%s%s</definedName>' % (
                rang, nom_feuille, reference_absolue(feuille.filtre)))
    if noms:
        morceaux.append("<definedNames>%s</definedNames>" % "".join(noms))
    morceaux.append("</workbook>")
    return "".join(morceaux)


# Thème d'Office (couleurs et polices de la mise en forme) que contient tout classeur Excel :
# le fichier « theme1.xml », compressé pour tenir sur quelques lignes.
THEME_OFFICE = zlib.decompress(base64.b85decode("".join((
    "c-rk+TXWht6n^io(0FI|Z5JEc1lrOWY@pq3(`FL3JAD*JU^TMkkwp^z{T|ssEZ?AA(xkiL0o#(k?_6|rj%0X^U&@d~1l>g}PG91o",
    "5lWf7>~zuqnsNF&Pe=@XOD-ZT;ZdwQ3xRKGyoy+-Ynr`IglTM`7)NAid|EDPK+sH48gE`8^m@xbVel2pRJCQT0TWk2Cb@_-^8ReZ",
    ";@a9hWzXp*^_f67m<<h(zu>nsawiSMa4Ml=Xqef@=<GQ<8VOJ^d5E$=H_bjeU4bCeu&dLF)qKxqO`XBnxU5ZA)20PJnN0kNRhC|a",
    ";~)T!TFn&Bv~PJO4N9OrO^YVJ>6%V0O;sDanP%X5o;#?cu`4uAGfm&@IiqeJjZ>j<TYTe<e7{#m<5p;T%{0@qLC>kB=@n=~M&s*d",
    "5*4-OK+_-qSaSBRouv;f{ZjPnDAlrGcKe06<gq-k5+nSTiz$rLq%$mOjN~REOB?{s$I)C+e6K+^ir~VKQeTiZ_bIhd8VH)mq48&e",
    "A;sK}{q>i->9jk3m0fN770Pc+)nJ>Rv%Q|>SKrRBqv@+QA@6X!DhcrhV@qNEGsnz?jQmL^#B(k85LsFxbG^Q&u+G%A4`F2q+jG54",
    "?%6muvez>w>N*&WomQ@q!1E&4j7B6yAIUAc<PkWvO${;^-wB<Cm}*cQ0;CNwk)ek8xWTLy;1PYcJ`2d-t%$elubMqqp;$}WhIk)F",
    "8seOD=5f((`+KEE(e`z`I-r+W7Xg<T-?Xabmtt$OPGI@cRv~^!G*d1Z1Q}kDm`J4h_%$JI_%D=d^K(uE!Bf7J=nF+2rtOZL(YdTg",
    "zoQXM^adY@Ce5SgpOME|tH3e2(IK$5F>4h<m^KS<@mk`j-6|ZhBIE;>VXGlm8xd#|mr4kx6=57r79>qu!JouNGwD5s%-$YZ=WG+{",
    "5FzPxE93*_ya*ZdYd^$M(ry=x!y@R9^cq$QMi*SR>&Nvqte#<FaeO$UK2svUGdcZ5S7CiHs-CsbOK7F`sd`A`qv|1}P!ON%;Zv@M",
    "BiOO9Z>fR@0sqn3H^%Gug1|a|E`86X@456nq0)CSBYk7R(~DbvjNBa&?@x`<p+n=6GIk|5jC@G-I+=o<iz)Qpx905`-~K$Cgm9~w",
    ")v3h-awTxqhy<5^QyE@`I02n3qa<OKYP#%OQNmL=h8ucUvr^@8`D-o;F3$$J`fDhi56g4D$j8}c{lLu7o!pYT9i?xh3APe_Dl_b}",
    "$1=mp8Bb(~<sNB=djdQ1mQt9h%^_?JA>V;Ey>4zDEKkhHLWOB5$amrV^kO^>@q%oF+&a#ymVN5z=>PlRDA+NuAIpwYM0wE==U7AB",
    "M+tNDP?%?xrlx2p+PJoouo&Hf;cnM8P=J%6v4k@i+(rq=OI3lzY!wfUK#KA*sVzdsJHO=m29K5;Z`KWKbbCX&%V-mk$}vvEoH!d*",
    "_AZNST-9|QH6;)0tIk7PVfU?{)r$P7Cc?>bNdj3L<%O=2=)9*c-}AL3;woI+qB&cOOAOv|^5wXoDQpS5y9WW8+}W;Fy|UD2rt<F=",
    "H3=;L<%A_6-qzKAbH2&xsw-lze|Z*aOula}`RJj1Xa7LoxzE0Ps=nLi4iXc4QE@~7ry_xoN)AJV3mI}KcS%Ttser>&or&ND1j$S}",
    "05KkCS3zz{g>(NqUdCS$%iusKFX;*i3Po6kf{+Wj_4l_)wYs(2`YeHMg;X+R)fdV`NsW8v<c6@BO6EN^O$G{g#i^QiHGD(BmYVh4",
    "I$uryw`Wnu{DFrb%>?I^XE>+r3|H8Q4Iazd6L03bM^0PUeZb9pf@O%*7wo5~2pBOc=Bxesj9<dKL;DvW2(rm<{cURBH_pLF{i;<;",
    "wi5BPoPh5`vTy#(uSW{8W*-}Cruige&8-PF_j@Bvwbj*&>~I<t-h!%z%0JuG4ru-rG#ry9UNf0?wyoq&3heLxdjqV{v1fSm;vY7E",
    "Syu",
    )))).decode("utf-8")


def composer_classeur(classeur: ClasseurXlsx) -> List[Tuple[str, str]]:
    """Fichiers XML de l'archive .xlsx, dans l'ordre où ils y sont rangés."""
    if not classeur.feuilles:
        raise ErreurConversion("Le classeur ne contient aucune feuille.")
    styles = TableStyles()
    feuilles = [xml_feuille(feuille, styles, rang == classeur.onglet_actif)
                for rang, feuille in enumerate(classeur.feuilles)]
    type_relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    type_feuille = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
    types = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
             '<Default Extension="xml" ContentType="application/xml"/>']
    types += ['<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="%s"/>' % (rang, type_feuille)
              for rang in range(1, len(feuilles) + 1)]
    types += ['<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-'
              'officedocument.spreadsheetml.sheet.main+xml"/>',
              '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-'
              'officedocument.spreadsheetml.styles+xml"/>',
              '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-'
              'officedocument.theme+xml"/>',
              '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-'
              'package.core-properties+xml"/>']
    relations = ['<Relationship Id="rId%d" Type="%sworksheet" Target="worksheets/sheet%d.xml"/>' % (
        rang, type_relation, rang) for rang in range(1, len(feuilles) + 1)]
    relations += ['<Relationship Id="rId%d" Type="%sstyles" Target="styles.xml"/>' % (
        len(feuilles) + 1, type_relation),
        '<Relationship Id="rId%d" Type="%stheme" Target="theme/theme1.xml"/>' % (len(feuilles) + 2, type_relation)]
    instant = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    proprietes = classeur.proprietes
    return [
        ("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">%s</Types>'
         % "".join(types)),
        ("_rels/.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
         '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
         'officeDocument" Target="xl/workbook.xml"/>'
         '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/'
         'metadata/core-properties" Target="docProps/core.xml"/></Relationships>'),
    ] + [("xl/worksheets/sheet%d.xml" % rang, contenu) for rang, contenu in enumerate(feuilles, start=1)] + [
        ("xl/workbook.xml", xml_classeur(classeur)),
        ("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
         'relationships">%s</Relationships>' % "".join(relations)),
        ("xl/styles.xml", xml_styles(styles)),
        ("xl/theme/theme1.xml", THEME_OFFICE),
        ("docProps/core.xml", '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/'
         'metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" '
         'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
         '<dc:creator>%s</dc:creator><cp:lastModifiedBy>%s</cp:lastModifiedBy>'
         '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
         '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified>'
         '<dc:title>%s</dc:title><dc:subject>%s</dc:subject></cp:coreProperties>' % (
             echapper_xml(proprietes.auteur), echapper_xml(proprietes.auteur), instant, instant,
             echapper_xml(proprietes.titre), echapper_xml(proprietes.sujet))),
    ]


# ============================================================================
#  3. Lecture du fichier source
# ============================================================================

Ligne = Tuple[int, List[Any]]       # numéro de ligne dans la feuille, valeurs des cellules
Feuille = Tuple[str, List[Ligne]]

MAGIE_ARCHIVE_ZIP = b"PK\x03\x04"
MAGIE_CLASSEUR_BINAIRE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

LIBELLES_FORMATS = {
    "xml": "Classeur XML « Excel 2003 »",
    "xlsx": "Classeur .xlsx",
    "xls": "Classeur .xls (format binaire)",
    "html": "Tableau HTML enregistré en .xls",
    "csv": "Fichier texte CSV",
}


def detecter_format(chemin: str) -> str:
    """Reconnaît le format réel du fichier d'après son contenu."""
    with open(chemin, "rb") as flux:
        debut = flux.read(65536)
    if debut.startswith(MAGIE_ARCHIVE_ZIP):
        return "xlsx"
    if debut.startswith(MAGIE_CLASSEUR_BINAIRE):
        return "xls"
    texte = debut.lstrip(b"\xef\xbb\xbf\r\n \t").lower()
    tableau_html = b"<table" in texte and b"<workbook" not in texte
    if texte.startswith((b"<!doctype html", b"<html", b"<table")) or (
            texte.startswith(b"<?xml") and tableau_html):
        return "html"
    if texte.startswith(b"<?xml") or b"<workbook" in texte:
        return "xml"
    return "csv"


def nom_balise(balise: str) -> str:
    """Nom local d'une balise XML, sans son espace de noms."""
    return balise.rsplit("}", 1)[-1]


def attribut(element: ET.Element, nom: str) -> Optional[str]:
    """Valeur d'un attribut recherché par son nom local, quel que soit son espace de noms."""
    for cle, valeur in element.attrib.items():
        if nom_balise(cle) == nom:
            return valeur
    return None


def valeur_cellule_xml(cellule: ET.Element) -> Any:
    """Valeur d'une cellule d'un classeur XML « Excel 2003 »."""
    for enfant in cellule:
        if nom_balise(enfant.tag) != "Data":
            continue
        texte = "".join(enfant.itertext())
        if not texte.strip():
            return None
        nature = attribut(enfant, "Type") or "String"
        if nature == "Number":
            try:
                return float(texte)
            except ValueError:
                return texte
        if nature == "Boolean":
            return texte.strip().lower() in ("1", "true")
        if nature == "DateTime":
            try:
                return dt.datetime.fromisoformat(texte.strip())
            except ValueError:
                return texte
        return texte
    return None


def lire_classeur_xml(chemin: str) -> List[Feuille]:
    """Lit un classeur XML « Excel 2003 » ( SpreadsheetML ), avec seulement la bibliothèque standard."""
    try:
        racine = ET.parse(chemin).getroot()
    except ET.ParseError as exc:
        raise ErreurConversion("Le fichier est annoncé comme du XML mais ne peut pas être lu (%s)." % exc)
    feuilles: List[Feuille] = []
    try:
        for element_feuille in racine.iter():
            if nom_balise(element_feuille.tag) != "Worksheet":
                continue
            nom = attribut(element_feuille, "Name") or "Feuille %d" % (len(feuilles) + 1)
            lignes: List[Ligne] = []
            for element_table in element_feuille.iter():
                if nom_balise(element_table.tag) != "Table":
                    continue
                numero = 0
                for rangee in element_table:
                    if nom_balise(rangee.tag) != "Row":
                        continue
                    numero = int(attribut(rangee, "Index") or numero + 1)
                    valeurs: List[Any] = []
                    prochaine = 0
                    for cellule in rangee:
                        if nom_balise(cellule.tag) != "Cell":
                            continue
                        index = attribut(cellule, "Index")
                        if index is not None:
                            prochaine = int(index) - 1
                        valeurs.extend([None] * (prochaine - len(valeurs)))
                        valeurs.append(valeur_cellule_xml(cellule))
                        fusion = int(attribut(cellule, "MergeAcross") or 0)
                        valeurs.extend([None] * fusion)
                        prochaine += 1 + fusion
                    if any(valeur is not None for valeur in valeurs):
                        lignes.append((numero, valeurs))
            feuilles.append((nom, lignes))
    except (ValueError, TypeError) as exc:
        raise ErreurConversion("La structure du classeur XML est inattendue (%s)." % exc)
    return feuilles


FORMATS_DE_DATE_INTEGRES = frozenset(
    list(range(14, 23)) + list(range(27, 37)) + list(range(45, 48)) + list(range(50, 59)))
MOTIF_FORMAT_CUMUL = re.compile(r"\[[hms]+\]", re.IGNORECASE)
JETONS_DE_DATE = {"d", "dd", "ddd", "dddd", "m", "mm", "mmm", "mmmm", "y", "yy", "yyyy", "h", "hh",
                  "s", "ss", "am", "pm", "a", "p", "g", "gg"}


def format_de_date(code: str) -> bool:
    """Vrai si un format de nombre affiche une date ou une heure (« jj/mm/aaaa », « hh:mm:ss »…) :
    ses mots sont alors tous des lettres de date (d, m, y, h, s), hors textes entre guillemets."""
    texte = re.sub(r'"[^"]*"', "", code)          # textes entre guillemets
    texte = re.sub(r"\[[^\]]*\]", "", texte)      # couleurs, conditions, heures cumulées
    texte = re.sub(r"\\.", "", texte)             # caractères échappés
    jetons = re.findall(r"[A-Za-z]+", texte)
    return bool(jetons) and all(jeton.lower() in JETONS_DE_DATE for jeton in jetons)


FORMAT_DATE_INTEGRE = "dd/mm/yyyy"   # tient lieu de code aux formats de date intégrés à Excel


def formats_des_cases(contenu: bytes) -> Dict[int, Optional[str]]:
    """À chaque numéro de style de case, le format de nombre qui l'accompagne (None : « Standard »).
    Les formats de date et d'heure intégrés à Excel sont repérés par leur numéro."""
    formats: Dict[int, Optional[str]] = {}
    racine = ET.fromstring(contenu)
    codes = {int(element.get("numFmtId")): element.get("formatCode")
             for element in racine.iter(BALISE + "numFmt")}
    combinaisons = racine.find(BALISE + "cellXfs")
    if combinaisons is not None:
        for numero, combinaison in enumerate(combinaisons):
            identifiant = int(combinaison.get("numFmtId") or 0)
            formats[numero] = (codes.get(identifiant)
                               or (FORMAT_DATE_INTEGRE if identifiant in FORMATS_DE_DATE_INTEGRES else None))
    return formats


def valeur_case_xlsx(case: ET.Element, chaines: List[str], format_nombre: Optional[str],
                     origine: dt.datetime) -> Any:
    """Valeur d'une case d'un fichier .xlsx. Les dates et heures y sont des numéros : ils sont
    convertis d'après le format de nombre de la case ; une durée cumulée (« [hh]:mm:ss »)
    donne un timedelta, comme dans Excel."""
    nature = case.get("t") or "n"
    if nature == "inlineStr":
        return "".join(texte.text or "" for texte in case.iter(BALISE + "t"))
    element = case.find(BALISE + "v")
    if element is None or element.text is None:
        return None                 # case sans valeur, ou formule dont le résultat n'est pas mémorisé
    texte = element.text
    if nature == "s":
        try:
            return chaines[int(texte)]
        except (IndexError, ValueError):
            return None
    if nature == "b":
        return texte.strip() == "1"
    if nature in ("str", "e"):      # résultat texte d'une formule, ou code d'erreur (« #N/A »)
        return texte
    try:
        nombre = float(texte)
    except ValueError:
        return texte
    if nombre.is_integer() and abs(nombre) < 1e15:
        nombre = int(nombre)
    if format_nombre and nombre >= 0:
        if MOTIF_FORMAT_CUMUL.search(format_nombre):
            return dt.timedelta(seconds=round(nombre * SECONDES_PAR_JOUR))
        if format_de_date(format_nombre):
            seconde = round(nombre * SECONDES_PAR_JOUR)
            if nombre < 1:
                return (dt.datetime(2000, 1, 1) + dt.timedelta(seconds=seconde)).time()
            return origine + dt.timedelta(seconds=seconde)
    return nombre


def lire_classeur_xlsx(chemin: str) -> List[Feuille]:
    """Lit un classeur .xlsx (archive ZIP de fichiers XML) avec la seule bibliothèque standard.
    Une formule rend sa valeur mémorisée ; une case vide ou une formule sans résultat donne None."""
    try:
        with zipfile.ZipFile(chemin) as archive:
            noms = set(archive.namelist())
            if "xl/workbook.xml" not in noms:
                genre = ("il est au format OpenDocument (.ods)" if "mimetype" in noms and b"opendocument"
                         in archive.read("mimetype") else "sa structure n'est pas celle d'un classeur Excel")
                raise ErreurConversion(
                    "Ce fichier est une archive ZIP mais pas un classeur .xlsx : %s. "
                    "L'enregistrer au format .xlsx depuis Excel ou LibreOffice, puis le convertir." % genre)
            classeur = ET.fromstring(archive.read("xl/workbook.xml"))
            relations = {relation.get("Id"): relation.get("Target") or ""
                         for relation in ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))}
            chaines: List[str] = []
            if "xl/sharedStrings.xml" in noms:
                chaines = ["".join(texte.text or "" for texte in item.iter(BALISE + "t"))
                           for item in ET.fromstring(archive.read("xl/sharedStrings.xml"))]
            formats = formats_des_cases(archive.read("xl/styles.xml")) if "xl/styles.xml" in noms else {}
            origine = (dt.datetime(1904, 1, 1)
                       if attribut(classeur.find(BALISE + "workbookPr"), "date1904") == "1" else ORIGINE_DATES)
            feuilles: List[Feuille] = []
            for element in classeur.iter(BALISE + "sheet"):
                cible = relations.get(element.get(RELATION + "id"), "")
                chemin_feuille = (cible.lstrip("/") if cible.startswith("/")
                                  else posixpath.normpath(posixpath.join("xl", cible)))
                if chemin_feuille not in noms:
                    raise ErreurConversion("La feuille « %s » de ce classeur .xlsx est introuvable dans "
                                           "l'archive." % element.get("name"))
                lignes: List[Ligne] = []
                # Les lignes sont numérotées d'après leur attribut « r » ; sans lui, dans l'ordre du fichier.
                for numero, rangee in enumerate(
                        ET.fromstring(archive.read(chemin_feuille)).iter(BALISE + "row"), start=1):
                    valeurs: List[Any] = []
                    for case in rangee:
                        if case.tag != BALISE + "c":
                            continue
                        reference = MOTIF_REFERENCE.match(case.get("r") or "")
                        colonne = indice_colonne(reference.group(1)) if reference else len(valeurs) + 1
                        valeurs.extend([None] * (colonne - 1 - len(valeurs)))
                        valeurs.append(valeur_case_xlsx(
                            case, chaines, formats.get(int(case.get("s") or 0)), origine))
                    if any(valeur is not None and valeur != "" for valeur in valeurs):
                        lignes.append((int(rangee.get("r") or numero), valeurs))
                feuilles.append((element.get("name") or "Feuille %d" % (len(feuilles) + 1), lignes))
    except ErreurConversion:
        raise
    except (OSError, KeyError, ET.ParseError, ValueError, zipfile.BadZipFile) as exc:
        raise ErreurConversion("Le fichier .xlsx ne peut pas être ouvert (%s)." % exc)
    return feuilles


def valeur_cellule_xls(cellule: Any, mode_date: int) -> Any:
    """Valeur d'une cellule d'un classeur .xls binaire. Les dates et les heures y sont des
    numéros : ils sont convertis en date et heure Python."""
    import xlrd
    nature = cellule.ctype
    if nature in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_ERROR):
        return None
    if nature == xlrd.XL_CELL_DATE:
        try:
            return xlrd.xldate_as_datetime(cellule.value, mode_date)
        except (OverflowError, ValueError):      # numéro trop grand pour être une date
            return None
    return cellule.value      # texte, nombre ou booléen


def lire_classeur_xls(chemin: str) -> List[Feuille]:
    """Lit un classeur .xls au format binaire, si le module xlrd est installé."""
    try:
        import xlrd
    except ImportError:
        raise ErreurConversion(
            "La lecture d'un véritable fichier .xls (format binaire) demande le module xlrd "
            "(pip install xlrd). Vous pouvez aussi ouvrir ce fichier dans Excel et l'enregistrer "
            "en .xlsx.")
    try:
        livre = xlrd.open_workbook(chemin)
    except Exception as exc:
        raise ErreurConversion(
            "Le fichier .xls ne peut pas être lu (%s). S'il est protégé par un mot de passe, "
            "l'enregistrer d'abord sans protection." % exc)
    feuilles: List[Feuille] = []
    for element in livre.sheets():
        lignes: List[Ligne] = []
        for numero, rangee in enumerate(element.get_rows(), start=1):
            valeurs = [valeur_cellule_xls(cellule, livre.datemode) for cellule in rangee]
            if any(valeur is not None and valeur != "" for valeur in valeurs):
                lignes.append((numero, valeurs))
        feuilles.append((element.name, lignes))
    return feuilles


def lire_texte(chemin: str) -> str:
    """Contenu d'un fichier texte, en essayant les encodages les plus courants."""
    with open(chemin, "rb") as flux:
        contenu = flux.read()
    if contenu.startswith((b"\xff\xfe", b"\xfe\xff")):
        return contenu.decode("utf-16")
    for encodage in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return contenu.decode(encodage)
        except UnicodeDecodeError:
            continue
    return contenu.decode("latin-1", errors="replace")


def lire_csv(chemin: str) -> List[Feuille]:
    """Lit un fichier CSV : le séparateur (virgule, point-virgule, tabulation, barre verticale)
    est choisi d'après les premières lignes."""
    texte = lire_texte(chemin)
    premieres_lignes = [ligne for ligne in texte.splitlines() if ligne.strip()][:5]
    separateurs = (",", ";", "\t", "|")
    separateur = max(separateurs, key=lambda marque: sum(ligne.count(marque) for ligne in premieres_lignes))
    lignes: List[Ligne] = []
    for numero, valeurs in enumerate(csv.reader(texte.splitlines(), delimiter=separateur), start=1):
        if any(valeur.strip() for valeur in valeurs):
            lignes.append((numero, valeurs))
    return [("CSV", lignes)]


class LecteurTableHTML(HTMLParser):
    """Relève les lignes et les cellules des tableaux d'une page HTML (les <td> et <th>),
    y compris quand les balises fermantes </td> et </tr> sont omises, comme souvent."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.lignes: List[Ligne] = []
        self.profondeur = 0                 # seuls les tableaux du plus haut niveau sont lus
        self.cellules: Optional[List[Any]] = None
        self.tampon: List[str] = []
        self.en_cellule = False
        self.fusion = 1                     # attribut colspan de la case en cours

    def fermer_cellule(self) -> None:
        if self.en_cellule and self.cellules is not None:
            self.cellules.append(" ".join("".join(self.tampon).split()))
            self.cellules.extend([None] * (self.fusion - 1))
        self.en_cellule = False
        self.tampon = []

    def fermer_ligne(self) -> None:
        if self.cellules is not None and any(self.cellules):
            self.lignes.append((len(self.lignes) + 1, self.cellules))
        self.cellules = None

    def handle_starttag(self, tag: str, attributs: List[Tuple[str, Optional[str]]]) -> None:
        if tag == "table":
            self.fermer_cellule()
            self.profondeur += 1
        elif tag == "tr" and self.profondeur == 1:
            self.fermer_cellule()
            self.fermer_ligne()
            self.cellules = []
        elif tag in ("td", "th") and self.profondeur == 1 and self.cellules is not None:
            self.fermer_cellule()
            self.en_cellule = True
            try:
                self.fusion = max(1, int(dict(attributs).get("colspan") or 1))
            except ValueError:
                self.fusion = 1
        elif tag == "br" and self.en_cellule:
            self.tampon.append(" ")

    def handle_endtag(self, tag: str) -> None:
        if tag == "table":
            self.fermer_cellule()
            if self.profondeur == 1:        # fin d'un tableau de premier niveau
                self.fermer_ligne()
            self.profondeur -= 1
        elif tag in ("td", "th"):
            self.fermer_cellule()
        elif tag == "tr":
            self.fermer_cellule()
            self.fermer_ligne()

    def handle_data(self, donnees: str) -> None:
        if self.en_cellule:
            self.tampon.append(donnees)


def lire_html(chemin: str) -> List[Feuille]:
    """Lit un tableau HTML enregistré sous une extension de tableur (.xls, .htm), un format
    que produisent certains boutons « Exporter vers Excel »."""
    lecteur = LecteurTableHTML()
    try:
        lecteur.feed(lire_texte(chemin))
        lecteur.close()
    except (ValueError, AssertionError) as exc:      # page trop mal formée
        raise ErreurConversion("Le tableau HTML de ce fichier ne peut pas être lu (%s)." % exc)
    lecteur.fermer_cellule()
    lecteur.fermer_ligne()
    return [("Table", lecteur.lignes)]


LECTEURS = {
    "xml": lire_classeur_xml,
    "xlsx": lire_classeur_xlsx,
    "xls": lire_classeur_xls,
    "html": lire_html,
    "csv": lire_csv,
}


# ============================================================================
#  4. Reconnaissance des colonnes et lecture des lignes
# ============================================================================

# Colonnes reconnues et libellés acceptés (en anglais comme en français).
CHAMPS: Dict[str, Tuple[str, ...]] = {
    "date": ("date", "jour", "journee"),
    "iris_id": ("iris id", "irisid", "identifiant", "matricule", "id agent"),
    "nom": ("agent's name", "agents name", "agent name", "nom de l'agent", "nom d'agent",
            "nom de l agent", "nom agent", "nom du collaborateur", "nom", "agent",
            "collaborateur", "name"),
    "equipe": ("agent's team", "agents team", "agent team", "team", "equipe de l'agent",
               "equipe"),
    "projet": ("project", "projet", "campagne", "client"),
    "statut": ("activity", "activite", "statut", "status"),
    "debut": ("start time", "starttime", "start", "heure de debut", "debut", "heure debut"),
    "fin": ("stop time", "stoptime", "stop", "end time", "heure de fin", "fin", "heure fin"),
    "duree": ("duration", "duree", "elapsed time", "temps"),
}
ALIAS_CHAMPS = {champ: tuple(normaliser_en_tete(libelle) for libelle in libelles)
                for champ, libelles in CHAMPS.items()}
CHAMPS_IDENTITE = ("iris_id", "nom", "equipe", "projet")


def champs_indispensables(colonnes: Dict[str, int]) -> bool:
    """Il faut un statut, un collaborateur et une durée (indiquée ou calculable)."""
    return ("statut" in colonnes
            and ("nom" in colonnes or "iris_id" in colonnes)
            and ("duree" in colonnes or ("debut" in colonnes and "fin" in colonnes)))


def rechercher_entete(lignes: Sequence[Ligne]) -> Tuple[Optional[int], Optional[Dict[str, int]]]:
    """Cherche la première ligne qui porte les colonnes attendues.
    Renvoie (position dans la liste, {champ: index de colonne}), ou (None, None)."""
    for position, (_, valeurs) in enumerate(lignes[:30]):
        vus: Dict[str, int] = {}
        for index, valeur in enumerate(valeurs):
            cle = normaliser_en_tete(nettoyer_texte(valeur))
            if cle and cle not in vus:
                vus[cle] = index
        colonnes: Dict[str, int] = {}
        for champ, alias in ALIAS_CHAMPS.items():
            for libelle in alias:
                if libelle in vus:
                    colonnes[champ] = vus[libelle]
                    break
        if champs_indispensables(colonnes):
            return position, colonnes
    return None, None


@dataclass
class Extraction:
    """Fichier source lu et dont les colonnes ont été reconnues."""
    chemin: str
    format_entree: str
    feuille_lue: str
    lignes: List[Ligne]
    position_entete: int
    colonnes: Dict[str, int]


def lire_extraction(chemin: str) -> Extraction:
    """Lit le fichier source et repère la feuille et la ligne d'en-tête qui contiennent
    les colonnes attendues."""
    if not os.path.isfile(chemin):
        raise ErreurConversion("Fichier introuvable : %s" % chemin)
    try:
        format_entree = detecter_format(chemin)
        feuilles = LECTEURS[format_entree](chemin)
    except OSError as exc:
        raise ErreurConversion("Le fichier ne peut pas être lu (%s)." % exc)
    for nom, lignes in feuilles:
        position, colonnes = rechercher_entete(lignes)
        if position is not None:
            return Extraction(chemin, format_entree, nom, lignes, position, colonnes)
    en_tetes = []
    for _, lignes in feuilles:
        for _, valeurs in lignes:
            en_tetes = [nettoyer_texte(valeur) for valeur in valeurs if nettoyer_texte(valeur)]
            if en_tetes:
                break
        if en_tetes:
            break
    raise ErreurConversion(
        "Aucune ligne d'en-tête reconnue dans ce fichier. En-têtes rencontrés : %s. "
        "En-têtes attendus : une colonne d'activité (Activity / Statut), une colonne de durée "
        "(DURATION / Durée) ou des heures de début et de fin (Start time / Stop time), "
        "et l'identifiant IRIS ou le nom de l'agent." % (", ".join(en_tetes) or "aucun"))


MOTIF_HMS = re.compile(r"^(\d{1,6}):(\d{1,2})(?::(\d{1,2}))?$")
MOTIF_DATE = re.compile(r"^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})$")
MOTIF_DATE_ISO = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})$")


def decomposer_hms(texte: str) -> Optional[Tuple[int, int, int]]:
    """Décompose « 8:21:40 » ou « 8:21 » (heures:minutes) en (heures, minutes, secondes).
    Renvoie None si le texte n'est pas une durée, ou si minutes ou secondes dépassent 59."""
    trouve = MOTIF_HMS.match(texte)
    if not trouve:
        return None
    heures, minutes, secondes = int(trouve.group(1)), int(trouve.group(2)), int(trouve.group(3) or 0)
    if minutes >= 60 or secondes >= 60:
        return None
    return heures, minutes, secondes


def lire_heure(valeur: Any) -> Optional[int]:
    """Heure de début ou de fin -> nombre de secondes depuis minuit (None si absente ou illisible)."""
    if isinstance(valeur, dt.time):
        return valeur.hour * 3600 + valeur.minute * 60 + valeur.second
    if isinstance(valeur, dt.datetime):
        return valeur.hour * 3600 + valeur.minute * 60 + valeur.second
    if valeur is None or isinstance(valeur, bool):
        return None
    if isinstance(valeur, (int, float)):
        return int(round((valeur % 1) * SECONDES_PAR_JOUR)) % SECONDES_PAR_JOUR
    decoupage = decomposer_hms(nettoyer_texte(valeur))
    if decoupage is None or decoupage[0] >= 24:
        return None
    return decoupage[0] * 3600 + decoupage[1] * 60 + decoupage[2]


def lire_duree(valeur: Any) -> Optional[int]:
    """Durée -> secondes. Accepte « 8:21:40 », « 8:21 » (heures:minutes), un objet time ou
    timedelta, ou un nombre qui vaut une durée Excel (fraction de jour). Renvoie None si la
    durée est absente ou illisible."""
    if valeur is None or isinstance(valeur, bool):
        return None
    if isinstance(valeur, dt.timedelta):
        return int(round(valeur.total_seconds()))
    if isinstance(valeur, dt.time):
        return valeur.hour * 3600 + valeur.minute * 60 + valeur.second
    if isinstance(valeur, dt.datetime):
        if valeur.year <= 1904:      # durée Excel convertie en date par le lecteur du classeur
            origine = dt.datetime(1899, 12, 31 if valeur.year == 1899 else 30)
            return int(round((valeur - origine).total_seconds()))
        return None
    if isinstance(valeur, (int, float)):
        return int(round(valeur * SECONDES_PAR_JOUR))
    decoupage = decomposer_hms(nettoyer_texte(valeur))
    if decoupage is None:
        return None
    return decoupage[0] * 3600 + decoupage[1] * 60 + decoupage[2]


MOTIF_MINUTES_SECONDES = re.compile(r"^(\d{1,6}):(\d{1,2})$")


def lire_duree_minutes_secondes(valeur: Any) -> Optional[int]:
    """Autre lecture possible d'un texte en deux parties tel que « 35:07 » : 35 minutes et
    7 secondes, au lieu de 35 heures et 7 minutes. Renvoie None pour toute autre forme."""
    if not isinstance(valeur, str):
        return None
    trouve = MOTIF_MINUTES_SECONDES.match(nettoyer_texte(valeur))
    if not trouve or int(trouve.group(2)) >= 60:
        return None
    return int(trouve.group(1)) * 60 + int(trouve.group(2))


def date_valable(annee: int, mois: int, jour: int) -> Optional[dt.date]:
    try:
        return dt.date(annee, mois, jour)
    except ValueError:
        return None


def lire_date(valeur: Any, jour_dabord: bool) -> Optional[dt.date]:
    """Date d'une ligne -> objet date, ou None si absente ou illisible.
    Les dates numériques sont des numéros de série Excel ; les dates en texte sont lues
    jour d'abord (jj/mm/aaaa) ou mois d'abord selon l'ordre convenu pour tout le fichier."""
    if isinstance(valeur, dt.datetime):
        return valeur.date()
    if isinstance(valeur, dt.date):
        return valeur
    if valeur is None or isinstance(valeur, bool):
        return None
    if isinstance(valeur, (int, float)):
        if 1 <= valeur <= 80000:
            return dt.date(1899, 12, 30) + dt.timedelta(days=int(valeur))
        return None
    texte = nettoyer_texte(valeur)
    iso = MOTIF_DATE_ISO.match(texte)
    if iso:
        return date_valable(int(iso.group(1)), int(iso.group(2)), int(iso.group(3)))
    if re.fullmatch(r"\d{8}", texte):          # aaaa mm jj
        return date_valable(int(texte[:4]), int(texte[4:6]), int(texte[6:]))
    trouve = MOTIF_DATE.match(texte)
    if not trouve:
        return None
    premier, deuxieme, annee = int(trouve.group(1)), int(trouve.group(2)), int(trouve.group(3))
    if annee < 100:
        annee += 2000
    ordres = ((premier, deuxieme), (deuxieme, premier)) if jour_dabord else ((deuxieme, premier), (premier, deuxieme))
    for jour, mois in ordres:
        date_ = date_valable(annee, mois, jour)
        if date_ is not None:
            return date_
    return None


def deviner_jour_dabord(valeurs_date: Iterable[Any]) -> bool:
    """Détermine l'ordre de lecture des dates en texte. Le jour est placé en premier
    (jj/mm/aaaa) sauf si une date du fichier ne peut se lire qu'en mois d'abord."""
    vue_jour_dabord = False
    vue_mois_dabord = False
    for valeur in valeurs_date:
        trouve = MOTIF_DATE.match(nettoyer_texte(valeur))
        if not trouve:
            continue
        premier, deuxieme = int(trouve.group(1)), int(trouve.group(2))
        if premier > 12:
            vue_jour_dabord = True
        elif deuxieme > 12:
            vue_mois_dabord = True
    return not (vue_mois_dabord and not vue_jour_dabord)


@dataclass
class Plage:
    """Une ligne de l'extraction : un collaborateur dans un statut, d'une heure de début
    à une heure de fin. Les durées sont en secondes, les heures en secondes depuis minuit."""
    numero: int                        # numéro de la ligne dans la feuille source
    cle: str                           # identifiant du collaborateur : IRIS ID, sinon nom
    iris_id: str
    nom: str
    equipe: str
    projet: str
    statut: str
    date: Optional[dt.date]
    texte_date: str
    debut: Optional[int]
    fin: Optional[int]
    duree: int                         # durée retenue
    duree_source: Optional[int]        # durée indiquée par la colonne DURATION (None si absente ou illisible)
    alertes: List[Tuple[str, str]] = field(default_factory=list)    # (libellé, explication)


@dataclass
class LigneIgnoree:
    """Ligne de l'extraction qui n'a pas pu être comptabilisée."""
    numero: int
    raison: str
    iris_id: str = ""
    nom: str = ""
    statut: str = ""


def interpreter_lignes(extraction: Extraction) -> Tuple[List[Plage], List[LigneIgnoree]]:
    """Transforme les lignes qui suivent l'en-tête en plages de statut, avec les points
    d'attention propres à chaque ligne. Les lignes inexploitables sont écartées et listées."""
    colonnes = extraction.colonnes
    lignes_donnees = [valeurs for _, valeurs in extraction.lignes[extraction.position_entete + 1:]]

    def valeur(valeurs: List[Any], champ: str) -> Any:
        index = colonnes.get(champ)
        if index is None or index >= len(valeurs):
            return None
        return valeurs[index]

    jour_dabord = deviner_jour_dabord(valeur(valeurs, "date") for valeurs in lignes_donnees)

    plages: List[Plage] = []
    ignorees: List[LigneIgnoree] = []
    for numero, valeurs in extraction.lignes[extraction.position_entete + 1:]:
        brut_date = valeur(valeurs, "date")
        texte_date = nettoyer_texte(brut_date)
        iris_id = nettoyer_texte(valeur(valeurs, "iris_id"))
        nom = nettoyer_texte(valeur(valeurs, "nom"))
        statut = nettoyer_texte(valeur(valeurs, "statut"))
        debut = lire_heure(valeur(valeurs, "debut"))
        fin = lire_heure(valeur(valeurs, "fin"))
        brut_duree = valeur(valeurs, "duree")
        duree_source = lire_duree(brut_duree) if "duree" in colonnes else None
        if duree_source is not None and duree_source < 0:
            duree_source = None

        # Ligne inexploitable : ni statut, ni collaborateur, ni durée utilisable.
        raison = ""
        if not statut and not iris_id and not nom:
            raison = "ligne sans statut ni collaborateur"
        elif not statut:
            raison = "statut absent ou illisible"
        elif not iris_id and not nom:
            raison = "ni identifiant IRIS ni nom de collaborateur"
        elif duree_source is None and (debut is None or fin is None):
            raison = "durée ni indiquée ni calculable"
            if brut_duree not in (None, ""):
                raison += " (durée indiquée « %s » illisible, " % nettoyer_texte(brut_duree)
            else:
                raison += " (durée non renseignée, "
            raison += "heures de début ou de fin absentes ou illisibles)"
        if raison:
            ignorees.append(LigneIgnoree(numero, raison, iris_id, nom, statut))
            continue

        alertes: List[Tuple[str, str]] = []
        duree = duree_source
        if duree is None:
            # Pas de durée exploitable : on la calcule d'après les heures de début et de fin.
            duree = fin - debut
            if duree < 0:
                duree += SECONDES_PAR_JOUR
            if "duree" in colonnes:
                if brut_duree in (None, ""):
                    debut_phrase = "la durée n'est pas renseignée"
                else:
                    debut_phrase = "la durée indiquée « %s » est illisible" % nettoyer_texte(brut_duree)
                alertes.append((LIBELLE_DUREE_RECALCULEE, "%s : elle a été calculée d'après les heures "
                               "de début et de fin, soit %s." % (debut_phrase, formater_hms(duree))))

        if debut is not None and fin is not None:
            ecart = fin - debut
            if ecart < 0:
                ecart += SECONDES_PAR_JOUR
                alertes.append((LIBELLE_FIN_AVANT_DEBUT, "la plage commence à %s et se termine à %s : "
                               "elle se poursuit sans doute après minuit. %s"
                               % (formater_hms(debut), formater_hms(fin),
                                  "La durée indiquée est retenue." if duree_source is not None
                                  else "Sa durée a été calculée d'après les heures, en ajoutant 24 heures.")))
            if duree_source is not None and abs(duree_source - ecart) > TOLERANCE_ECART:
                # Un texte en deux parties, comme « 35:07 », peut vouloir dire 35 minutes 7 secondes
                # et non 35 heures 7 minutes : l'écart entre les heures tranche.
                autre_lecture = lire_duree_minutes_secondes(brut_duree)
                if autre_lecture is not None and abs(autre_lecture - ecart) <= TOLERANCE_ECART:
                    duree_source = autre_lecture
                    duree = autre_lecture
                else:
                    alertes.append((LIBELLE_DUREE_ECART, "la durée indiquée (%s) ne correspond pas à l'écart "
                                   "entre l'heure de fin et l'heure de début (%s). La durée indiquée est retenue."
                                   % (formater_hms(duree_source), formater_hms(ecart))))

        if duree >= SEUIL_PLAGE_LONGUE:
            alertes.append((LIBELLE_PLAGE_LONGUE, "le statut a été maintenu %s sans interruption. La durée "
                           "est comptée telle quelle ; vérifier si le statut n'a pas été laissé ouvert."
                           % formater_hms(duree)))

        if duree > 0 and (debut == 0 or (fin is not None and fin >= DERNIERE_SECONDE_DU_JOUR)):
            limites = []
            if debut == 0:
                limites.append("débute à 00:00:00")
            if fin is not None and fin >= DERNIERE_SECONDE_DU_JOUR:
                limites.append("se termine à %s" % formater_hms(fin))
            alertes.append((LIBELLE_LIMITES_JOURNEE, "la plage %s, aux limites de la journée : le statut a "
                           "peut-être été laissé ouvert avant la prise de poste ou après la fin de poste. "
                           "La durée est comptée telle quelle ; à vérifier." % " et ".join(limites)))

        plages.append(Plage(
            numero=numero, cle=iris_id or nom, iris_id=iris_id, nom=nom,
            equipe=nettoyer_texte(valeur(valeurs, "equipe")),
            projet=nettoyer_texte(valeur(valeurs, "projet")),
            statut=statut,
            date=lire_date(brut_date, jour_dabord) if brut_date is not None else None,
            texte_date=texte_date, debut=debut, fin=fin,
            duree=duree, duree_source=duree_source, alertes=alertes))

    return plages, ignorees


def reperer_chevauchements(plages: List[Plage]) -> None:
    """Signale les plages d'un même collaborateur qui se recouvrent sur une même journée :
    leurs durées sont additionnées telles quelles, le total peut donc être excédentaire.
    Une plage qui se poursuit après minuit (heure de fin inférieure à l'heure de début)
    est prolongée d'une journée pour la comparaison."""
    par_jour: Dict[Tuple[str, str], List[Plage]] = defaultdict(list)
    for plage in plages:
        if plage.debut is not None and plage.fin is not None:
            jour = plage.date.isoformat() if plage.date else plage.texte_date
            par_jour[(plage.cle, jour)].append(plage)
    for groupe in par_jour.values():
        bornes = [(plage, plage.debut, plage.fin if plage.fin >= plage.debut else plage.fin + SECONDES_PAR_JOUR)
                  for plage in groupe]
        for index, (plage, debut, fin) in enumerate(bornes):
            plus_grand = (0, None)
            for autre, debut_autre, fin_autre in bornes[:index] + bornes[index + 1:]:
                commun = min(fin, fin_autre) - max(debut, debut_autre)
                if commun > plus_grand[0]:
                    plus_grand = (commun, autre)
            commun, autre = plus_grand
            if autre is not None:
                plage.alertes.append((LIBELLE_CHEVAUCHEMENT,
                    "se recouvre avec la ligne %d (%s de %s à %s) sur %s. Les deux durées sont comptées "
                    "telles quelles : le total du collaborateur peut être excédentaire de %s."
                    % (autre.numero, autre.statut, formater_hms(autre.debut), formater_hms(autre.fin),
                       formater_hms(commun), formater_hms(commun))))


# ============================================================================
#  5. Tableau croisé collaborateurs x statuts
# ============================================================================

LIBELLE_IRIS_PLUSIEURS_NOMS = "Un identifiant IRIS pour plusieurs noms"
LIBELLE_NOM_PLUSIEURS_IRIS = "Un nom pour plusieurs identifiants IRIS"
LIBELLE_PLUSIEURS_EQUIPES = "Un collaborateur rattaché à plusieurs équipes"
LIBELLE_LIGNE_IGNOREE = "Ligne ignorée"


@dataclass
class Collaborateur:
    """Un collaborateur et la durée passée dans chaque statut (en secondes)."""
    cle: str                                  # identifiant IRIS, sinon nom du collaborateur
    iris_id: str = ""
    noms: List[str] = field(default_factory=list)
    equipes: List[str] = field(default_factory=list)
    projets: List[str] = field(default_factory=list)
    durees: Dict[str, int] = field(default_factory=dict)

    @property
    def nom(self) -> str:
        return self.noms[0] if self.noms else ""

    @property
    def equipe(self) -> str:
        return " / ".join(self.equipes)

    @property
    def projet(self) -> str:
        return " / ".join(self.projets)

    @property
    def total(self) -> int:
        return sum(self.durees.values())


@dataclass
class PointAttention:
    """Point d'attention relevé dans le fichier source et détaillé dans la feuille « Contrôle »."""
    libelle: str
    precision: str
    numero: Optional[int] = None       # ligne du fichier source (None pour un point portant sur un collaborateur)
    iris_id: str = ""
    nom: str = ""
    date: Optional[dt.date] = None
    statut: str = ""
    debut: Optional[int] = None
    fin: Optional[int] = None
    duree: Optional[int] = None


@dataclass
class Chiffre:
    """Ligne de la rubrique « Chiffres de la conversion »."""
    libelle: str
    valeur: Any
    precision: str
    nature: str = "texte"              # texte, nombre, duree ou ecart (durée devant être à zéro)


@dataclass
class ModeleTableau:
    """Tout ce que le classeur de sortie doit contenir."""
    fichier: str
    format_entree: str
    feuille_lue: str
    periode: str
    agents: List[Collaborateur]
    statuts: List[str]
    totaux_statuts: Dict[str, int]
    total_general: int
    marques: Set[Tuple[str, str]]
    champs_identite: Tuple[str, ...]
    colonnes_source: Dict[str, int]
    plages: List[Plage]
    chiffres: List[Chiffre]
    points: List[PointAttention]
    notes: List[Tuple[str, str]]


def texte_periode(plages: List[Plage]) -> str:
    """Période couverte par le fichier, d'après les dates lisibles."""
    journees = sorted({plage.date for plage in plages if plage.date is not None})
    if not journees:
        return "Période non précisée (date absente ou illisible)"
    if len(journees) == 1:
        return "Journée du %s" % formater_date(journees[0])
    return "Du %s au %s, soit %d journées" % (
        formater_date(journees[0]), formater_date(journees[-1]), len(journees))


def construire_modele(extraction: Extraction, plages: List[Plage], ignorees: List[LigneIgnoree],
                      ordre_statuts: str, mode_duree: str) -> ModeleTableau:
    """Regroupe les plages en un tableau collaborateurs x statuts et rédige les chiffres,
    les points d'attention et les notes des feuilles « Contrôle » et « Détail »."""
    agents: "OrderedDict[str, Collaborateur]" = OrderedDict()
    apparition: "OrderedDict[str, None]" = OrderedDict()
    marques: Set[Tuple[str, str]] = set()
    total_plages = 0
    for plage in plages:
        agent = agents.get(plage.cle)
        if agent is None:
            agent = Collaborateur(cle=plage.cle, iris_id=plage.iris_id)
            agents[plage.cle] = agent
        for valeur, liste in ((plage.nom, agent.noms), (plage.equipe, agent.equipes),
                              (plage.projet, agent.projets)):
            if valeur and valeur not in liste:
                liste.append(valeur)
        apparition.setdefault(plage.statut, None)
        agent.durees[plage.statut] = agent.durees.get(plage.statut, 0) + plage.duree
        total_plages += plage.duree
        if plage.alertes:
            marques.add((plage.cle, plage.statut))

    totaux_statuts = {statut: 0 for statut in apparition}
    for agent in agents.values():
        for statut, duree in agent.durees.items():
            totaux_statuts[statut] += duree
    total_general = sum(totaux_statuts.values())
    statuts = list(apparition)
    if ordre_statuts == "duree":
        statuts.sort(key=lambda statut: (-totaux_statuts[statut], cle_tri(statut)))
    elif ordre_statuts == "alpha":
        statuts.sort(key=cle_tri)
    liste_agents = sorted(agents.values(), key=lambda agent: (cle_tri(agent.equipe), cle_tri(agent.nom)))

    # Points d'attention : d'abord ceux des plages (un par signalement), puis ceux des identités,
    # puis les lignes écartées.
    points: List[PointAttention] = []
    for plage in plages:
        for libelle, explication in plage.alertes:
            points.append(PointAttention(
                libelle=libelle, precision=explication,
                numero=plage.numero, iris_id=plage.iris_id, nom=plage.nom, date=plage.date,
                statut=plage.statut, debut=plage.debut, fin=plage.fin, duree=plage.duree))
    par_nom: Dict[str, List[Collaborateur]] = defaultdict(list)
    for agent in agents.values():
        if agent.iris_id:
            for nom in agent.noms:
                par_nom[nom].append(agent)
        if len(agent.noms) > 1:
            points.append(PointAttention(
                libelle=LIBELLE_IRIS_PLUSIEURS_NOMS,
                precision="l'identifiant IRIS %s est associé à plusieurs noms (%s) : les durées sont "
                "regroupées dans une seule ligne et le premier nom est affiché."
                % (agent.iris_id, " ; ".join(agent.noms)),
                iris_id=agent.iris_id, nom=agent.nom))
        if len(agent.equipes) > 1:
            points.append(PointAttention(
                libelle=LIBELLE_PLUSIEURS_EQUIPES,
                precision="le collaborateur est rattaché à %d équipes (%s) : elles sont affichées "
                "toutes les deux, dans leur ordre d'apparition." % (len(agent.equipes), agent.equipe),
                iris_id=agent.iris_id, nom=agent.nom))
    for nom, liste in par_nom.items():
        if len(liste) > 1:
            points.append(PointAttention(
                libelle=LIBELLE_NOM_PLUSIEURS_IRIS,
                precision="le nom « %s » est porté par %d collaborateurs distincts (%s) : les durées "
                "sont comptées séparément, une ligne du tableau par collaborateur."
                % (nom, len(liste), " ; ".join(sorted(agent.iris_id for agent in liste))),
                nom=nom))
    for ignoree in ignorees:
        points.append(PointAttention(
            libelle=LIBELLE_LIGNE_IGNOREE,
            precision="ligne %d : %s." % (ignoree.numero, ignoree.raison),
            numero=ignoree.numero, iris_id=ignoree.iris_id, nom=ignoree.nom, statut=ignoree.statut))
    points.sort(key=lambda point: (point.numero is None, point.numero or 0, cle_tri(point.libelle)))

    champs_identite = tuple(champ for champ in CHAMPS_IDENTITE if champ in extraction.colonnes)
    equipes = sorted({equipe for agent in liste_agents for equipe in agent.equipes}, key=cle_tri)
    projets = sorted({projet for agent in liste_agents for projet in agent.projets}, key=cle_tri)

    chiffres = [Chiffre("Fichier source", os.path.basename(extraction.chemin),
                        "fichier converti, ouvert en lecture seule"),
                Chiffre("Format détecté", LIBELLES_FORMATS[extraction.format_entree],
                        "reconnu d'après le contenu du fichier, et non d'après son extension"),
                Chiffre("Feuille lue", extraction.feuille_lue,
                        "feuille du fichier source qui porte les colonnes attendues"),
                Chiffre("Conversion réalisée le",
                        dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                        "date et heure de lancement de la conversion"),
                Chiffre("Période couverte", texte_periode(plages),
                        "dates du fichier source lues au format jour/mois/année"),
                Chiffre("Plages de statut comptabilisées", len(plages),
                        "lignes de l'extraction additionnées, une par plage de statut", "nombre"),
                Chiffre("Collaborateurs", len(liste_agents), "lignes du tableau de suivi", "nombre"),
                Chiffre("Statuts", len(statuts), "colonnes de statuts du tableau de suivi", "nombre")]
    if "equipe" in extraction.colonnes:
        chiffres.append(Chiffre("Équipes", len(equipes), "d'après la colonne des équipes", "nombre"))
    if "projet" in extraction.colonnes:
        chiffres.append(Chiffre("Projets", len(projets), "d'après la colonne des projets", "nombre"))
    chiffres += [
        Chiffre("Lignes ignorées", len(ignorees),
                "lignes écartées, détaillées dans la liste des points d'attention" if ignorees
                else "aucune ligne du fichier source n'a été écartée", "nombre"),
        Chiffre("Origine des durées",
                "Colonne DURATION de l'extraction" if "duree" in extraction.colonnes
                else "Calculée : heure de fin moins heure de début",
                "la durée indiquée par la plateforme est retenue, même si elle diffère de l'écart entre "
                "les heures" if "duree" in extraction.colonnes
                else "le fichier source ne comporte pas de colonne de durée"),
        Chiffre("Durée totale des plages lues", total_plages,
                "somme des durées des %d plages" % len(plages), "duree"),
        Chiffre("Durée totale du tableau", total_general,
                "somme de toutes les cases de la feuille « Suivi statuts »", "duree"),
        Chiffre("Écart entre les deux totaux", total_general - total_plages,
                "doit être à 00:00:00 : aucune plage perdue ni comptée deux fois", "ecart"),
        Chiffre("Durées écrites comme",
                "valeurs horaires d'Excel, au format [hh]:mm:ss" if mode_duree == "heure"
                else "texte au format hh:mm:ss",
                "elles s'affichent en hh:mm:ss et restent utilisables dans les calculs"
                if mode_duree == "heure" else "option --duree texte : à convertir en durée avant tout calcul"),
        Chiffre("Points d'attention", len(points),
                "points détaillés dans la liste ci-dessous" if points
                else "aucune anomalie relevée dans le fichier source", "nombre")]

    if mode_duree == "heure":
        note_durees = ("Durées au format hh:mm:ss",
                       "Chaque durée est une valeur horaire d'Excel affichée au format [hh]:mm:ss : elle "
                       "se lit « 08:21:40 » (8 heures 21 minutes 40 secondes) et se comporte comme une "
                       "durée dans les calculs (somme, moyenne, comparaison). Les heures continuent "
                       "d'être cumulées au-delà de 24 h : 456:28:45 se lit 456 heures 28 minutes 45 secondes.")
        note_barre = ("Barre de formule",
                      "Dans la barre de formule, Excel représente une durée de 24 h ou plus par une date "
                      "des premiers jours de janvier 1900 (par exemple « 03/01/1900 08:21:40 » pour "
                      "80:21:40). C'est la représentation interne des durées d'Excel : la case reste bien "
                      "une durée.")
    else:
        note_durees = ("Durées au format hh:mm:ss",
                       "Chaque durée est écrite sous forme de texte au format hh:mm:ss (option "
                       "--duree texte) : elle se lit « 08:21:40 » mais n'entre pas directement dans un "
                       "calcul. Pour additionner ou comparer des durées, utiliser le mode par défaut "
                       "(option --duree heure).")
        note_barre = None
    notes = [note_durees]
    if note_barre:
        notes.append(note_barre)
    notes += [
        ("Durée en heures décimales",
         "Pour obtenir une durée en heures décimales, la multiplier par 24 (par exemple =E5*24) et "
         "appliquer un format de nombre : 08:21:40 donne ainsi 8,36 heures."),
        ("Totaux",
         "La ligne TOTAL et la colonne TOTAL sont des valeurs calculées pendant la conversion, et non "
         "des formules : elles restent identiques dans tous les logiciels, mais ne se recalculent pas "
         "si des cases du tableau sont modifiées."),
        ("Durées en orange",
         "Une durée écrite en orange signale que la ou les plages correspondantes font l'objet d'un "
         "point d'attention (rubrique « Points d'attention » de cette feuille), par exemple un statut "
         "resté ouvert de 00:00:00 à 23:59:59. La durée est comptée telle quelle."),
        ("Durées nulles",
         "Une durée nulle est affichée « 00:00:00 » en gris clair : le collaborateur n'a passé aucun "
         "temps dans ce statut."),
        ("Feuille « Détail »",
         "La feuille « Détail » reprend toutes les plages de statut, dans l'ordre du fichier source, "
         "avec de véritables valeurs de date et d'heure : c'est la feuille à utiliser pour un tableau "
         "croisé dynamique, un filtre ou un tri."),
        ("Tri des lignes et des colonnes",
         "Les collaborateurs sont triés par équipe puis par nom, sans tenir compte de la casse ni des "
         "accents. Les statuts sont triés par ordre alphabétique ; au lancement de l'outil, l'option "
         "--ordre duree les classe par durée totale décroissante et l'option --ordre source conserve "
         "l'ordre d'apparition dans le fichier."),
        ("Identifiant IRIS",
         "L'identifiant IRIS est conservé sous forme de texte, comme dans le fichier source, pour rester "
         "comparable aux autres exports de la plateforme. Excel peut le signaler par un petit triangle "
         "vert (« nombre stocké sous forme de texte ») : ce n'est pas une erreur."),
    ]

    return ModeleTableau(
        fichier=os.path.basename(extraction.chemin), format_entree=extraction.format_entree,
        feuille_lue=extraction.feuille_lue, periode=texte_periode(plages),
        agents=liste_agents, statuts=statuts, totaux_statuts=totaux_statuts,
        total_general=total_general, marques=marques, champs_identite=champs_identite,
        colonnes_source=dict(extraction.colonnes),
        plages=plages, chiffres=chiffres, points=points, notes=notes)


# ============================================================================
#  6. Écriture du classeur Excel
# ============================================================================

# ---- Palette et polices (la police est celle du fichier source) ----
POLICE = "Calibri"
PRIMAIRE = "1B2A4A"
PRIMAIRE_CLAIR = "D6E4F0"
TEXTE = "37352F"
TEXTE_ATTENUE = "8C8A84"
FILET = "E9E9E8"
BANDEAU = "F7F7F5"
BLANC = "FFFFFF"
ATTENTION = "D4820A"
POSITIF = "1B7D46"
NEGATIF = "C0392B"

# Repère des feuilles de présentation : marge dans la colonne A, titre en ligne 2,
# sous-titre en ligne 3, en-têtes en ligne 4, données à partir de la ligne 5.
PREMIERE_COLONNE = 2
LIGNE_TITRE = 2
LIGNE_SOUS_TITRE = 3
LIGNE_ENTETE = 4
LIGNE_PREMIERE_DONNEE = 5
HAUTEUR_LIGNE = 22

POLICE_TITRE = Police(nom=POLICE, taille=16, gras=True, couleur=PRIMAIRE)
POLICE_SOUS_TITRE = Police(nom=POLICE, taille=11, couleur=TEXTE_ATTENUE)
POLICE_ENTETE = Police(nom=POLICE, taille=11, gras=True, couleur=BLANC)
POLICE_TEXTE = Police(nom=POLICE, taille=11, couleur=TEXTE)
POLICE_TOTAL = Police(nom=POLICE, taille=11, gras=True, couleur=PRIMAIRE)
POLICE_DUREE_NULLE = Police(nom=POLICE, taille=11, couleur=TEXTE_ATTENUE)
POLICE_ALERTE = Police(nom=POLICE, taille=11, couleur=ATTENTION)
POLICE_ALERTE_GRAS = Police(nom=POLICE, taille=11, gras=True, couleur=ATTENTION)
POLICE_ECART_OK = Police(nom=POLICE, taille=11, gras=True, couleur=POSITIF)
POLICE_ECART_KO = Police(nom=POLICE, taille=11, gras=True, couleur=NEGATIF)
POLICE_SECTION = Police(nom=POLICE, taille=12, gras=True, couleur=PRIMAIRE)
POLICE_LIBELLE = Police(nom=POLICE, taille=11, gras=True, couleur=TEXTE)
POLICE_EXPLICATION = Police(nom=POLICE, taille=10, italique=True, couleur=TEXTE)
POLICE_PIED = Police(nom=POLICE, taille=9, couleur=TEXTE_ATTENUE)

APLAT_ENTETE = Aplat("uni", couleur=PRIMAIRE)
APLAT_TOTAL = Aplat("uni", couleur=PRIMAIRE_CLAIR)
APLAT_BANDEAU = Aplat("uni", couleur=BANDEAU)
APLAT_BLANC = Aplat("uni", couleur=BLANC)

ALIGN_GAUCHE = Alignement(horizontal="left", vertical="center")
ALIGN_DROITE = Alignement(horizontal="right", vertical="center")
ALIGN_CENTRE = Alignement(horizontal="center", vertical="center")
ALIGN_ENTETE = Alignement(horizontal="center", vertical="center", retour_ligne=True)
ALIGN_GAUCHE_HAUT = Alignement(horizontal="left", vertical="top", retour_ligne=True)
ALIGN_GAUCHE_RETOUR = Alignement(horizontal="left", vertical="center", retour_ligne=True)
ALIGN_DROITE_HAUT = Alignement(horizontal="right", vertical="top")

FILET_BAS = Bordure(bas=Trait(style="thin", couleur=FILET))
FILET_HAUT = Bordure(haut=Trait(style="medium", couleur=PRIMAIRE_CLAIR))

STYLE_TITRE = {"police": POLICE_TITRE, "alignement": ALIGN_GAUCHE}
STYLE_SOUS_TITRE = {"police": POLICE_SOUS_TITRE, "alignement": ALIGN_GAUCHE}
STYLE_ENTETE = {"police": POLICE_ENTETE, "aplat": APLAT_ENTETE, "alignement": ALIGN_ENTETE, "bordure": FILET_BAS}
STYLE_ENTETE_GAUCHE = dict(STYLE_ENTETE, alignement=ALIGN_GAUCHE)
STYLE_PIED = {"police": POLICE_PIED, "alignement": ALIGN_GAUCHE}
STYLE_SECTION = {"police": POLICE_SECTION, "alignement": Alignement(horizontal="left", vertical="center")}
STYLE_TOTAL_LIGNE = {"police": POLICE_TOTAL, "aplat": APLAT_TOTAL, "alignement": ALIGN_DROITE, "bordure": FILET_HAUT}
STYLE_TOTAL_COLONNE = {"police": POLICE_TOTAL, "aplat": APLAT_TOTAL, "alignement": ALIGN_DROITE, "bordure": FILET_BAS}
STYLE_EXPLICATION = {"police": POLICE_EXPLICATION, "alignement": ALIGN_GAUCHE_HAUT, "bordure": FILET_BAS}


def style_ligne(bandeau: bool, alignement: Alignement = ALIGN_GAUCHE,
                police: Police = POLICE_TEXTE) -> Dict[str, Any]:
    """Style d'une case de données : blanc ou gris clair une ligne sur deux, filet fin en bas."""
    return {"police": police, "aplat": APLAT_BANDEAU if bandeau else APLAT_BLANC,
            "alignement": alignement, "bordure": FILET_BAS}


def poser(ws: FeuilleXlsx, reference: str, valeur: Any, style: Optional[Dict[str, Any]] = None,
          format_nombre: Optional[str] = None) -> Case:
    """Écrit une valeur dans une case et applique son style. Un texte du fichier source
    commençant par « = » reste du texte pur : il ne devient jamais une formule."""
    case = ws[reference]
    case.valeur = valeur
    if format_nombre:
        case.format_nombre = format_nombre
    for nom, objet in (style or {}).items():
        setattr(case, nom, objet)
    return case


def poser_fusion(ws: FeuilleXlsx, ligne: int, colonne_debut: int, colonne_fin: int, valeur: Any,
                 style: Optional[Dict[str, Any]] = None) -> Case:
    """Écrit une valeur dans une plage fusionnée d'une même ligne. Le style est posé sur
    toutes les cases de la plage pour que le fond et les filets couvrent toute la largeur."""
    ws.fusionner(ligne, colonne_debut, colonne_fin)
    for colonne in range(colonne_debut, colonne_fin + 1):
        case = ws.case(ligne, colonne)
        for nom, objet in (style or {}).items():
            setattr(case, nom, objet)
    return poser(ws, "%s%d" % (lettre_colonne(colonne_debut), ligne), valeur)


def valeur_duree(secondes: Optional[int], mode_duree: str) -> Any:
    """Valeur à écrire dans une case de durée : fraction de jour (valeur horaire d'Excel)
    ou texte « hh:mm:ss ». Renvoie None (case vide) pour une durée absente."""
    if secondes is None:
        return None
    if mode_duree == "texte":
        return formater_hms(secondes)
    return secondes / SECONDES_PAR_JOUR


def format_duree(mode_duree: str) -> Optional[str]:
    """Format de nombre à appliquer à une case de durée (aucun pour une durée écrite en texte)."""
    return FORMAT_DUREE if mode_duree == "heure" else None


def valeur_heure(secondes: Optional[int], mode_duree: str) -> Any:
    """Valeur à écrire pour une heure de début ou de fin."""
    if secondes is None:
        return None
    if mode_duree == "texte":
        return formater_hms(secondes)
    return secondes / SECONDES_PAR_JOUR


def format_heure(mode_duree: str) -> Optional[str]:
    return FORMAT_HEURE if mode_duree == "heure" else None


def configurer_impression(ws: FeuilleXlsx, portrait: bool = False,
                          lignes_a_repeter: Optional[Tuple[int, int]] = None) -> None:
    """Mise en page : le tableau tient dans la largeur d'une page A4, la hauteur reste libre
    et les lignes d'en-tête se répètent d'une page à l'autre."""
    mise_en_page = ws.mise_en_page
    mise_en_page.orientation = "portrait" if portrait else "landscape"
    mise_en_page.papier = PAPIER_A4
    mise_en_page.ajuster_a_la_page = True
    mise_en_page.ajuster_largeur = 1
    mise_en_page.ajuster_hauteur = 0
    ws.lignes_a_repeter = lignes_a_repeter


LIBELLES_IDENTITE = {"iris_id": "IRIS ID", "nom": "Collaborateur", "equipe": "Équipe", "projet": "Projet"}


def texte_identite(agent: Collaborateur, champ: str) -> str:
    """Valeur d'une case d'identité (IRIS ID, nom, équipe ou projet) pour un collaborateur."""
    if champ == "iris_id":
        return agent.iris_id
    if champ == "nom":
        return agent.nom
    if champ == "equipe":
        return agent.equipe
    return agent.projet


def ecrire_feuille_suivi(ws: FeuilleXlsx, modele: ModeleTableau, mode_duree: str) -> None:
    """Feuille principale : une ligne par collaborateur, une colonne par statut, la durée
    passée dans chaque statut, une colonne TOTAL et une ligne TOTAL."""
    identite = modele.champs_identite
    colonne_statut = PREMIERE_COLONNE + len(identite)
    colonne_total = colonne_statut + len(modele.statuts)
    lettre_total = lettre_colonne(colonne_total)
    ligne_total = LIGNE_PREMIERE_DONNEE + len(modele.agents)

    ws.affichage.grille = False
    ws.proprietes.couleur_onglet = PRIMAIRE
    ws.largeurs[1].largeur = 3
    ws.hauteurs[1].hauteur = 15

    # Titre et sous-titre, fusionnés sur toute la largeur du tableau.
    for ligne, hauteur in ((LIGNE_TITRE, 28), (LIGNE_SOUS_TITRE, 20)):
        ws.fusionner(ligne, PREMIERE_COLONNE, colonne_total)
        ws.hauteurs[ligne].hauteur = hauteur
    poser(ws, "B%d" % LIGNE_TITRE, "Suivi des statuts des collaborateurs", STYLE_TITRE)
    projets = sorted({projet for agent in modele.agents for projet in agent.projets}, key=cle_tri)
    sous_titre = [modele.periode]
    if projets:
        sous_titre.append("Projet : " + " ; ".join(projets))
    sous_titre.append("Durée passée dans chaque statut, au format hh:mm:ss")
    poser(ws, "B%d" % LIGNE_SOUS_TITRE, "   |   ".join(sous_titre), STYLE_SOUS_TITRE)

    # Ligne d'en-tête.
    for decalage, champ in enumerate(identite):
        poser(ws, "%s%d" % (lettre_colonne(PREMIERE_COLONNE + decalage), LIGNE_ENTETE),
              LIBELLES_IDENTITE[champ], STYLE_ENTETE)
    for decalage, statut in enumerate(modele.statuts):
        poser(ws, "%s%d" % (lettre_colonne(colonne_statut + decalage), LIGNE_ENTETE), statut, STYLE_ENTETE)
    poser(ws, "%s%d" % (lettre_total, LIGNE_ENTETE), "TOTAL", STYLE_ENTETE)
    ws.hauteurs[LIGNE_ENTETE].hauteur = 28

    # Une ligne par collaborateur.
    for index, agent in enumerate(modele.agents):
        ligne = LIGNE_PREMIERE_DONNEE + index
        bandeau = index % 2 == 1
        for decalage, champ in enumerate(identite):
            poser(ws, "%s%d" % (lettre_colonne(PREMIERE_COLONNE + decalage), ligne),
                  texte_identite(agent, champ), style_ligne(bandeau))
        for decalage, statut in enumerate(modele.statuts):
            duree = agent.durees.get(statut, 0)
            case = poser(ws, "%s%d" % (lettre_colonne(colonne_statut + decalage), ligne),
                            valeur_duree(duree, mode_duree), style_ligne(bandeau, ALIGN_DROITE),
                            format_duree(mode_duree))
            if (agent.cle, statut) in modele.marques:
                case.police = POLICE_ALERTE
            elif duree == 0:
                case.police = POLICE_DUREE_NULLE
        poser(ws, "%s%d" % (lettre_total, ligne), valeur_duree(agent.total, mode_duree),
              STYLE_TOTAL_COLONNE, format_duree(mode_duree))
        ws.hauteurs[ligne].hauteur = HAUTEUR_LIGNE

    # Ligne des totaux par statut et total général.
    if len(identite) > 1:
        ws.fusionner(ligne_total, PREMIERE_COLONNE, colonne_statut - 1)
    poser(ws, "%s%d" % (lettre_colonne(PREMIERE_COLONNE), ligne_total), "TOTAL",
          {"police": POLICE_TOTAL, "aplat": APLAT_TOTAL, "alignement": ALIGN_DROITE, "bordure": FILET_HAUT})
    for decalage, statut in enumerate(modele.statuts):
        poser(ws, "%s%d" % (lettre_colonne(colonne_statut + decalage), ligne_total),
              valeur_duree(modele.totaux_statuts[statut], mode_duree), STYLE_TOTAL_LIGNE,
              format_duree(mode_duree))
    poser(ws, "%s%d" % (lettre_total, ligne_total), valeur_duree(modele.total_general, mode_duree),
          STYLE_TOTAL_LIGNE, format_duree(mode_duree))
    ws.hauteurs[ligne_total].hauteur = 26

    # Pied du tableau : provenance des données et renvoi vers la feuille « Contrôle ».
    ligne_pied = ligne_total + 2
    poser(ws, "B%d" % ligne_pied,
          "Source : %s — %d plages de statut, %d collaborateurs, %d statuts."
          % (modele.fichier, len(modele.plages), len(modele.agents), len(modele.statuts)), STYLE_PIED)
    if modele.points:
        ligne_pied += 1
        signalees = len({point.numero for point in modele.points
                         if point.numero is not None and point.libelle != LIBELLE_LIGNE_IGNOREE})
        poser(ws, "B%d" % ligne_pied,
              ("%d plages de statut signalées, " % signalees if signalees else "")
              + "%d points d'attention : voir la feuille « Contrôle »." % len(modele.points), STYLE_PIED)

    # Largeur des colonnes adaptée au texte le plus large.
    for decalage, champ in enumerate(identite):
        textes = [LIBELLES_IDENTITE[champ]] + [texte_identite(agent, champ) for agent in modele.agents]
        ws.largeurs[PREMIERE_COLONNE + decalage].largeur = largeur_colonne(
            textes, minimum=10.0 if champ == "iris_id" else 12.0)
    for decalage, statut in enumerate(modele.statuts):
        textes = [statut] + [formater_hms(agent.durees.get(statut, 0)) for agent in modele.agents]
        textes.append(formater_hms(modele.totaux_statuts[statut]))
        ws.largeurs[colonne_statut + decalage].largeur = largeur_colonne(
            textes, minimum=10.0)
    ws.largeurs[colonne_total].largeur = largeur_colonne(
        ["TOTAL", formater_hms(modele.total_general)], minimum=10.0)

    # Les lignes d'en-tête et les colonnes d'identité (jusqu'au nom) restent visibles
    # quand on fait défiler le tableau.
    colonne_gelee = colonne_statut
    if "nom" in identite:
        colonne_gelee = PREMIERE_COLONNE + identite.index("nom") + 1
    ws.volets = "%s%d" % (lettre_colonne(colonne_gelee), LIGNE_PREMIERE_DONNEE)
    ws.filtre = "%s%d:%s%d" % (
        lettre_colonne(PREMIERE_COLONNE), LIGNE_ENTETE, lettre_total, ligne_total - 1)
    configurer_impression(ws, lignes_a_repeter=(LIGNE_TITRE, LIGNE_ENTETE))


def ecrire_feuille_detail(ws: FeuilleXlsx, modele: ModeleTableau, mode_duree: str) -> None:
    """Feuille de détail : toutes les plages de statut, dans l'ordre du fichier source,
    avec de véritables valeurs de date et d'heure."""
    colonnes: List[Tuple[str, str]] = []
    if "date" in modele.colonnes_source:
        colonnes.append(("Date", "date"))
    colonnes += [(LIBELLES_IDENTITE[champ], champ) for champ in modele.champs_identite]
    colonnes.append(("Statut", "statut"))
    if "debut" in modele.colonnes_source:
        colonnes.append(("Début", "debut"))
    if "fin" in modele.colonnes_source:
        colonnes.append(("Fin", "fin"))
    colonnes.append(("Durée", "duree"))
    colonnes.append(("Point d'attention", "alertes"))

    ws.proprietes.couleur_onglet = TEXTE_ATTENUE
    for decalage, (libelle, _) in enumerate(colonnes):
        poser(ws, "%s1" % lettre_colonne(1 + decalage), libelle, STYLE_ENTETE)
    ws.hauteurs[1].hauteur = 28

    for index, plage in enumerate(modele.plages):
        ligne = 2 + index
        bandeau = index % 2 == 1
        alertes = " ; ".join(libelle for libelle, _ in plage.alertes)
        for decalage, (_, nature) in enumerate(colonnes):
            reference = "%s%d" % (lettre_colonne(1 + decalage), ligne)
            if nature == "date":
                case = poser(ws, reference, plage.date if plage.date else (plage.texte_date or None),
                                style_ligne(bandeau))
                if plage.date:
                    case.format_nombre = FORMAT_DATE
            elif nature in ("debut", "fin"):
                case = poser(ws, reference, valeur_heure(plage.debut if nature == "debut" else plage.fin,
                                                            mode_duree),
                                style_ligne(bandeau, ALIGN_DROITE), format_heure(mode_duree))
            elif nature == "duree":
                case = poser(ws, reference, valeur_duree(plage.duree, mode_duree),
                                style_ligne(bandeau, ALIGN_DROITE), format_duree(mode_duree))
            elif nature == "alertes":
                case = poser(ws, reference, alertes or None, style_ligne(bandeau))
                if plage.alertes:
                    case.police = POLICE_ALERTE
            else:
                valeurs = {"iris_id": plage.iris_id, "nom": plage.nom, "equipe": plage.equipe,
                           "projet": plage.projet, "statut": plage.statut}
                poser(ws, reference, valeurs[nature] or None, style_ligne(bandeau))

    # Largeur des colonnes, filtre et volets.
    for decalage, (libelle, nature) in enumerate(colonnes):
        if nature == "date":
            textes = [libelle] + [formater_date(plage.date) or plage.texte_date for plage in modele.plages]
        elif nature in ("debut", "fin"):
            textes = [libelle] + [formater_hms(plage.debut if nature == "debut" else plage.fin)
                                  for plage in modele.plages]
        elif nature == "duree":
            textes = [libelle] + [formater_hms(plage.duree) for plage in modele.plages]
        elif nature == "alertes":
            textes = [libelle] + [" ; ".join(libelle_alerte for libelle_alerte, _ in plage.alertes)
                                   for plage in modele.plages]
        else:
            cle = nature
            textes = [libelle] + [{"iris_id": plage.iris_id, "nom": plage.nom, "equipe": plage.equipe,
                                   "projet": plage.projet, "statut": plage.statut}[cle]
                                  for plage in modele.plages]
        ws.largeurs[1 + decalage].largeur = largeur_colonne(textes)
    ws.volets = "A2"
    ws.filtre = "A1:%s%d" % (lettre_colonne(len(colonnes)), len(modele.plages) + 1)
    configurer_impression(ws, lignes_a_repeter=(1, 1))


LARGEURS_CONTROLE = (8.0, 12.0, 22.0, 11.0, 12.0, 10.0, 10.0, 10.0)   # colonnes C à J : largeurs minimales
LARGEURS_MAXIMALES_CONTROLE = (8.0, 16.0, 44.0, 11.0, 22.0, 12.0, 12.0, 12.0)   # au-delà : retour à la ligne


def ecrire_feuille_controle(ws: FeuilleXlsx, modele: ModeleTableau, mode_duree: str) -> None:
    """Feuille de traçabilité : chiffres de la conversion, points d'attention et mode de lecture."""
    derniere_colonne = PREMIERE_COLONNE + len(LARGEURS_CONTROLE)   # colonne J

    ws.affichage.grille = False
    ws.proprietes.couleur_onglet = ATTENTION
    ws.largeurs[1].largeur = 3
    ws.hauteurs[1].hauteur = 15

    # Largeurs adaptées aux textes réels : chaque libellé tient sur une ligne de sa colonne ; un nom
    # ou un statut très long revient à la ligne dans une case assez haute (voir plus bas).
    textes_libelles = ([chiffre.libelle for chiffre in modele.chiffres] + [titre for titre, _ in modele.notes]
                       + [point.libelle for point in modele.points] + ["Rubrique", "Point d'attention"])
    largeurs = [largeur_colonne(textes_libelles, minimum=34.0)]
    for index, minimum in enumerate(LARGEURS_CONTROLE):
        textes: List[str] = []
        for point in modele.points:
            if index == 0:
                textes.append(str(point.numero or ""))
            elif index == 1:
                textes.append(point.iris_id or "")
            elif index == 2:
                textes.append(point.nom or "")
            elif index == 4:
                textes.append(point.statut or "")
            elif index >= 5:
                seconde_ = (point.debut, point.fin, point.duree)[index - 5]
                if seconde_ is not None:
                    textes.append(formater_hms(seconde_))
        largeurs.append(largeur_colonne(textes, minimum=minimum, maximum=LARGEURS_MAXIMALES_CONTROLE[index]))
    for index, largeur in enumerate(largeurs):
        ws.largeurs[PREMIERE_COLONNE + index].largeur = largeur
    largeur_fusion = sum(largeurs[1:])                      # largeur des plages fusionnées C à J

    for ligne, hauteur in ((LIGNE_TITRE, 28), (LIGNE_SOUS_TITRE, 20)):
        ws.fusionner(ligne, PREMIERE_COLONNE, derniere_colonne)
        ws.hauteurs[ligne].hauteur = hauteur
    poser(ws, "B%d" % LIGNE_TITRE, "Contrôle de la conversion", STYLE_TITRE)
    poser(ws, "B%d" % LIGNE_SOUS_TITRE,
          "Fichier source : %s   |   %s   |   %d points d'attention"
          % (modele.fichier, modele.periode, len(modele.points)), STYLE_SOUS_TITRE)

    ligne = LIGNE_PREMIERE_DONNEE

    # ---- Chiffres de la conversion ----
    ws.fusionner(ligne, 2, derniere_colonne)
    ws.hauteurs[ligne].hauteur = 26
    poser(ws, "B%d" % ligne, "Chiffres de la conversion", STYLE_SECTION)
    ligne += 1
    for colonne, fin, libelle in ((2, 2, "Rubrique"), (3, 5, "Valeur"), (6, derniere_colonne, "Précision")):
        poser_fusion(ws, ligne, colonne, fin, libelle, STYLE_ENTETE_GAUCHE)
    ws.hauteurs[ligne].hauteur = 24
    for index, chiffre in enumerate(modele.chiffres):
        ligne += 1
        bandeau = index % 2 == 1
        poser(ws, "B%d" % ligne, chiffre.libelle, style_ligne(bandeau, ALIGN_GAUCHE, POLICE_LIBELLE))
        valeur = chiffre.valeur
        if chiffre.nature in ("duree", "ecart"):
            valeur = valeur_duree(valeur, mode_duree)
        case = poser_fusion(ws, ligne, 3, 5, valeur, style_ligne(bandeau))
        if chiffre.nature in ("duree", "ecart") and mode_duree == "heure":
            case.format_nombre = FORMAT_DUREE
        if chiffre.nature == "ecart":
            case.police = POLICE_ECART_OK if chiffre.valeur == 0 else POLICE_ECART_KO
        poser_fusion(ws, ligne, 6, derniere_colonne, chiffre.precision, style_ligne(bandeau, ALIGN_GAUCHE_HAUT))
        ws.hauteurs[ligne].hauteur = max(
            HAUTEUR_LIGNE, hauteur_texte(chiffre.precision, sum(largeurs[5:])))

    # ---- Points d'attention ----
    ligne += 2
    ws.fusionner(ligne, 2, derniere_colonne)
    ws.hauteurs[ligne].hauteur = 26
    poser(ws, "B%d" % ligne, "Points d'attention%s" % (" (%d)" % len(modele.points) if modele.points else ""),
          STYLE_SECTION)
    ligne += 1
    if not modele.points:
        texte = ("Aucun point d'attention : toutes les lignes du fichier source ont été comptabilisées et "
                 "les durées sont cohérentes avec les heures de début et de fin.")
        poser_fusion(ws, ligne, 2, derniere_colonne, texte, style_ligne(False, ALIGN_GAUCHE_HAUT))
        ws.hauteurs[ligne].hauteur = hauteur_texte(texte, largeur_fusion)
    else:
        entetes = ("Point d'attention", "Ligne", "IRIS ID", "Collaborateur", "Date", "Statut",
                   "Début", "Fin", "Durée")
        alignements = (ALIGN_GAUCHE, ALIGN_DROITE, ALIGN_GAUCHE, ALIGN_GAUCHE, ALIGN_CENTRE, ALIGN_GAUCHE,
                       ALIGN_DROITE, ALIGN_DROITE, ALIGN_DROITE)
        for decalage, libelle in enumerate(entetes):
            case = poser(ws, "%s%d" % (lettre_colonne(2 + decalage), ligne), libelle, STYLE_ENTETE)
            case.alignement = alignements[decalage]
        ws.hauteurs[ligne].hauteur = 28
        for index, point in enumerate(modele.points):
            ligne += 1
            bandeau = index % 2 == 1
            poser(ws, "B%d" % ligne, point.libelle,
                  style_ligne(bandeau, ALIGN_GAUCHE, POLICE_ALERTE_GRAS
                              if point.libelle != LIBELLE_LIGNE_IGNOREE else POLICE_TEXTE))
            poser(ws, "C%d" % ligne, point.numero, style_ligne(bandeau, ALIGN_DROITE))
            poser(ws, "D%d" % ligne, point.iris_id or None, style_ligne(bandeau))
            poser(ws, "E%d" % ligne, point.nom or None, style_ligne(bandeau, ALIGN_GAUCHE_RETOUR))
            case = poser(ws, "F%d" % ligne, point.date, style_ligne(bandeau, ALIGN_CENTRE))
            case.format_nombre = FORMAT_DATE
            poser(ws, "G%d" % ligne, point.statut or None, style_ligne(bandeau, ALIGN_GAUCHE_RETOUR))
            poser(ws, "H%d" % ligne, valeur_heure(point.debut, mode_duree), style_ligne(bandeau, ALIGN_DROITE),
                  format_heure(mode_duree))
            poser(ws, "I%d" % ligne, valeur_heure(point.fin, mode_duree), style_ligne(bandeau, ALIGN_DROITE),
                  format_heure(mode_duree))
            poser(ws, "J%d" % ligne, valeur_duree(point.duree, mode_duree), style_ligne(bandeau, ALIGN_DROITE),
                  format_duree(mode_duree))
            # Nom et statut : retour à la ligne s'ils sont plus larges que leur colonne.
            ws.hauteurs[ligne].hauteur = max(
                HAUTEUR_LIGNE,
                hauteur_texte(point.nom or "", largeurs[3]) if point.nom else 0,
                hauteur_texte(point.statut or "", largeurs[5]) if point.statut else 0)
            ligne += 1
            poser_fusion(ws, ligne, 2, derniere_colonne, point.precision, STYLE_EXPLICATION)
            ws.hauteurs[ligne].hauteur = hauteur_texte(point.precision, largeur_fusion)

    # ---- Mode de lecture ----
    ligne += 2
    ws.fusionner(ligne, 2, derniere_colonne)
    ws.hauteurs[ligne].hauteur = 26
    poser(ws, "B%d" % ligne, "Mode de lecture du classeur", STYLE_SECTION)
    for titre, texte in modele.notes:
        ligne += 1
        poser(ws, "B%d" % ligne, titre, {"police": POLICE_LIBELLE, "alignement": ALIGN_GAUCHE_HAUT})
        poser_fusion(ws, ligne, 3, derniere_colonne, texte, {"police": POLICE_TEXTE, "alignement": ALIGN_GAUCHE_HAUT})
        ws.hauteurs[ligne].hauteur = max(
            hauteur_texte(texte, largeur_fusion), hauteur_texte(titre, largeurs[0]))

    configurer_impression(ws)


def creer_classeur(modele: ModeleTableau, mode_duree: str) -> ClasseurXlsx:
    """Classeur de sortie et ses trois feuilles : « Suivi statuts », « Détail » et « Contrôle »."""
    classeur = ClasseurXlsx()
    ecrire_feuille_suivi(classeur.ajouter_feuille("Suivi statuts"), modele, mode_duree)
    ecrire_feuille_detail(classeur.ajouter_feuille("Détail"), modele, mode_duree)
    ecrire_feuille_controle(classeur.ajouter_feuille("Contrôle"), modele, mode_duree)
    classeur.proprietes.auteur = "Z.ai"
    classeur.proprietes.titre = "Suivi des statuts des collaborateurs"
    classeur.proprietes.sujet = "Tableau de suivi des statuts — %s" % modele.fichier
    return classeur


def enregistrer(classeur: ClasseurXlsx, chemin: str) -> None:
    """Écrit le classeur dans un fichier temporaire, puis le renomme : un fichier de sortie
    existant n'est remplacé que si l'écriture a réussi."""
    dossier = os.path.dirname(os.path.abspath(chemin))
    if not os.path.isdir(dossier):
        raise ErreurConversion("Le dossier de sortie n'existe pas : %s" % dossier)
    descripteur, chemin_temporaire = tempfile.mkstemp(dir=dossier, prefix=".suivi_statuts_", suffix=".tmp")
    os.close(descripteur)
    # Un fichier temporaire n'est accessible qu'à son créateur : le classeur reçoit les droits
    # habituels d'un fichier créé par l'utilisateur.
    masque = os.umask(0)
    os.umask(masque)
    os.chmod(chemin_temporaire, 0o666 & ~masque)
    try:
        classeur.ecrire(chemin_temporaire)
        os.replace(chemin_temporaire, chemin)
    except OSError as exc:
        raise ErreurConversion(
            "Le classeur n'a pas pu être écrit (%s) : vérifier que le fichier de sortie n'est pas "
            "ouvert dans un autre programme." % exc) from exc
    finally:
        if os.path.exists(chemin_temporaire):
            os.remove(chemin_temporaire)


# ============================================================================
#  7. Ligne de commande
# ============================================================================

def chemin_sortie_par_defaut(chemin_entree: str) -> str:
    """Par défaut : même dossier que le fichier source, même nom suivi de « _suivi_statuts »."""
    return os.path.splitext(chemin_entree)[0] + "_suivi_statuts.xlsx"


def convertir(chemin_entree: str, chemin_sortie: str, ordre_statuts: str = "alpha",
              mode_duree: str = "heure") -> ModeleTableau:
    """Lit le fichier source, construit le tableau de suivi et écrit le classeur de sortie.
    Cette fonction peut être appelée depuis un autre programme :
        from suivi_statuts_collaborateurs import convertir
        convertir("extraction.xls", "suivi.xlsx")"""
    extraction = lire_extraction(chemin_entree)
    plages, ignorees = interpreter_lignes(extraction)
    if not plages:
        raisons = "; ".join(sorted({ignoree.raison for ignoree in ignorees}))
        raise ErreurConversion("Aucune ligne du fichier n'a pu être comptabilisée (%s)." % raisons)
    reperer_chevauchements(plages)
    modele = construire_modele(extraction, plages, ignorees, ordre_statuts, mode_duree)
    enregistrer(creer_classeur(modele, mode_duree), chemin_sortie)
    return modele


class AideEnFrancais(argparse.RawDescriptionHelpFormatter):
    """Aide de la ligne de commande entièrement en français (« Utilisation : », « Options : »…)."""
    TITRES = {"positional arguments": "Argument", "options": "Options"}

    def add_usage(self, usage, actions, groups, prefix=None):
        super().add_usage(usage, actions, groups, prefix="Utilisation : ")

    def start_section(self, heading):
        super().start_section(self.TITRES.get(heading, heading))


MOTIF_CHOIX_REFUSE = re.compile(r"argument (--?[a-z]+): invalid choice: '([^']*)' \(choose from (.*)\)")


class AnalyseurFrancais(argparse.ArgumentParser):
    """Analyseur d'arguments dont les messages d'erreur sont en français."""

    def __init__(self, *args: Any, **kwargs: Any) -> None:
        kwargs["add_help"] = False
        super().__init__(*args, **kwargs)

    def _get_formatter(self) -> argparse.HelpFormatter:
        return AideEnFrancais(prog=self.prog)

    def error(self, message: str) -> None:
        choix = MOTIF_CHOIX_REFUSE.match(message)
        if choix:
            message = "l'option %s n'accepte pas la valeur « %s » ; valeurs acceptées : %s." % choix.groups()
        else:
            message = (message.replace("the following arguments are required:", "argument obligatoire absent :")
                      .replace("unrecognized arguments:", "argument ou option inconnu :"))
        self.print_usage(sys.stderr)
        self.exit(2, "Erreur : %s\n" % message)


def analyser_arguments(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parseur = AnalyseurFrancais(
        prog="suivi_statuts_collaborateurs.py",
        description="Convertit une extraction d'activités en un tableau de suivi des statuts des "
                    "collaborateurs : une ligne par collaborateur, une colonne par statut, la durée "
                    "passée dans chaque statut au format hh:mm:ss. Le résultat est un classeur Excel "
                    "(.xlsx) qui contient aussi le détail des plages et le contrôle de la conversion. "
                    "Lancé sans aucun argument, l'outil ouvre une boîte de dialogue pour choisir le "
                    "fichier à convertir.",
        epilog="Exemples :\n"
               "  python suivi_statuts_collaborateurs.py Basic_Fit_Mada_09-12-2026.xls\n"
               "  python suivi_statuts_collaborateurs.py extraction.csv -o suivi.xlsx --ordre duree\n"
               "  python suivi_statuts_collaborateurs.py extraction.xls --duree texte",
        formatter_class=AideEnFrancais)
    parseur.add_argument("-h", "--help", action="help", default=argparse.SUPPRESS,
                         help="afficher ce message d'aide et quitter")
    parseur.add_argument("source", help="fichier d'extraction à convertir (.xls, .xlsx, .csv)")
    parseur.add_argument("-o", "--sortie", metavar="FICHIER",
                         help="classeur .xlsx à écrire ; par défaut, un fichier « <nom du fichier "
                              "source>_suivi_statuts.xlsx » dans le dossier du fichier source")
    parseur.add_argument("--ordre", choices=("alpha", "duree", "source"), default="alpha",
                         help="ordre des colonnes de statuts : alpha (ordre alphabétique, par défaut), "
                              "duree (durée totale décroissante) ou source (ordre d'apparition dans "
                              "le fichier)")
    parseur.add_argument("--duree", choices=("heure", "texte"), default="heure",
                         help="écriture des durées : heure (valeurs horaires d'Excel affichées en "
                              "hh:mm:ss, par défaut) ou texte (textes « hh:mm:ss »)")
    parseur.add_argument("--version", action="version", version="%s %s" % (NOM_OUTIL, VERSION_OUTIL),
                         help="afficher le numéro de version et quitter")
    parseur.add_argument("--sans-attente", action="store_true",
                         help="ne pas attendre l'appui sur Entrée avant de terminer (sous Windows, quand le "
                              "script est lancé par un double-clic, cette attente laisse le temps de lire "
                              "le résultat)")
    return parseur.parse_args(argv)


def demander_fichier(titre: str) -> str:
    """Boîte de dialogue « Ouvrir » ; renvoie le chemin choisi, ou une chaîne vide si l'on annule."""
    import tkinter
    from tkinter import filedialog
    racine = tkinter.Tk()
    racine.withdraw()
    racine.attributes("-topmost", True)
    try:
        return filedialog.askopenfilename(
            parent=racine, title=titre,
            filetypes=[("Extraction", "*.xls *.xlsx *.csv *.tsv *.txt"), ("Tous les fichiers", "*.*")]) or ""
    finally:
        racine.destroy()


def annoncer(titre: str, texte: str, question: bool = False) -> bool:
    """Affiche un message dans une boîte de dialogue ; avec « question », pose une question oui/non."""
    import tkinter
    from tkinter import messagebox
    racine = tkinter.Tk()
    racine.withdraw()
    racine.attributes("-topmost", True)
    try:
        if question:
            return bool(messagebox.askyesno(titre, texte, parent=racine))
        messagebox.showinfo(titre, texte, parent=racine)
        return True
    finally:
        racine.destroy()


def ouvrir_fichier(chemin: str) -> None:
    """Ouvre un fichier avec le logiciel habituel du système (Excel, en général)."""
    try:
        if os.name == "nt":
            os.startfile(chemin)      # type: ignore[attr-defined]   (existe sous Windows)
        elif sys.platform == "darwin":
            subprocess.call(["open", chemin])
        else:
            subprocess.call(["xdg-open", chemin])
    except OSError as exc:
        print("Le classeur n'a pas pu être ouvert automatiquement (%s)." % exc, file=sys.stderr)


def aide_rapide() -> int:
    """Message court quand aucun fichier n'est indiqué et qu'aucune boîte de dialogue ne peut s'ouvrir."""
    print("Aucun fichier à convertir n'a été indiqué.\n\n"
          "Utilisation : python suivi_statuts_collaborateurs.py <fichier d'extraction> [-o sortie.xlsx]\n"
          "Sous Windows, vous pouvez aussi glisser le fichier d'extraction sur l'icône de ce script.\n"
          "Options complètes : python suivi_statuts_collaborateurs.py --help", file=sys.stderr)
    return 2


def mode_guide(avec_boites: bool = True) -> int:
    """Lancement sans argument (double-clic sur le script, par exemple) : le fichier à convertir
    est choisi dans une boîte de dialogue, et le résultat est annoncé de la même façon."""
    if not avec_boites:
        return aide_rapide()
    try:
        source = demander_fichier("Choisir le fichier d'extraction à convertir")
    except Exception as exc:      # module tkinter absent, pas d'écran (session à distance, serveur…)
        print("Impossible d'ouvrir une boîte de dialogue (%s)." % exc, file=sys.stderr)
        return aide_rapide()
    if not source:
        return 0                  # l'utilisateur a annulé
    chemin_sortie = chemin_sortie_par_defaut(source)
    try:
        modele = convertir(source, chemin_sortie)
    except ErreurConversion as exc:
        annoncer("Conversion impossible", "Le fichier n'a pas pu être converti.\n\n%s" % exc)
        return 1
    texte = ("Le tableau de suivi est prêt :\n%s\n\n%d collaborateurs, %d statuts, %d plages de statut.\n"
             "Durée totale : %s." % (chemin_sortie, len(modele.agents), len(modele.statuts),
                                     len(modele.plages), formater_hms(modele.total_general)))
    if modele.points:
        texte += "\n\n%d points d'attention : voir la feuille « Contrôle » du classeur." % len(modele.points)
    if annoncer("Conversion terminée", texte + "\n\nVoulez-vous ouvrir le classeur ?", question=True):
        ouvrir_fichier(chemin_sortie)
    return 0


def main(argv: Optional[Sequence[str]] = None, avec_boites: bool = True) -> int:
    """Point d'entrée de la ligne de commande. Lancé sans aucun argument, l'outil ouvre une
    boîte de dialogue pour choisir le fichier à convertir."""
    adapter_sorties()
    if argv is None:
        argv = sys.argv[1:]
    if not argv:
        return mode_guide(avec_boites)
    arguments = analyser_arguments(argv)
    chemin_entree = arguments.source
    chemin_sortie = arguments.sortie or chemin_sortie_par_defaut(chemin_entree)
    try:
        if os.path.abspath(chemin_sortie) == os.path.abspath(chemin_entree):
            raise ErreurConversion(
                "Le fichier de sortie ne peut pas être le fichier source lui-même : indiquez un autre "
                "nom avec l'option -o.")
        if not chemin_sortie.lower().endswith(".xlsx"):
            raise ErreurConversion(
                "Le classeur produit est au format .xlsx : le nom du fichier de sortie doit se terminer "
                "par .xlsx (reçu : %s)." % os.path.basename(chemin_sortie))
        modele = convertir(chemin_entree, chemin_sortie, arguments.ordre, arguments.duree)
    except ErreurConversion as exc:
        print("Erreur : %s" % exc, file=sys.stderr)
        return 1
    print("Classeur écrit : %s" % chemin_sortie)
    print("  %d collaborateurs, %d statuts, %d plages de statut"
          % (len(modele.agents), len(modele.statuts), len(modele.plages)))
    print("  Durée totale : %s" % formater_hms(modele.total_general))
    if modele.points:
        print("  %d points d'attention : voir la feuille « Contrôle »." % len(modele.points))
    return 0


def attendre_avant_de_terminer() -> None:
    """Sous Windows, la fenêtre de console ouverte par un double-clic ou un glisser-déposer se
    referme aussitôt. Quand une personne est devant le clavier, on attend donc sa validation
    pour qu'elle ait le temps de lire le résultat ou le message d'erreur."""
    if os.name != "nt" or not sys.argv[1:] or "--sans-attente" in sys.argv[1:]:
        return
    try:
        if sys.stdin is not None and sys.stdin.isatty():
            input("Appuyez sur Entrée pour terminer.")
    except (EOFError, OSError):
        pass


def demarrer() -> int:
    """Code de retour du programme. Une erreur inattendue est annoncée en français avant le
    détail technique, pour qu'elle puisse être transmise telle quelle."""
    try:
        return main()
    except KeyboardInterrupt:
        print("\nOpération annulée.", file=sys.stderr)
        return 130
    except SystemExit as exc:
        return exc.code if isinstance(exc.code, int) else (0 if exc.code is None else 1)
    except Exception as exc:
        print("Erreur inattendue pendant la conversion (%s : %s).\n"
              "Transmettez les lignes ci-dessous, avec la version de Python utilisée, pour obtenir de "
              "l'aide.\n" % (type(exc).__name__, exc), file=sys.stderr)
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    _code = demarrer()
    attendre_avant_de_terminer()
    sys.exit(_code)

