"""Hypothèses du modèle DCF : valeurs par défaut, conversion et lecture Excel.

Les hypothèses sont manipulées sous forme de dictionnaire ``{clé: valeur}``.
Les clés sont celles affichées dans la colonne « Clé Python » de l'onglet
« Hypothèses » du rapport : un rapport déjà généré peut donc être modifié dans
Excel puis réimporté (dans l'application ou via ``--hypotheses`` en ligne de
commande) pour relancer une valorisation avec ces hypothèses.
"""

from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Any, BinaryIO, Literal
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

TypeHypothese = Literal["taux", "booleen", "entier", "decimal"]
Hypotheses = dict[str, Any]

NOM_ONGLET_HYPOTHESES = "Hypothèses"


@dataclass(frozen=True)
class HypotheseMeta:
    """Description d'une hypothèse DCF (libellé, bornes et pas pour l'interface)."""

    cle: str
    libelle: str
    defaut: float | int | bool
    description: str
    type: TypeHypothese
    minimum: float = 0.0
    maximum: float = 1.0
    pas: float = 0.0025


HYPOTHESES_DCF_META: tuple[HypotheseMeta, ...] = (
    HypotheseMeta(
        "rf_europe",
        "Taux sans risque Europe",
        0.030,
        "Proxy du taux sans risque pour les sociétés cotées en zone euro.",
        "taux",
        0.0,
        0.15,
    ),
    HypotheseMeta(
        "rf_us_defaut",
        "Taux sans risque US par défaut",
        0.042,
        "Valeur utilisée si la récupération du taux US à 10 ans (^TNX) échoue.",
        "taux",
        0.0,
        0.15,
    ),
    HypotheseMeta(
        "prime_risque_marche",
        "Prime de risque marché",
        0.055,
        "Prime de risque utilisée dans le CAPM.",
        "taux",
        0.0,
        0.20,
    ),
    HypotheseMeta(
        "utiliser_beta_manuel",
        "Utiliser bêta manuel ?",
        False,
        "Si Oui, le modèle utilise le bêta manuel au lieu du bêta récupéré automatiquement.",
        "booleen",
    ),
    HypotheseMeta(
        "beta_manuel",
        "Bêta manuel",
        1.00,
        "Bêta utilisé si l'option bêta manuel est activée (entre 0 et 3).",
        "decimal",
        0.05,
        3.0,
        0.05,
    ),
    HypotheseMeta(
        "spread_min_dette",
        "Spread minimum coût de la dette",
        0.010,
        "Spread minimum ajouté au taux sans risque pour le coût de la dette.",
        "taux",
        0.0,
        0.10,
    ),
    HypotheseMeta(
        "spread_dette_defaut",
        "Spread dette par défaut",
        0.015,
        "Spread utilisé si le coût de la dette ne peut pas être calculé.",
        "taux",
        0.0,
        0.10,
    ),
    HypotheseMeta(
        "taux_impot_normalise",
        "Taux d'impôt normalisé",
        0.250,
        "Taux d'impôt utilisé si le taux effectif est incohérent ou indisponible.",
        "taux",
        0.0,
        0.50,
    ),
    HypotheseMeta(
        "croissance_perpetuelle",
        "Croissance perpétuelle",
        0.020,
        "Taux de croissance terminale utilisé dans le modèle de Gordon-Shapiro.",
        "taux",
        -0.02,
        0.06,
    ),
    HypotheseMeta(
        "plafond_croissance",
        "Plafond croissance explicite",
        0.050,
        "Plafond appliqué au taux de croissance retenu pour la projection DCF.",
        "taux",
        -0.10,
        0.30,
    ),
    HypotheseMeta(
        "horizon_dcf",
        "Horizon DCF en années",
        5,
        "Nombre d'années de projection explicite.",
        "entier",
        1,
        15,
        1,
    ),
    HypotheseMeta(
        "poids_g_historique",
        "Poids croissance historique",
        0.100,
        "Poids du CAGR historique du FCFF dans le g pondéré.",
        "taux",
        0.0,
        1.0,
        0.05,
    ),
    HypotheseMeta(
        "poids_g_consensus",
        "Poids croissance consensus",
        0.450,
        "Poids de la croissance long terme des analystes dans le g pondéré.",
        "taux",
        0.0,
        1.0,
        0.05,
    ),
    HypotheseMeta(
        "poids_g_fondamental",
        "Poids croissance fondamentale",
        0.450,
        "Poids de la croissance fondamentale (ROE × taux de rétention) dans le g pondéré.",
        "taux",
        0.0,
        1.0,
        0.05,
    ),
)

META_PAR_CLE: dict[str, HypotheseMeta] = {meta.cle: meta for meta in HYPOTHESES_DCF_META}

HYPOTHESES_DCF_DEFAUT: Hypotheses = {meta.cle: meta.defaut for meta in HYPOTHESES_DCF_META}

CLES_POIDS = ("poids_g_historique", "poids_g_consensus", "poids_g_fondamental")


class FichierHypothesesInvalide(ValueError):
    """Le classeur fourni n'est pas lisible ou ne contient pas d'onglet Hypothèses."""


def convertir_booleen(valeur: Any, valeur_defaut: bool = False) -> bool:
    """Convertit une saisie Excel (Oui/Non, True/False, 1/0, yes/no) en booléen."""
    if valeur is None or valeur == "":
        return valeur_defaut
    if isinstance(valeur, bool):
        return valeur
    if isinstance(valeur, (int, float)):
        return bool(valeur)
    if isinstance(valeur, str):
        texte = valeur.strip().lower()
        if texte in {"oui", "yes", "true", "vrai", "1", "o", "y"}:
            return True
        if texte in {"non", "no", "false", "faux", "0", "n"}:
            return False
    return valeur_defaut


def convertir_nombre(valeur: Any, valeur_defaut: float, est_taux: bool = False) -> float:
    """Convertit une saisie Excel en nombre.

    Accepte ``0.03``, ``"0,03"``, ``"3%"``. Pour un taux, une valeur supérieure
    à 1 saisie sans « % » (``3``) est interprétée comme un pourcentage (3 %).
    Une saisie illisible renvoie ``valeur_defaut``.
    """
    if valeur is None or valeur == "" or isinstance(valeur, bool):
        return valeur_defaut

    try:
        if isinstance(valeur, str):
            texte = valeur.strip().replace(" ", "").replace(" ", "").replace(",", ".")
            if texte.endswith("%"):
                return float(texte[:-1]) / 100
            nombre = float(texte)
        else:
            nombre = float(valeur)
    except (TypeError, ValueError):
        return valeur_defaut

    if nombre != nombre:  # NaN
        return valeur_defaut
    if est_taux and abs(nombre) > 1:
        return nombre / 100
    return nombre


def convertir_hypothese(cle: str, valeur: Any) -> Any:
    """Convertit la valeur d'une hypothèse selon son type déclaré."""
    meta = META_PAR_CLE[cle]
    if meta.type == "booleen":
        return convertir_booleen(valeur, bool(meta.defaut))
    nombre = convertir_nombre(valeur, float(meta.defaut), est_taux=meta.type == "taux")
    if meta.type == "entier":
        return round(nombre)
    return nombre


def normaliser_hypotheses(hypotheses: Hypotheses | None = None) -> Hypotheses:
    """Complète, convertit et sécurise un jeu d'hypothèses.

    - les clés absentes reprennent leur valeur par défaut, les clés inconnues sont ignorées ;
    - l'horizon est un entier compris entre 1 et 15 ;
    - le bêta manuel doit être dans ]0 ; 3], sinon 1,00 ;
    - les poids de croissance sont ramenés à une somme de 1.
    """
    finales: Hypotheses = dict(HYPOTHESES_DCF_DEFAUT)

    for cle, valeur in (hypotheses or {}).items():
        if cle in META_PAR_CLE:
            finales[cle] = convertir_hypothese(cle, valeur)

    horizon = META_PAR_CLE["horizon_dcf"]
    finales["horizon_dcf"] = int(min(max(finales["horizon_dcf"], horizon.minimum), horizon.maximum))

    if not 0 < finales["beta_manuel"] <= 3:
        finales["beta_manuel"] = 1.0

    poids = [max(0.0, float(finales[cle])) for cle in CLES_POIDS]
    somme = sum(poids)
    if somme <= 0:
        for cle in CLES_POIDS:
            finales[cle] = HYPOTHESES_DCF_DEFAUT[cle]
    else:
        for cle, valeur in zip(CLES_POIDS, poids, strict=True):
            finales[cle] = valeur / somme

    return finales


def lire_hypotheses_excel(source: str | Path | bytes | BinaryIO) -> Hypotheses:
    """Lit l'onglet « Hypothèses » d'un rapport existant.

    ``source`` peut être un chemin, le contenu binaire du fichier ou un objet
    fichier (par exemple un fichier déposé dans Streamlit).

    Lève :class:`FichierHypothesesInvalide` si le classeur est illisible ou ne
    contient pas d'onglet « Hypothèses ».
    """
    if isinstance(source, bytes):
        source = BytesIO(source)

    try:
        wb = load_workbook(source, data_only=True, read_only=True)
    except (BadZipFile, KeyError, InvalidFileException, OSError) as exc:
        raise FichierHypothesesInvalide("Le fichier fourni n'est pas un classeur Excel (.xlsx) lisible.") from exc

    try:
        if NOM_ONGLET_HYPOTHESES not in wb.sheetnames:
            raise FichierHypothesesInvalide(f"Le classeur ne contient pas d'onglet « {NOM_ONGLET_HYPOTHESES} ».")
        lues: Hypotheses = {}
        for ligne in wb[NOM_ONGLET_HYPOTHESES].iter_rows(min_row=2, max_col=4, values_only=True):
            if len(ligne) < 4:
                continue
            valeur, cle = ligne[1], ligne[3]
            if isinstance(cle, str) and cle.strip() in META_PAR_CLE:
                lues[cle.strip()] = valeur
    finally:
        wb.close()

    return normaliser_hypotheses(lues)


def charger_hypotheses(nom_fichier: str | Path | None) -> Hypotheses:
    """Hypothèses lues dans ``nom_fichier`` si possible, valeurs par défaut sinon."""
    if nom_fichier is None or not Path(nom_fichier).exists():
        return normaliser_hypotheses()
    try:
        return lire_hypotheses_excel(nom_fichier)
    except FichierHypothesesInvalide:
        return normaliser_hypotheses()
