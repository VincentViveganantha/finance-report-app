"""Mise en forme des onglets du rapport Excel."""

from __future__ import annotations

import math
from typing import Any

import numpy as np
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

BLEU_FONCE = "1F4E78"
BLEU_CLAIR = "D9EAF7"
GRIS_CLAIR = "F2F2F2"
VERT = "C6EFCE"
JAUNE = "FFEB9C"
ROUGE = "FFC7CE"

FORMATS_NOMBRE = {
    "pourcentage": "0.00%",
    "montant": "#,##0",
    "prix": "#,##0.00",
    "nombre": "#,##0",
    "multiple": '0.00"x"',
    "texte": "@",
    "facteur": "0.0000",
    "jours": "0.0",
}
FORMAT_RATIO = "0.00"
FORMAT_MONTANT_ETATS = '#,##0 ;-#,##0 ;"-" ;@'


def valeur_excel(valeur: Any) -> Any:
    """Prépare une valeur pour openpyxl : types numpy convertis, NaN/inf → cellule vide."""
    if isinstance(valeur, np.generic):
        valeur = valeur.item()
    if isinstance(valeur, float) and not math.isfinite(valeur):
        return None
    return valeur


def format_nombre(type_format: str | None, defaut: str = FORMAT_RATIO) -> str:
    return FORMATS_NOMBRE.get(type_format or "", defaut)


def styler_entete(ws: Worksheet, ligne: int = 1, fonce: bool = True, nb_colonnes: int | None = None) -> None:
    """En-tête bleu foncé (texte blanc) ou gris clair (texte gras)."""
    remplissage = PatternFill("solid", fgColor=BLEU_FONCE if fonce else GRIS_CLAIR)
    police = Font(color="FFFFFF", bold=True) if fonce else Font(bold=True)
    derniere = nb_colonnes or ws.max_column
    for colonne in range(1, derniere + 1):
        cellule = ws.cell(row=ligne, column=colonne)
        cellule.fill = remplissage
        cellule.font = police
        cellule.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def ajuster_largeurs(ws: Worksheet, maximum: int = 50) -> None:
    """Largeur de colonne calée sur le contenu le plus long (bornée)."""
    for indice, colonne in enumerate(ws.iter_cols(), start=1):
        longueur = max((len(str(c.value)) for c in colonne if c.value is not None), default=0)
        ws.column_dimensions[get_column_letter(indice)].width = min(longueur + 2, maximum)


def formater_feuille_valeurs(ws: Worksheet, gras: tuple[str, ...] = ()) -> None:
    """Onglets « Paramètre / Valeur / Format » : la colonne C pilote le format de B."""
    if ws.max_row < 2:
        return
    styler_entete(ws)
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 14

    for ligne in range(2, ws.max_row + 1):
        ws[f"B{ligne}"].number_format = format_nombre(ws[f"C{ligne}"].value)
        ws[f"C{ligne}"].font = Font(color="808080", italic=True)
        if ws[f"A{ligne}"].value in gras:
            ws[f"A{ligne}"].font = Font(bold=True)
            ws[f"B{ligne}"].font = Font(bold=True)
    ws.freeze_panes = "A2"


def formater_feuille_controle_donnees(ws: Worksheet) -> None:
    styler_entete(ws)
    for colonne, largeur in zip("ABCDE", (25, 35, 14, 70, 70), strict=True):
        ws.column_dimensions[colonne].width = largeur

    couleurs = {"OK": VERT, "Attention": JAUNE, "Erreur": ROUGE, "Manquant": ROUGE}
    for ligne in range(2, ws.max_row + 1):
        couleur = couleurs.get(ws[f"C{ligne}"].value)
        if couleur:
            ws[f"C{ligne}"].fill = PatternFill("solid", fgColor=couleur)
        for colonne in "DE":
            ws[f"{colonne}{ligne}"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def formater_feuille_fcff_historique(ws: Worksheet) -> None:
    styler_entete(ws)
    ws.column_dimensions["A"].width = 32
    for indice in range(2, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(indice)].width = 18

    for ligne in range(2, ws.max_row + 1):
        est_taux = ws[f"A{ligne}"].value == "Taux d'impôt retenu"
        for indice in range(2, ws.max_column + 1):
            ws.cell(row=ligne, column=indice).number_format = "0.00%" if est_taux else "#,##0"
    ws.freeze_panes = "B2"


def formater_feuille_tableau(ws: Worksheet, format_valeurs: str) -> None:
    """États financiers et ratios : libellés en colonne A, une colonne par exercice."""
    ajuster_largeurs(ws)
    styler_entete(ws)
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 30)
    for cellules in ws.iter_rows(min_row=2, min_col=2):
        for cellule in cellules:
            cellule.number_format = format_valeurs
    for ligne in range(2, ws.max_row + 1):
        ws[f"A{ligne}"].font = Font(bold=False)
        ws[f"A{ligne}"].alignment = Alignment(horizontal="left")
    ws.freeze_panes = "B2"
