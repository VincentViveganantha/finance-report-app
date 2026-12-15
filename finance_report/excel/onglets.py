"""Onglets calculés du rapport : DCF en formules, sensibilité, hypothèses, dashboard.

Les onglets DCF sont écrits en formules Excel (et non en valeurs figées) pour
que le modèle reste auditable et modifiable directement dans le classeur.
Le bloc d'inputs de l'onglet « DCF Détaillé » (colonne G) est la référence
unique des formules des autres onglets.
"""

from __future__ import annotations

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from finance_report.dcf import (
    ParametresDCF,
    croissances_sensibilite,
    taux_actualisation_sensibilite,
)
from finance_report.excel.formats import (
    BLEU_CLAIR,
    BLEU_FONCE,
    JAUNE,
    VERT,
    format_nombre,
    styler_entete,
    valeur_excel,
)
from finance_report.hypotheses import HYPOTHESES_DCF_META, Hypotheses

ONGLET_DETAIL = "DCF Détaillé"
ONGLET_SYNTHESE = "Synthèse DCF"
ONGLET_SENSIBILITE = "Sensibilité DCF"
ONGLET_DASHBOARD = "Dashboard"

# Cellules d'inputs de l'onglet « DCF Détaillé »
REF_FCF = "$G$2"
REF_G = "$G$3"
REF_WACC = "$G$4"
REF_G_PERP = "$G$5"
REF_DETTE_NETTE = "$G$6"
REF_ACTIONS = "$G$7"
REF_PRIX = "$G$8"
REF_CHANGE = "$G$9"


def _ref(onglet: str, cellule: str) -> str:
    return f"'{onglet}'!{cellule}"


def lignes_resultats_detail(horizon: int) -> dict[str, int]:
    """Numéros de ligne des résultats de l'onglet « DCF Détaillé »."""
    debut = horizon + 3
    noms = [
        "somme_flux",
        "valeur_terminale",
        "valeur_terminale_actualisee",
        "valeur_entreprise",
        "dette_nette",
        "valeur_fonds_propres",
        "nb_actions",
        "prix_cible",
        "prix_marche",
        "marge_securite",
    ]
    return {nom: debut + i for i, nom in enumerate(noms)}


def ecrire_onglet_dcf_detaille(ws: Worksheet, p: ParametresDCF) -> dict[str, int]:
    """Projection année par année et passage à la valeur par action, en formules."""
    horizon = p.horizon

    for colonne, titre in zip(
        "ABCD", ("Année", "FCF projeté", "Facteur d'actualisation", "FCF actualisé"), strict=True
    ):
        ws[f"{colonne}1"] = titre
    styler_entete(ws, nb_colonnes=4)

    ws["F1"] = "Inputs DCF"
    ws["G1"] = "Valeur"
    ws["F1"].font = ws["G1"].font = Font(bold=True, color="FFFFFF")
    ws["F1"].fill = ws["G1"].fill = PatternFill("solid", fgColor=BLEU_FONCE)

    inputs = [
        ("FCF actuel", p.fcf_actuel, "montant"),
        ("g retenu", p.g_final, "pourcentage"),
        ("WACC", p.wacc, "pourcentage"),
        ("Croissance perpétuelle", p.g_perp, "pourcentage"),
        ("Dette nette", p.dette_nette, "montant"),
        ("Nombre d'actions", p.nb_actions, "nombre"),
        ("Prix du marché", p.prix_actuel, "prix"),
        ("Change (devise états → cotation)", p.taux_change, "facteur"),
    ]
    saisie = PatternFill("solid", fgColor="FFF2CC")
    for ligne, (libelle, valeur, fmt) in enumerate(inputs, start=2):
        ws[f"F{ligne}"] = libelle
        ws[f"G{ligne}"] = valeur_excel(valeur)
        ws[f"G{ligne}"].number_format = format_nombre(fmt)
        ws[f"G{ligne}"].fill = saisie

    for ligne in range(2, horizon + 2):
        ws[f"A{ligne}"] = ligne - 1
        ws[f"B{ligne}"] = f"={REF_FCF}*(1+{REF_G})^A{ligne}"
        ws[f"C{ligne}"] = f"=1/(1+{REF_WACC})^A{ligne}"
        ws[f"D{ligne}"] = f"=B{ligne}*C{ligne}"
        ws[f"A{ligne}"].number_format = "0"
        ws[f"B{ligne}"].number_format = format_nombre("montant")
        ws[f"C{ligne}"].number_format = format_nombre("facteur")
        ws[f"D{ligne}"].number_format = format_nombre("montant")

    r = lignes_resultats_detail(horizon)
    derniere_annee = horizon + 1
    resultats = [
        ("somme_flux", "Somme des FCF actualisés", f"=SUM(D2:D{derniere_annee})", "montant"),
        ("valeur_terminale", "Valeur terminale",
         f"=B{derniere_annee}*(1+{REF_G_PERP})/({REF_WACC}-{REF_G_PERP})", "montant"),
        ("valeur_terminale_actualisee", "Valeur terminale actualisée",
         f"=D{r['valeur_terminale']}/(1+{REF_WACC})^{horizon}", "montant"),
        ("valeur_entreprise", "Valeur d'entreprise",
         f"=D{r['somme_flux']}+D{r['valeur_terminale_actualisee']}", "montant"),
        ("dette_nette", "Dette nette", f"={REF_DETTE_NETTE}", "montant"),
        ("valeur_fonds_propres", "Valeur des capitaux propres",
         f"=D{r['valeur_entreprise']}-D{r['dette_nette']}", "montant"),
        ("nb_actions", "Nombre d'actions", f"={REF_ACTIONS}", "nombre"),
        ("prix_cible", "Prix cible (devise de cotation)",
         f"=D{r['valeur_fonds_propres']}/D{r['nb_actions']}*{REF_CHANGE}", "prix"),
        ("prix_marche", "Prix du marché", f"={REF_PRIX}", "prix"),
        ("marge_securite", "Marge de sécurité", f"=D{r['prix_cible']}/D{r['prix_marche']}-1", "pourcentage"),
    ]  # fmt: skip
    for cle, libelle, formule, fmt in resultats:
        ligne = r[cle]
        ws[f"C{ligne}"] = libelle
        ws[f"D{ligne}"] = formule
        ws[f"C{ligne}"].font = ws[f"D{ligne}"].font = Font(bold=True)
        ws[f"D{ligne}"].number_format = format_nombre(fmt)

    for colonne, largeur in zip("ABCDEFG", (10, 20, 32, 22, 3, 34, 18), strict=True):
        ws.column_dimensions[colonne].width = largeur
    ws.freeze_panes = "A2"
    return r


def ecrire_onglet_synthese_dcf(ws: Worksheet, lignes_detail: dict[str, int]) -> None:
    """Synthèse DCF : renvois vers l'onglet « DCF Détaillé »."""
    ws.append(["Élément", "Valeur", "Format"])
    styler_entete(ws)

    lignes = [
        ("FCF actuel", _ref(ONGLET_DETAIL, REF_FCF), "montant"),
        ("Somme des FCF actualisés", "somme_flux", "montant"),
        ("Valeur terminale", "valeur_terminale", "montant"),
        ("Valeur terminale actualisée", "valeur_terminale_actualisee", "montant"),
        ("Valeur d'entreprise", "valeur_entreprise", "montant"),
        ("Dette nette", "dette_nette", "montant"),
        ("Valeur des capitaux propres", "valeur_fonds_propres", "montant"),
        ("Nombre d'actions", "nb_actions", "nombre"),
        ("Prix cible", "prix_cible", "prix"),
        ("Prix du marché", "prix_marche", "prix"),
        ("Marge de sécurité", "marge_securite", "pourcentage"),
    ]
    for ligne, (libelle, source, fmt) in enumerate(lignes, start=2):
        cible = source if "!" in source else _ref(ONGLET_DETAIL, f"$D${lignes_detail[source]}")
        ws[f"A{ligne}"] = libelle
        ws[f"B{ligne}"] = f"={cible}"
        ws[f"C{ligne}"] = fmt
        ws[f"B{ligne}"].number_format = format_nombre(fmt)
        ws[f"C{ligne}"].font = Font(color="808080", italic=True)

    for colonne, largeur in zip("ABC", (35, 22, 14), strict=True):
        ws.column_dimensions[colonne].width = largeur
    ws.freeze_panes = "A2"


def ecrire_onglet_sensibilite(ws: Worksheet, p: ParametresDCF) -> None:
    """Tables de sensibilité WACC × croissance perpétuelle (prix cible et marge)."""
    waccs = taux_actualisation_sensibilite(p.wacc)
    croissances = croissances_sensibilite(p.g_perp)
    horizon = p.horizon
    fcf, g = _ref(ONGLET_DETAIL, REF_FCF), _ref(ONGLET_DETAIL, REF_G)
    dette, actions = _ref(ONGLET_DETAIL, REF_DETTE_NETTE), _ref(ONGLET_DETAIL, REF_ACTIONS)
    prix, change = _ref(ONGLET_DETAIL, REF_PRIX), _ref(ONGLET_DETAIL, REF_CHANGE)
    nb = len(croissances)

    def entete(ligne: int, titre: str) -> None:
        ws.cell(row=ligne - 1, column=1, value=titre).font = Font(bold=True, size=13)
        ws.cell(row=ligne, column=1, value="WACC \\ Croissance perpétuelle")
        for j, valeur in enumerate(croissances, start=2):
            ws.cell(row=ligne, column=j, value=valeur).number_format = "0.00%"
        styler_entete(ws, ligne, nb_colonnes=nb + 1)

    def ligne_wacc(ligne: int, valeur: float) -> None:
        cellule = ws.cell(row=ligne, column=1, value=valeur)
        cellule.number_format = "0.00%"
        cellule.font = Font(bold=True)
        cellule.fill = PatternFill("solid", fgColor=BLEU_CLAIR)

    entete(2, "Sensibilité DCF - Prix cible par action")
    for i, wacc in enumerate(waccs, start=3):
        ligne_wacc(i, wacc)
        for j in range(2, nb + 2):
            col = get_column_letter(j)
            flux = "+".join(f"{fcf}*(1+{g})^{a}/(1+$A{i})^{a}" for a in range(1, horizon + 1))
            terminale = f"{fcf}*(1+{g})^{horizon}*(1+{col}$2)/($A{i}-{col}$2)/(1+$A{i})^{horizon}"
            cellule = ws.cell(row=i, column=j)
            cellule.value = f"=IF($A{i}>{col}$2,(({flux})+{terminale}-{dette})/{actions}*{change},NA())"
            cellule.number_format = "#,##0.00"

    debut_marge = 3 + len(waccs) + 3
    entete(debut_marge, "Sensibilité DCF - Marge de sécurité vs prix de marché")
    for k, wacc in enumerate(waccs):
        i = debut_marge + 1 + k
        ligne_wacc(i, wacc)
        for j in range(2, nb + 2):
            col = get_column_letter(j)
            cellule = ws.cell(row=i, column=j, value=f"=IFERROR({col}{3 + k}/{prix}-1,NA())")
            cellule.number_format = "0.00%"

    centre = 3 + len(waccs) // 2
    ws.cell(row=centre, column=2 + nb // 2).fill = PatternFill("solid", fgColor=JAUNE)
    ws.cell(row=debut_marge + 1 + len(waccs) // 2, column=2 + nb // 2).fill = PatternFill("solid", fgColor=JAUNE)

    ws.column_dimensions["A"].width = 32
    for j in range(2, nb + 2):
        ws.column_dimensions[get_column_letter(j)].width = 16
    ws.freeze_panes = "B3"


def ecrire_onglet_hypotheses(ws: Worksheet, hypotheses: Hypotheses) -> None:
    """Onglet « Hypothèses » : modifiable puis réimportable dans l'application."""
    ws.append(["Paramètre", "Valeur", "Description", "Clé Python"])
    styler_entete(ws)

    saisie = PatternFill("solid", fgColor="FFF2CC")
    for ligne, meta in enumerate(HYPOTHESES_DCF_META, start=2):
        valeur = hypotheses.get(meta.cle, meta.defaut)
        ws[f"A{ligne}"] = meta.libelle
        ws[f"C{ligne}"] = meta.description
        ws[f"D{ligne}"] = meta.cle
        ws[f"D{ligne}"].font = Font(color="808080")
        cellule = ws[f"B{ligne}"]
        cellule.fill = saisie
        if meta.type == "booleen":
            cellule.value = "Oui" if valeur else "Non"
        elif meta.type == "entier":
            cellule.value, cellule.number_format = int(valeur), "0"
        elif meta.type == "decimal":
            cellule.value, cellule.number_format = float(valeur), "0.00"
        else:
            cellule.value, cellule.number_format = float(valeur), "0.00%"

    note = len(HYPOTHESES_DCF_META) + 3
    ws[f"A{note}"] = (
        "Modifiez la colonne Valeur puis réimportez ce fichier dans l'application "
        "(« Importer les hypothèses d'un rapport ») pour relancer la valorisation."
    )
    ws[f"A{note}"].font = Font(italic=True, color="595959")
    ws.merge_cells(start_row=note, start_column=1, end_row=note, end_column=4)

    for colonne, largeur in zip("ABCD", (35, 16, 80, 26), strict=True):
        ws.column_dimensions[colonne].width = largeur
    ws.freeze_panes = "A2"


KPIS_DASHBOARD = [
    ("Marge nette (%)", "Analyse Ratios", 2, "Rentabilité nette"),
    ("ROE moyen (%)", "Analyse Ratios", 3, "Rentabilité des fonds propres moyens"),
    ("ROA moyen (%)", "Analyse Ratios", 4, "Rentabilité de l'actif moyen"),
    ("Conversion cash (%)", "Analyse Ratios", 5, "FCF / Résultat net"),
    ("Rotation stocks (x)", "Ratios de Rotation", 2, "Nombre de rotations annuelles"),
    ("Délai stocks (jours)", "Ratios de Rotation", 4, "Durée moyenne en jours"),
    ("Délai recouvrement clients (jours)", "Ratios de Rotation", 6, "Durée moyenne en jours"),
    ("Liquidité générale (%)", "Ratios Equilibre", 4, "Actif circulant / passif circulant"),
    ("Dette LT / CAF (années)", "Structure Financière", 10, "Années de CAF nécessaires"),
    ("Couverture intérêts (x)", "Structure Financière", 13, "EBIT / frais financiers"),
]


def ecrire_onglet_dashboard(
    ws: Worksheet,
    p: ParametresDCF,
    lignes_detail: dict[str, int],
    titre: str,
    devise: str | None,
) -> None:
    """Dashboard de synthèse en première position du classeur."""
    section = PatternFill("solid", fgColor=BLEU_CLAIR)

    ws["A1"] = f"Dashboard - {titre}"
    ws["A1"].fill = PatternFill("solid", fgColor=BLEU_FONCE)
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("A1:D1")
    ws.row_dimensions[1].height = 26

    ws["A2"] = "Synthèse automatisée du rapport financier" + (f" — montants de prix en {devise}" if devise else "")
    ws["A2"].font = Font(italic=True, color="595959")
    ws.merge_cells("A2:D2")

    def titre_section(ligne: int, texte: str) -> None:
        ws[f"A{ligne}"] = texte
        ws[f"A{ligne}"].fill = section
        ws[f"A{ligne}"].font = Font(bold=True)
        ws.merge_cells(start_row=ligne, start_column=1, end_row=ligne, end_column=4)

    def detail(cle: str) -> str:
        return "=" + _ref(ONGLET_DETAIL, f"$D${lignes_detail[cle]}")

    titre_section(4, "Valorisation DCF")
    for colonne, texte in zip("ABCD", ("Indicateur", "Valeur", "Lecture", "Source"), strict=True):
        ws[f"{colonne}5"] = texte
    styler_entete(ws, 5, fonce=False, nb_colonnes=4)

    valorisation = [
        ("Prix de marché", detail("prix_marche"), "prix", "Prix observé sur le marché"),
        ("Prix cible DCF", detail("prix_cible"), "prix", "Valeur intrinsèque estimée"),
        ("Marge de sécurité", detail("marge_securite"), "pourcentage", "Écart entre valeur DCF et prix de marché"),
        ("Valeur d'entreprise", detail("valeur_entreprise"), "montant", "En devise des états financiers"),
        ("Valeur des capitaux propres", detail("valeur_fonds_propres"), "montant", ""),
        ("FCFF retenu", "=" + _ref(ONGLET_DETAIL, REF_FCF), "montant", "Flux de référence projeté"),
        ("Méthode FCF", p.methode_fcf, "texte", ""),
        ("WACC", "=" + _ref(ONGLET_DETAIL, REF_WACC), "pourcentage", "Taux d'actualisation"),
        ("Croissance explicite", "=" + _ref(ONGLET_DETAIL, REF_G), "pourcentage", ""),
        ("Croissance perpétuelle", "=" + _ref(ONGLET_DETAIL, REF_G_PERP), "pourcentage", ""),
        ("Bêta utilisé", p.beta, "multiple", ""),
        ("Méthode bêta", p.methode_beta, "texte", ""),
        ("Score fiabilité DCF", p.score_fiabilite, "nombre", "Score interne de robustesse (sur 100)"),
        ("Niveau fiabilité DCF", p.niveau_fiabilite, "texte", ""),
    ]
    for ligne, (libelle, valeur, fmt, lecture) in enumerate(valorisation, start=6):
        ws[f"A{ligne}"] = libelle
        ws[f"B{ligne}"] = valeur_excel(valeur)
        ws[f"B{ligne}"].number_format = format_nombre(fmt)
        ws[f"C{ligne}"] = lecture
        ws[f"D{ligne}"] = "DCF"
    ws["B8"].fill = PatternFill("solid", fgColor=JAUNE)
    ws["B8"].font = Font(bold=True)

    conclusion = 6 + len(valorisation) + 1
    titre_section(conclusion, "Conclusion automatique")
    ws[f"A{conclusion + 1}"] = "Lecture"
    ws[f"B{conclusion + 1}"] = (
        '=IF(ISERROR(B8),"Non calculable",'
        'IF(B8>0.2,"Sous-valorisation significative selon le DCF",'
        'IF(B8>0,"Sous-valorisation modérée selon le DCF",'
        'IF(B8>-0.1,"Valorisation proche du marché","Survalorisation selon le DCF"))))'
    )
    ws[f"B{conclusion + 1}"].font = Font(bold=True)
    ws[f"B{conclusion + 1}"].fill = PatternFill("solid", fgColor=VERT)
    ws.merge_cells(start_row=conclusion + 1, start_column=2, end_row=conclusion + 1, end_column=4)
    ws[f"A{conclusion + 2}"] = "Réserve"
    ws[f"B{conclusion + 2}"] = (
        "Conclusion conditionnelle aux hypothèses de FCFF, WACC, croissance explicite "
        "et croissance perpétuelle. Ne constitue pas une recommandation d'investissement."
    )
    ws.merge_cells(start_row=conclusion + 2, start_column=2, end_row=conclusion + 2, end_column=4)

    kpi = conclusion + 4
    titre_section(kpi, "Principaux ratios financiers (dernier exercice)")
    for colonne, texte in zip("ABCD", ("Ratio", "Dernière période", "Commentaire", "Source"), strict=True):
        ws[f"{colonne}{kpi + 1}"] = texte
    styler_entete(ws, kpi + 1, fonce=False, nb_colonnes=4)
    for ligne, (libelle, onglet, ligne_source, commentaire) in enumerate(KPIS_DASHBOARD, start=kpi + 2):
        ws[f"A{ligne}"] = libelle
        ws[f"B{ligne}"] = "=" + _ref(onglet, f"$B${ligne_source}")
        ws[f"B{ligne}"].number_format = "0.00"
        ws[f"C{ligne}"] = commentaire
        ws[f"D{ligne}"] = onglet

    for colonne, largeur in zip("ABCD", (34, 22, 48, 24), strict=True):
        ws.column_dimensions[colonne].width = largeur
    for cellules in ws.iter_rows(min_row=3):
        for cellule in cellules:
            cellule.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = "A4"
    ws.sheet_view.showGridLines = False


def forcer_recalcul(wb: Workbook) -> None:
    """Demande à Excel de recalculer toutes les formules à l'ouverture."""
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
