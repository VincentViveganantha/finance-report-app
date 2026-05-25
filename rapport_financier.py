import yfinance as yf
import pandas as pd
import numpy as np
import os
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from pathlib import Path
from zipfile import BadZipFile
from datetime import datetime
from uuid import uuid4
from pathlib import Path

def ecrire_ou_mettre_a_jour_excel(nom_fichier, dataframes, onglets_ratios):
    """
    Écrit les DataFrames dans un fichier Excel.

    Si le fichier n'existe pas :
        -> création du fichier.

    Si le fichier existe déjà :
        -> mise à jour uniquement des onglets concernés.
        -> les autres onglets du classeur sont conservés.
    """
    fichier_existe = Path(nom_fichier).exists()

    if fichier_existe:
        mode = "a"
        if_sheet_exists = "replace"
        print(f"Le fichier existe déjà : mise à jour de '{nom_fichier}'")
    else:
        mode = "w"
        if_sheet_exists = None
        print(f"Le fichier n'existe pas encore : création de '{nom_fichier}'")

    writer_kwargs = {
        "engine": "openpyxl",
        "mode": mode
    }

    if fichier_existe:
        writer_kwargs["if_sheet_exists"] = if_sheet_exists

    with pd.ExcelWriter(nom_fichier, **writer_kwargs) as writer:
        for nom_onglet, config in dataframes.items():
            df = config["df"]
            index = config.get("index", True)

            df.to_excel(
                writer,
                sheet_name=nom_onglet,
                index=index
            )

        for sheet in writer.sheets.values():
            # 1. Ajustement automatique des largeurs de colonnes
            for col in sheet.columns:
                max_length = 0
                column = col[0].column_letter

                for cell in col:
                    try:
                        if cell.value is not None:
                            max_length = max(max_length, len(str(cell.value)))
                    except Exception:
                        pass

                adjusted_width = max_length + 2
                sheet.column_dimensions[column].width = min(adjusted_width, 50)

            if sheet.title == "Valorisation DCF":
                formater_feuille_dcf(sheet)

            elif sheet.title == "DCF Détaillé":
                formater_feuille_dcf_detail(sheet)

            elif sheet.title == "Synthèse DCF":
                formater_feuille_synthese_dcf(sheet)

            elif sheet.title == "Contrôle Données":
                formater_feuille_controle_donnees(sheet)
            
            elif sheet.title == "FCFF Historique":
                formater_feuille_fcff_historique(sheet)

            elif sheet.title in onglets_ratios:
                for row in sheet.iter_rows(min_row=2, min_col=2):
                    for cell in row:
                        cell.number_format = "0.00"

            else:
                for row in sheet.iter_rows(min_row=2, min_col=2):
                    for cell in row:
                        cell.number_format = '#,##0 _$;-#,##0 _$;"-"_$;@'

def formater_feuille_dcf(sheet):
    """
    Applique un format spécifique à l'onglet Valorisation DCF.
    La colonne B contient les valeurs numériques.
    La colonne C contient le type de format utilisé.
    """

    if sheet.max_row < 2:
        return

    # Mise en forme des en-têtes
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # Largeurs de colonnes
    sheet.column_dimensions["A"].width = 35
    sheet.column_dimensions["B"].width = 20
    sheet.column_dimensions["C"].width = 16

    for row in range(2, sheet.max_row + 1):
        parametre = sheet[f"A{row}"].value
        cellule_valeur = sheet[f"B{row}"]
        type_format = sheet[f"C{row}"].value

        if type_format == "pourcentage":
            cellule_valeur.number_format = "0.00%"
        elif type_format == "montant":
            cellule_valeur.number_format = '#,##0'
        elif type_format == "prix":
            cellule_valeur.number_format = '#,##0.00'
        elif type_format == "texte":
            cellule_valeur.number_format = "@"
        elif type_format == "multiple":
            cellule_valeur.number_format = "0.00x"
        else:
            cellule_valeur.number_format = "0.00"
        

        if parametre in [
            "VALEUR INTRINSÈQUE / ACTION",
            "PRIX DU MARCHÉ",
            "MARGE DE SÉCURITÉ"
        ]:
            sheet[f"A{row}"].font = Font(bold=True)
            sheet[f"B{row}"].font = Font(bold=True)

def formater_feuille_dcf_detail(sheet):
    """
    Formate l'onglet DCF Détaillé.
    """

    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    sheet.column_dimensions["A"].width = 12
    sheet.column_dimensions["B"].width = 20
    sheet.column_dimensions["C"].width = 22
    sheet.column_dimensions["D"].width = 20

    for row in range(2, sheet.max_row + 1):
        sheet[f"A{row}"].number_format = "0"
        sheet[f"B{row}"].number_format = '#,##0'
        sheet[f"C{row}"].number_format = "0.00%"
        sheet[f"D{row}"].number_format = '#,##0'

    sheet.freeze_panes = "A2"


def formater_feuille_synthese_dcf(sheet):
    """
    Formate l'onglet Synthèse DCF.
    """

    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    sheet.column_dimensions["A"].width = 35
    sheet.column_dimensions["B"].width = 22
    sheet.column_dimensions["C"].width = 16

    for row in range(2, sheet.max_row + 1):
        type_format = sheet[f"C{row}"].value

        if type_format == "pourcentage":
            sheet[f"B{row}"].number_format = "0.00%"
        elif type_format == "montant":
            sheet[f"B{row}"].number_format = '#,##0'
        elif type_format == "prix":
            sheet[f"B{row}"].number_format = '#,##0.00'
        elif type_format == "nombre":
            sheet[f"B{row}"].number_format = '#,##0'
        else:
            sheet[f"B{row}"].number_format = "0.00"

    sheet.freeze_panes = "A2"

def formater_feuille_controle_donnees(sheet):
    """
    Formate l'onglet Contrôle Données.
    """

    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    sheet.column_dimensions["A"].width = 25
    sheet.column_dimensions["B"].width = 35
    sheet.column_dimensions["C"].width = 16
    sheet.column_dimensions["D"].width = 70
    sheet.column_dimensions["E"].width = 70

    for row in range(2, sheet.max_row + 1):
        statut = sheet[f"C{row}"].value

        if statut == "OK":
            sheet[f"C{row}"].fill = PatternFill("solid", fgColor="C6EFCE")
        elif statut == "Attention":
            sheet[f"C{row}"].fill = PatternFill("solid", fgColor="FFEB9C")
        elif statut in ["Erreur", "Manquant"]:
            sheet[f"C{row}"].fill = PatternFill("solid", fgColor="FFC7CE")

    sheet.freeze_panes = "A2"

def formater_feuille_fcff_historique(sheet):
    """
    Formate l'onglet FCFF Historique.
    """

    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    sheet.column_dimensions["A"].width = 32

    for col in sheet.iter_cols(min_col=2):
        col_letter = col[0].column_letter
        sheet.column_dimensions[col_letter].width = 18

    for row in range(2, sheet.max_row + 1):
        libelle = sheet[f"A{row}"].value

        for col in range(2, sheet.max_column + 1):
            cell = sheet.cell(row=row, column=col)

            if libelle == "Taux d'impôt retenu":
                cell.number_format = "0.00%"
            else:
                cell.number_format = '#,##0'

    sheet.freeze_panes = "B2"

def recuperer_donnees_financieres(ticker_symbol):
    """
    Récupère les états financiers nécessaires depuis yfinance.
    Retourne :
        - stock : objet yfinance.Ticker
        - is_stmt : compte de résultat
        - bs_stmt : bilan
        - cf_stmt : tableau de flux de trésorerie
    """
    stock = yf.Ticker(ticker_symbol)

    is_stmt = stock.financials
    bs_stmt = stock.balance_sheet
    cf_stmt = stock.cashflow

    if is_stmt.empty or bs_stmt.empty or cf_stmt.empty:
        raise ValueError(f"Données financières incomplètes pour {ticker_symbol}")

    return stock, is_stmt, bs_stmt, cf_stmt

def initialiser_journal_controles():
    """
    Crée un journal de contrôle qualité des données.
    Chaque anomalie ou approximation utilisée sera ajoutée à ce journal.
    """
    return []


def ajouter_controle(journal, categorie, element, statut, message, impact=""):
    """
    Ajoute une ligne au journal de contrôle.
    """
    journal.append({
        "Catégorie": categorie,
        "Élément": element,
        "Statut": statut,
        "Message": message,
        "Impact potentiel": impact
    })


def obtenir_ligne_controlee(df, nom_ligne, journal=None, categorie="Donnée financière", valeur_defaut=np.nan):
    """
    Récupère une ligne dans un DataFrame yfinance.

    Contrairement à obtenir_ligne(), cette fonction ne masque pas
    silencieusement les données manquantes par 0. Elle signale l'anomalie
    dans le journal de contrôle.
    """
    if nom_ligne in df.index:
        return df.loc[nom_ligne]

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie=categorie,
            element=nom_ligne,
            statut="Manquant",
            message=f"La ligne '{nom_ligne}' est absente des données yfinance.",
            impact="Le calcul associé peut être incomplet ou approximatif."
        )

    return pd.Series(valeur_defaut, index=df.columns)

def obtenir_premiere_ligne_disponible(
    df,
    noms_lignes,
    journal=None,
    categorie="Donnée financière",
    element="",
    valeur_defaut=np.nan
):
    """
    Récupère la première ligne disponible parmi plusieurs noms possibles.

    Utile pour les postes dont le libellé varie selon yfinance.
    Retourne :
        - la série trouvée ;
        - le nom de la ligne utilisée.
    """
    for nom_ligne in noms_lignes:
        if nom_ligne in df.index:
            if journal is not None and nom_ligne != noms_lignes[0]:
                ajouter_controle(
                    journal=journal,
                    categorie=categorie,
                    element=element or nom_ligne,
                    statut="Attention",
                    message=f"La ligne principale '{noms_lignes[0]}' est absente ; utilisation de '{nom_ligne}'.",
                    impact="Le calcul reste possible mais repose sur un libellé alternatif."
                )

            return df.loc[nom_ligne], nom_ligne

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie=categorie,
            element=element or " / ".join(noms_lignes),
            statut="Manquant",
            message=f"Aucune des lignes suivantes n'est disponible : {', '.join(noms_lignes)}.",
            impact="Le calcul associé peut être incomplet ou non calculable."
        )

    return pd.Series(valeur_defaut, index=df.columns), None


def division_controlee(numerateur, denominateur, journal=None, categorie="Ratio", element="", multiplicateur=1):
    """
    Effectue une division robuste :
    - évite les divisions par zéro ;
    - conserve NaN si le calcul est impossible ;
    - signale les problèmes dans le journal.
    """
    resultat = (numerateur / denominateur) * multiplicateur

    probleme = resultat.replace([np.inf, -np.inf], np.nan)

    if journal is not None:
        if probleme.isna().any():
            ajouter_controle(
                journal=journal,
                categorie=categorie,
                element=element,
                statut="Attention",
                message="Le ratio contient au moins une valeur non calculable.",
                impact="Présence possible de données manquantes, nulles ou incohérentes."
            )

    return probleme

def calculer_moyenne_bilancielle(serie, journal=None, element=""):
    """
    Calcule une moyenne bilancielle entre la valeur de clôture
    et la valeur de la période précédente.

    yfinance présente généralement les colonnes de la plus récente
    à la plus ancienne. On utilise donc shift(-1).
    """
    serie = serie.astype(float)

    if len(serie.dropna()) < 2:
        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="Méthodologie",
                element=element,
                statut="Attention",
                message="Une seule période bilancielle disponible : moyenne impossible.",
                impact="Le ratio utilise la valeur de clôture au lieu d'une moyenne."
            )

        return serie

    moyenne = (serie + serie.shift(-1)) / 2

    return moyenne

def convertir_journal_en_dataframe(journal):
    """
    Convertit le journal de contrôle en DataFrame pour export Excel.
    """
    if not journal:
        return pd.DataFrame([{
            "Catégorie": "Contrôle général",
            "Élément": "Données",
            "Statut": "OK",
            "Message": "Aucune anomalie détectée lors des contrôles de base.",
            "Impact potentiel": ""
        }])

    return pd.DataFrame(journal)

def verifier_qualite_donnees(is_stmt, bs_stmt, cf_stmt, journal):
    """
    Vérifie la présence des lignes essentielles dans les états financiers.
    """

    lignes_requises = {
        "Compte de Résultat": {
            "df": is_stmt,
            "lignes": [
                "Total Revenue",
                "Net Income",
                "Pretax Income"
            ]
        },
        "Bilan": {
            "df": bs_stmt,
            "lignes": [
                "Total Assets",
                "Stockholders Equity",
                "Total Debt",
                "Cash And Cash Equivalents"
            ]
        },
        "Cash Flow": {
            "df": cf_stmt,
            "lignes": [
                "Operating Cash Flow",
                "Free Cash Flow"
            ]
        }
    }

    for categorie, config in lignes_requises.items():
        df = config["df"]

        if df.empty:
            ajouter_controle(
                journal,
                categorie,
                "État financier",
                "Erreur",
                f"L'état financier '{categorie}' est vide.",
                "Le rapport ne devrait pas être considéré comme exploitable."
            )
            continue

        if len(df.columns) < 2:
            ajouter_controle(
                journal,
                categorie,
                "Historique disponible",
                "Attention",
                f"L'état financier '{categorie}' contient moins de deux périodes.",
                "Les moyennes bilancielles, CAGR et tendances seront peu fiables."
            )

        for ligne in config["lignes"]:
            if ligne not in df.index:
                ajouter_controle(
                    journal,
                    categorie,
                    ligne,
                    "Manquant",
                    f"La ligne essentielle '{ligne}' est absente.",
                    "Certains ratios ou calculs DCF peuvent être incomplets."
                )
            else:
                ajouter_controle(
                    journal,
                    categorie,
                    ligne,
                    "OK",
                    f"La ligne '{ligne}' est disponible.",
                    ""
                )

def calculer_ratios_rentabilite(is_stmt, bs_stmt, cf_stmt, journal=None):
    """
    Calcule les ratios de rentabilité principaux avec une méthodologie
    plus robuste.

    Améliorations :
    - ROE calculé sur capitaux propres moyens ;
    - ROA calculé sur actif total moyen ;
    - divisions contrôlées ;
    - anomalies remontées dans l'onglet Contrôle Données.
    """

    resultat_net = obtenir_ligne_controlee(
        is_stmt,
        "Net Income",
        journal=journal,
        categorie="Compte de Résultat"
    )

    chiffre_affaires = obtenir_ligne_controlee(
        is_stmt,
        "Total Revenue",
        journal=journal,
        categorie="Compte de Résultat"
    )

    capitaux_propres = obtenir_ligne_controlee(
        bs_stmt,
        "Stockholders Equity",
        journal=journal,
        categorie="Bilan"
    )

    actif_total = obtenir_ligne_controlee(
        bs_stmt,
        "Total Assets",
        journal=journal,
        categorie="Bilan"
    )

    free_cash_flow = obtenir_ligne_controlee(
        cf_stmt,
        "Free Cash Flow",
        journal=journal,
        categorie="Cash Flow"
    )

    capitaux_propres_moyens = calculer_moyenne_bilancielle(
        capitaux_propres,
        journal=journal,
        element="ROE - Capitaux propres moyens"
    )

    actif_total_moyen = calculer_moyenne_bilancielle(
        actif_total,
        journal=journal,
        element="ROA - Actif total moyen"
    )

    marge_nette = division_controlee(
        numerateur=resultat_net,
        denominateur=chiffre_affaires,
        journal=journal,
        categorie="Ratio de rentabilité",
        element="Marge nette",
        multiplicateur=100
    )

    roe = division_controlee(
        numerateur=resultat_net,
        denominateur=capitaux_propres_moyens,
        journal=journal,
        categorie="Ratio de rentabilité",
        element="ROE",
        multiplicateur=100
    )

    roa = division_controlee(
        numerateur=resultat_net,
        denominateur=actif_total_moyen,
        journal=journal,
        categorie="Ratio de rentabilité",
        element="ROA",
        multiplicateur=100
    )

    conversion_cash = division_controlee(
        numerateur=free_cash_flow,
        denominateur=resultat_net,
        journal=journal,
        categorie="Ratio de rentabilité",
        element="Conversion cash",
        multiplicateur=100
    )

    if (capitaux_propres_moyens <= 0).any() and journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Ratio de rentabilité",
            element="ROE",
            statut="Attention",
            message="Capitaux propres moyens négatifs ou nuls sur au moins une période.",
            impact="Le ROE peut devenir difficile à interpréter."
        )

    if (resultat_net <= 0).any() and journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Ratio de rentabilité",
            element="Conversion cash",
            statut="Attention",
            message="Résultat net négatif ou nul sur au moins une période.",
            impact="Le ratio FCF / résultat net peut être peu interprétable."
        )

    df_ratios = pd.DataFrame({
        "Marge Nette (%)": marge_nette,
        "ROE moyen (%)": roe,
        "ROA moyen (%)": roa,
        "Conversion Cash (%)": conversion_cash
    }).T

    return df_ratios

def obtenir_ligne(df, nom_ligne, valeur_defaut=0):
    """
    Récupère une ligne dans un DataFrame yfinance.
    Si la ligne n'existe pas, retourne une série remplie avec valeur_defaut.

    Cela évite de répéter :
        df.loc["Nom Ligne"] if "Nom Ligne" in df.index else 0
    """
    if nom_ligne in df.index:
        return df.loc[nom_ligne]

    return pd.Series(valeur_defaut, index=df.columns)

def nettoyer_series(series):
    """
    Nettoie une série pandas :
    - remplace les infinis par 0
    - remplace les NaN par 0
    """
    return series.replace([np.inf, -np.inf], 0).fillna(0)

def calculer_ratios_patrimoine(bs_stmt, journal=None):
    """
    Calcule les ratios de patrimoine RS1 à RS7 avec une logique robuste.

    Améliorations :
    - lignes financières récupérées avec contrôle ;
    - prise en charge de plusieurs libellés yfinance ;
    - conservation des NaN lorsque la donnée n'est pas fiable ;
    - documentation des approximations dans Contrôle Données.
    """

    actif_total = obtenir_ligne_controlee(
        bs_stmt,
        "Total Assets",
        journal=journal,
        categorie="Bilan"
    )

    # RS1 : Immobilisations corporelles nettes / Actif total
    net_ppe = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Net PPE",
            "Property Plant Equipment",
            "Gross PPE"
        ],
        journal=journal,
        categorie="Bilan",
        element="Immobilisations corporelles"
    )[0]

    rs1 = division_controlee(
        numerateur=net_ppe,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS1 - Immobilisations corporelles / actif total",
        multiplicateur=100
    )

    # RS2 : Immobilisations financières / Actif total
    immo_fi = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Long Term Investments",
            "Investments And Advances",
            "Investmentin Financial Assets",
            "Other Investments"
        ],
        journal=journal,
        categorie="Bilan",
        element="Immobilisations financières"
    )[0]

    rs2 = division_controlee(
        numerateur=immo_fi,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS2 - Immobilisations financières / actif total",
        multiplicateur=100
    )

    # RS3 : Stocks / Actif total
    stocks = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Inventory",
            "Inventories"
        ],
        journal=journal,
        categorie="Bilan",
        element="Stocks"
    )[0]

    rs3 = division_controlee(
        numerateur=stocks,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS3 - Stocks / actif total",
        multiplicateur=100
    )

    # RS4 : Créances clients / Actif total
    creances = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Accounts Receivable",
            "Receivables",
            "Accounts Receivable Net",
            "Net Receivables"
        ],
        journal=journal,
        categorie="Bilan",
        element="Créances clients"
    )[0]

    rs4 = division_controlee(
        numerateur=creances,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS4 - Créances clients / actif total",
        multiplicateur=100
    )

    # RS5 : Disponibilités / Actif total
    disponibilites = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Cash And Cash Equivalents",
            "Cash Cash Equivalents And Short Term Investments",
            "Cash And Short Term Investments"
        ],
        journal=journal,
        categorie="Bilan",
        element="Disponibilités"
    )[0]

    rs5 = division_controlee(
        numerateur=disponibilites,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS5 - Disponibilités / actif total",
        multiplicateur=100
    )

    # RS6 : Capitaux permanents / Actif total
    capitaux_propres = obtenir_ligne_controlee(
        bs_stmt,
        "Stockholders Equity",
        journal=journal,
        categorie="Bilan"
    )

    dette_lt = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Long Term Debt",
            "Long Term Debt And Capital Lease Obligation",
            "Long Term Debt And Finance Lease Obligation",
            "Long Term Debt Non Current"
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette long terme"
    )[0]

    capitaux_permanents = capitaux_propres + dette_lt

    rs6 = division_controlee(
        numerateur=capitaux_permanents,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS6 - Capitaux permanents / actif total",
        multiplicateur=100
    )

    # RS7 : Dette court terme / Actif total
    dette_ct = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Current Debt",
            "Current Debt And Capital Lease Obligation",
            "Current Debt And Finance Lease Obligation",
            "Short Term Debt"
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette court terme"
    )[0]

    rs7 = division_controlee(
        numerateur=dette_ct,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS7 - Dette court terme / actif total",
        multiplicateur=100
    )

    df_patrimoine = pd.DataFrame({
        "RS1 - Immo Corporelles / Actif Total (%)": rs1,
        "RS2 - Immo Financières / Actif Total (%)": rs2,
        "RS3 - Stocks / Actif Total (%)": rs3,
        "RS4 - Créances Clients / Actif Total (%)": rs4,
        "RS5 - Disponibilités / Actif Total (%)": rs5,
        "RS6 - Capitaux Permanents / Actif Total (%)": rs6,
        "RS7 - Dette CT / Actif Total (%)": rs7
    }).T

    return df_patrimoine

def calculer_ratios_structure(is_stmt, bs_stmt, cf_stmt, journal=None):
    """
    Calcule les ratios de structure financière RS8 à RS20
    avec une logique plus robuste.

    Améliorations :
    - données récupérées avec contrôle ;
    - prise en charge de plusieurs libellés yfinance ;
    - conservation des NaN lorsque le calcul n'est pas fiable ;
    - meilleure distinction entre ratios en %, ratios en années et ratios en x ;
    - couverture des intérêts calculée à partir de l'EBIT / intérêts.
    """

    fonds_propres = obtenir_ligne_controlee(
        bs_stmt,
        "Stockholders Equity",
        journal=journal,
        categorie="Bilan"
    )

    actif_total = obtenir_ligne_controlee(
        bs_stmt,
        "Total Assets",
        journal=journal,
        categorie="Bilan"
    )

    dette_lt = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Long Term Debt",
            "Long Term Debt And Capital Lease Obligation",
            "Long Term Debt And Finance Lease Obligation",
            "Long Term Debt Non Current"
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette long terme"
    )[0]

    dette_totale = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Total Debt",
            "Total Debt And Capital Lease Obligation",
            "Total Debt And Finance Lease Obligation"
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette totale"
    )[0]

    dette_ct = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Current Debt",
            "Current Debt And Capital Lease Obligation",
            "Current Debt And Finance Lease Obligation"
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette court terme"
    )[0]

    # Incorporels / goodwill pour calculer les actifs tangibles
    if "Goodwill And Other Intangible Assets" in bs_stmt.index:
        intangibles = bs_stmt.loc["Goodwill And Other Intangible Assets"]

    elif "Goodwill" in bs_stmt.index and "Intangible Assets" in bs_stmt.index:
        intangibles = bs_stmt.loc["Goodwill"] + bs_stmt.loc["Intangible Assets"]

    elif "Goodwill" in bs_stmt.index:
        intangibles = bs_stmt.loc["Goodwill"]

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="Bilan",
                element="Actifs incorporels",
                statut="Attention",
                message="Seul le goodwill est disponible ; les autres incorporels peuvent manquer.",
                impact="Les ratios sur actifs tangibles peuvent être approximatifs."
            )

    else:
        intangibles = pd.Series(np.nan, index=bs_stmt.columns)

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="Bilan",
                element="Actifs incorporels",
                statut="Manquant",
                message="Goodwill et actifs incorporels absents.",
                impact="Les ratios sur actifs tangibles ne sont pas calculables de manière fiable."
            )

    actif_tangible = actif_total - intangibles
    fonds_propres_tangibles = fonds_propres - intangibles

    caf = obtenir_premiere_ligne_disponible(
        df=cf_stmt,
        noms_lignes=[
            "Operating Cash Flow",
            "Total Cash From Operating Activities"
        ],
        journal=journal,
        categorie="Cash Flow",
        element="CAF proxy - Operating Cash Flow"
    )[0]

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="CAF",
            statut="Attention",
            message="La CAF est approximée par l'Operating Cash Flow.",
            impact="RS16 est une approximation, pas une CAF comptable stricte."
        )

    ebe = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=[
            "EBITDA",
            "Normalized EBITDA"
        ],
        journal=journal,
        categorie="Compte de Résultat",
        element="EBE proxy - EBITDA"
    )[0]

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="EBE",
            statut="Attention",
            message="L'EBE est approximé par l'EBITDA disponible dans yfinance.",
            impact="RS17 et RS18 sont des approximations."
        )

    ebit = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=[
            "EBIT",
            "Operating Income",
            "Pretax Income"
        ],
        journal=journal,
        categorie="Compte de Résultat",
        element="EBIT pour couverture des intérêts"
    )[0]

    interets = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=[
            "Interest Expense",
            "Interest Expense Non Operating"
        ],
        journal=journal,
        categorie="Compte de Résultat",
        element="Frais financiers"
    )[0].abs()

    capitaux_perm = fonds_propres + dette_lt

    # RS8 : Fonds propres / Total bilan
    rs8 = division_controlee(
        numerateur=fonds_propres,
        denominateur=actif_total,
        journal=journal,
        categorie="Structure financière",
        element="RS8 - Solvabilité globale",
        multiplicateur=100
    )

    # RS9 : Fonds propres / Capitaux permanents
    rs9 = division_controlee(
        numerateur=fonds_propres,
        denominateur=capitaux_perm,
        journal=journal,
        categorie="Structure financière",
        element="RS9 - Autonomie financière",
        multiplicateur=100
    )

    # RS10 : Dette LT / Capitaux permanents
    rs10 = division_controlee(
        numerateur=dette_lt,
        denominateur=capitaux_perm,
        journal=journal,
        categorie="Structure financière",
        element="RS10 - Dépendance dette LT",
        multiplicateur=100
    )

    # RS11 : Capitaux permanents / Dette LT
    rs11 = division_controlee(
        numerateur=capitaux_perm,
        denominateur=dette_lt,
        journal=journal,
        categorie="Structure financière",
        element="RS11 - Couverture dette LT par capitaux permanents",
        multiplicateur=1
    )

    # RS12 : Dette totale / Total bilan
    rs12 = division_controlee(
        numerateur=dette_totale,
        denominateur=actif_total,
        journal=journal,
        categorie="Structure financière",
        element="RS12 - Endettement global",
        multiplicateur=100
    )

    # RS13 : Dette LT / Fonds propres
    rs13 = division_controlee(
        numerateur=dette_lt,
        denominateur=fonds_propres,
        journal=journal,
        categorie="Structure financière",
        element="RS13 - Gearing LT",
        multiplicateur=100
    )

    # RS14 : Dette totale / Fonds propres tangibles
    rs14 = division_controlee(
        numerateur=dette_totale,
        denominateur=fonds_propres_tangibles,
        journal=journal,
        categorie="Structure financière",
        element="RS14 - Dette / fonds propres tangibles",
        multiplicateur=100
    )

    # RS15 : Dette totale / Actif tangible
    rs15 = division_controlee(
        numerateur=dette_totale,
        denominateur=actif_tangible,
        journal=journal,
        categorie="Structure financière",
        element="RS15 - Dette / actif tangible",
        multiplicateur=100
    )

    # RS16 : Dette LT / CAF
    # Méthodologiquement, ce ratio s'interprète plutôt en années de remboursement.
    rs16 = division_controlee(
        numerateur=dette_lt,
        denominateur=caf,
        journal=journal,
        categorie="Structure financière",
        element="RS16 - Dette LT / CAF",
        multiplicateur=1
    )

    # RS17 : EBITDA / Dette court terme
    rs17 = division_controlee(
        numerateur=ebe,
        denominateur=dette_ct,
        journal=journal,
        categorie="Structure financière",
        element="RS17 - Couverture dette CT",
        multiplicateur=100
    )

    # RS18 : EBITDA / Dette financière court terme
    # Faute de détail plus précis, on conserve le même proxy que RS17.
    rs18 = rs17.copy()

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="RS18",
            statut="Attention",
            message="RS18 utilise le même proxy que RS17 faute de détail sur les dettes financières court terme.",
            impact="RS18 doit être interprété avec prudence."
        )

    # RS19 : EBIT / Frais financiers
    rs19 = division_controlee(
        numerateur=ebit,
        denominateur=interets,
        journal=journal,
        categorie="Structure financière",
        element="RS19 - Couverture des intérêts",
        multiplicateur=1
    )

    # RS20 : leasing / dette ou couverture leasing
    # Les données de crédit-bail ne sont pas assez fiables via yfinance.
    rs20 = pd.Series(np.nan, index=bs_stmt.columns)

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="RS20",
            statut="Attention",
            message="Les données de crédit-bail / leasing ne sont pas disponibles de manière standardisée.",
            impact="RS20 est laissé vide plutôt que calculé artificiellement."
        )

    df_structure = pd.DataFrame({
        "RS8 - Solvabilité Globale (%)": rs8,
        "RS9 - Autonomie Financière (%)": rs9,
        "RS10 - Dépendance Dette LT (%)": rs10,
        "RS11 - Couverture Dette LT (x)": rs11,
        "RS12 - Endettement Global (%)": rs12,
        "RS13 - Gearing LT (%)": rs13,
        "RS14 - Dette / FP Tangibles (%)": rs14,
        "RS15 - Dette / Actif Tangible (%)": rs15,
        "RS16 - Dette LT / CAF (années)": rs16,
        "RS17 - Couverture Dette CT (%)": rs17,
        "RS18 - Couverture DFCT Proxy (%)": rs18,
        "RS19 - Couverture Intérêts (x)": rs19,
        "RS20 - Leasing / Données indisponibles": rs20
    }).T

    return df_structure

def calculer_ratios_rotation(is_stmt, bs_stmt, journal=None):
    """
    Calcule les ratios de rotation RAA avec une méthodologie améliorée.

    Améliorations :
    - RAA1 : rotation des stocks calculée avec stock moyen ;
    - RAA2 : rotation des approvisionnements conservée comme proxy du coût des ventes ;
    - RAA3 : délai de rotation des stocks exprimé en jours ;
    - RAA4 et RAA5 : créances conservées pour l'instant dans leur logique actuelle ;
    - RAA8, RAA9, RAA10 : rotations globales conservées.
    """

    ca = obtenir_ligne_controlee(
        is_stmt,
        "Total Revenue",
        journal=journal,
        categorie="Compte de Résultat"
    )

    cmv = obtenir_ligne_controlee(
        is_stmt,
        "Cost Of Revenue",
        journal=journal,
        categorie="Compte de Résultat"
    )

    stocks = obtenir_ligne_controlee(
        bs_stmt,
        "Inventory",
        journal=journal,
        categorie="Bilan"
    )

    creances = obtenir_ligne_controlee(
        bs_stmt,
        "Accounts Receivable",
        journal=journal,
        categorie="Bilan"
    )

    actif_total = obtenir_ligne_controlee(
        bs_stmt,
        "Total Assets",
        journal=journal,
        categorie="Bilan"
    )

    fonds_propres = obtenir_ligne_controlee(
        bs_stmt,
        "Stockholders Equity",
        journal=journal,
        categorie="Bilan"
    )

    # Stock moyen
    stock_moyen = calculer_moyenne_bilancielle(
        stocks,
        journal=journal,
        element="RAA1 / RAA3 - Stock moyen"
    )

    creances_moyennes = calculer_moyenne_bilancielle(
        creances,
        journal=journal,
        element="RAA4 / RAA5 - Créances clients moyennes"
    )

    actif_total_moyen = calculer_moyenne_bilancielle(
        actif_total,
        journal=journal,
        element="RAA8 - Actif total moyen"
    )

    fonds_propres_moyens = calculer_moyenne_bilancielle(
        fonds_propres,
        journal=journal,
        element="RAA9 - Fonds propres moyens"
    )

    # Actifs incorporels / goodwill
    if "Goodwill And Other Intangible Assets" in bs_stmt.index:
        incorporels = bs_stmt.loc["Goodwill And Other Intangible Assets"]
    elif "Goodwill" in bs_stmt.index and "Intangible Assets" in bs_stmt.index:
        incorporels = bs_stmt.loc["Goodwill"] + bs_stmt.loc["Intangible Assets"]
    elif "Goodwill" in bs_stmt.index:
        incorporels = bs_stmt.loc["Goodwill"]
    else:
        incorporels = pd.Series(0, index=bs_stmt.columns)

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="Bilan",
                element="Goodwill / Intangible Assets",
                statut="Attention",
                message="Les actifs incorporels ne sont pas disponibles ou sont supposés nuls.",
                impact="Le ratio de rotation des actifs tangibles peut être approximatif."
            )

    actif_tangible = actif_total - incorporels

    actif_tangible_moyen = calculer_moyenne_bilancielle(
        actif_tangible,
        journal=journal,
        element="RAA10 - Actifs tangibles moyens"
    )

    # RAA1 : Coût des ventes / Stock moyen
    raa1 = division_controlee(
        numerateur=cmv,
        denominateur=stock_moyen,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA1 - Rotation des stocks",
        multiplicateur=1
    )

    # RAA2 : Approvisionnements / Stock moyen
    # Proxy : on conserve le coût des ventes comme approximation des approvisionnements.
    raa2 = division_controlee(
        numerateur=cmv,
        denominateur=stock_moyen,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA2 - Rotation approvisionnements proxy",
        multiplicateur=1
    )

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="RAA2",
            statut="Attention",
            message="Les approvisionnements ne sont pas disponibles dans yfinance ; le coût des ventes est utilisé comme proxy.",
            impact="Le ratio RAA2 est une approximation."
        )

    # RAA3 : Délai de rotation des stocks en jours
    raa3 = division_controlee(
        numerateur=stock_moyen,
        denominateur=cmv,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA3 - Délai de rotation des stocks",
        multiplicateur=365
    )

    # RAA4 : CA / Créances clients
    raa4 = division_controlee(
        numerateur=ca,
        denominateur=creances_moyennes,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA4 - Rotation créances",
        multiplicateur=1
    )

    # RAA5 : Délai de recouvrement simplifié
    raa5 = division_controlee(
        numerateur=creances_moyennes,
        denominateur=ca,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA5 - Délai recouvrement",
        multiplicateur=365
    )

    # RAA8 : CA / Actif total
    raa8 = division_controlee(
        numerateur=ca,
        denominateur=actif_total_moyen,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA8 - Rotation actif total moyen",
        multiplicateur=1
    )

    # RAA9 : CA / Fonds propres
    raa9 = division_controlee(
        numerateur=ca,
        denominateur=fonds_propres_moyens,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA9 - Rotation fonds propres moyens",
        multiplicateur=1
    )

    # RAA10 : CA / Actifs tangibles
    raa10 = division_controlee(
        numerateur=ca,
        denominateur=actif_tangible_moyen,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA10 - Rotation actifs tangibles moyens",
        multiplicateur=1
    )

    df_rotation = pd.DataFrame({
        "RAA1 - Rotation Stocks (x)": raa1,
        "RAA2 - Rotation Approvisionnements Proxy (x)": raa2,
        "RAA3 - Délai Stocks (jours)": raa3,
        "RAA4 - Rotation Créances (x)": raa4,
        "RAA5 - Délai Recouvrement (jours)": raa5,
        "RAA8 - Rotation Actif Total Moyen (x)": raa8,
        "RAA9 - Rotation Fonds Propres Moyens (x)": raa9,
        "RAA10 - Rotation Actifs Tangibles Moyens (x)": raa10
    }).T

    return df_rotation

def calculer_ratios_equilibre(bs_stmt, journal=None):
    """
    Calcule les ratios d'équilibre financier RE1 à RE5
    avec une logique plus robuste.

    Améliorations :
    - utilisation de lignes contrôlées ;
    - conservation des NaN si le calcul n'est pas fiable ;
    - distinction entre actifs immobilisés, actif circulant,
      passif circulant et trésorerie ;
    - quick ratio basé sur actif circulant hors stocks.
    """

    # Actifs immobilisés : priorité aux actifs non courants si disponibles.
    actifs_immobilises, ligne_actifs_immobilises = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Total Non Current Assets",
            "Net PPE"
        ],
        journal=journal,
        categorie="Bilan",
        element="Actifs immobilisés"
    )

    actif_circulant = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Total Current Assets",
            "Current Assets"
        ],
        journal=journal,
        categorie="Bilan",
        element="Actif circulant"
    )[0]

    passif_circulant = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Total Current Liabilities",
            "Current Liabilities"
        ],
        journal=journal,
        categorie="Bilan",
        element="Passif circulant"
    )[0]

    stocks = obtenir_ligne_controlee(
        bs_stmt,
        "Inventory",
        journal=journal,
        categorie="Bilan",
        valeur_defaut=np.nan
    )

    cash = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Cash And Cash Equivalents",
            "Cash Cash Equivalents And Short Term Investments"
        ],
        journal=journal,
        categorie="Bilan",
        element="Trésorerie"
    )[0]

    equity = obtenir_ligne_controlee(
        bs_stmt,
        "Stockholders Equity",
        journal=journal,
        categorie="Bilan"
    )

    dette_lt = obtenir_ligne_controlee(
        bs_stmt,
        "Long Term Debt",
        journal=journal,
        categorie="Bilan",
        valeur_defaut=np.nan
    )

    capitaux_perm = equity + dette_lt

    # Si la dette long terme est absente, les capitaux permanents sont fragiles.
    if "Long Term Debt" not in bs_stmt.index and journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="Capitaux permanents",
            statut="Attention",
            message="La dette long terme est absente ; les capitaux permanents peuvent être sous-estimés.",
            impact="RE1 peut être incomplet."
        )

    # Quick assets : actif circulant hors stocks.
    actifs_rapides = actif_circulant - stocks

    if stocks.isna().all() and journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="RE4 - Liquidité réduite",
            statut="Attention",
            message="Les stocks sont absents ; le calcul de l'actif circulant hors stocks peut être incomplet.",
            impact="RE4 peut être non calculable ou approximatif."
        )

    # RE1 : Capitaux permanents / Actifs immobilisés
    re1 = division_controlee(
        numerateur=capitaux_perm,
        denominateur=actifs_immobilises,
        journal=journal,
        categorie="Ratio d'équilibre",
        element="RE1 - Couverture des emplois stables",
        multiplicateur=100
    )

    # RE2 : Capitaux propres / Actifs immobilisés
    re2 = division_controlee(
        numerateur=equity,
        denominateur=actifs_immobilises,
        journal=journal,
        categorie="Ratio d'équilibre",
        element="RE2 - Couverture FP / immobilisations",
        multiplicateur=100
    )

    # RE3 : Actif circulant / Passif circulant
    re3 = division_controlee(
        numerateur=actif_circulant,
        denominateur=passif_circulant,
        journal=journal,
        categorie="Ratio de liquidité",
        element="RE3 - Liquidité générale",
        multiplicateur=100
    )

    # RE4 : Actif circulant hors stocks / Passif circulant
    re4 = division_controlee(
        numerateur=actifs_rapides,
        denominateur=passif_circulant,
        journal=journal,
        categorie="Ratio de liquidité",
        element="RE4 - Liquidité réduite",
        multiplicateur=100
    )

    # RE5 : Trésorerie / Passif circulant
    re5 = division_controlee(
        numerateur=cash,
        denominateur=passif_circulant,
        journal=journal,
        categorie="Ratio de liquidité",
        element="RE5 - Liquidité immédiate",
        multiplicateur=100
    )

    df_equilibre = pd.DataFrame({
        "RE1 - Couverture Emplois Stables (%)": re1,
        "RE2 - Couverture FP / Immo (%)": re2,
        "RE3 - Liquidité Générale (%)": re3,
        "RE4 - Liquidité Réduite (%)": re4,
        "RE5 - Liquidité Immédiate (%)": re5
    }).T

    return df_equilibre

def calculer_tous_les_ratios(is_stmt, bs_stmt, cf_stmt, journal=None):
    """
    Calcule l'ensemble des ratios financiers du rapport.
    Retourne un dictionnaire de DataFrames.
    """

    df_ratios = calculer_ratios_rentabilite(
        is_stmt=is_stmt,
        bs_stmt=bs_stmt,
        cf_stmt=cf_stmt,
        journal=journal
    )

    df_patrimoine = calculer_ratios_patrimoine(
        bs_stmt=bs_stmt,
        journal=journal
    )

    df_structure = calculer_ratios_structure(
        is_stmt=is_stmt,
        bs_stmt=bs_stmt,
        cf_stmt=cf_stmt,
        journal=journal
    )
    
    df_rotation = calculer_ratios_rotation(
        is_stmt=is_stmt,
        bs_stmt=bs_stmt,
        journal=journal
    )
    
    df_equilibre = calculer_ratios_equilibre(
        bs_stmt=bs_stmt,
        journal=journal
    )

    return {
        "Analyse Ratios": df_ratios,
        "Ratios de Patrimoine": df_patrimoine,
        "Structure Financière": df_structure,
        "Ratios de Rotation": df_rotation,
        "Ratios Equilibre": df_equilibre
    }

HYPOTHESES_DCF_META = [
    (
        "rf_europe",
        "Taux sans risque Europe",
        0.030,
        "Proxy du taux sans risque pour les sociétés européennes."
    ),
    (
        "rf_us_defaut",
        "Taux sans risque US par défaut",
        0.042,
        "Valeur utilisée si la récupération du taux US échoue."
    ),
    (
        "prime_risque_marche",
        "Prime de risque marché",
        0.055,
        "Prime de risque utilisée dans le CAPM."
    ),
    (
        "utiliser_beta_manuel",
        "Utiliser bêta manuel ?",
        False,
        "Si Oui, le modèle utilise le bêta manuel au lieu du bêta récupéré automatiquement."
    ),
    (
        "beta_manuel",
        "Bêta manuel",
        1.00,
        "Bêta utilisé si l'option bêta manuel est activée."
    ),
    (
        "spread_min_dette",
        "Spread minimum coût de la dette",
        0.010,
        "Spread minimum ajouté au taux sans risque pour le coût de la dette."
    ),
    (
        "spread_dette_defaut",
        "Spread dette par défaut",
        0.015,
        "Spread utilisé si le coût de la dette ne peut pas être calculé."
    ),
    (
        "taux_impot_normalise",
        "Taux d'impôt normalisé",
        0.250,
        "Taux d'impôt utilisé si le taux effectif est incohérent ou indisponible."
    ),
    (
        "croissance_perpetuelle",
        "Croissance perpétuelle",
        0.020,
        "Taux de croissance terminale utilisé dans le modèle de Gordon-Shapiro."
    ),
    (
        "plafond_croissance",
        "Plafond croissance explicite",
        0.050,
        "Plafond appliqué au taux de croissance retenu pour la projection DCF."
    ),
    (
        "horizon_dcf",
        "Horizon DCF en années",
        5,
        "Nombre d'années de projection explicite."
    ),
    (
        "poids_g_historique",
        "Poids croissance historique",
        0.100,
        "Poids du CAGR historique du Free Cash Flow dans le g pondéré."
    ),
    (
        "poids_g_consensus",
        "Poids croissance consensus",
        0.450,
        "Poids de la croissance analystes dans le g pondéré."
    ),
    (
        "poids_g_fondamental",
        "Poids croissance fondamentale",
        0.450,
        "Poids de la croissance fondamentale dans le g pondéré."
    )
]

HYPOTHESES_DCF_DEFAUT = {
    cle: valeur
    for cle, _, valeur, _ in HYPOTHESES_DCF_META
}

def convertir_hypothese(valeur, valeur_defaut):
    """
    Convertit une valeur Excel en nombre exploitable par Python.

    Accepte :
        - 0.03
        - 3%
        - "3%"
        - "0,03"
        - "3"

    Pour les taux, si l'utilisateur écrit 3 au lieu de 3%,
    la fonction interprète 3 comme 3%, donc 0.03.
    """
    if valeur is None or valeur == "":
        return valeur_defaut

    try:
        if isinstance(valeur, str):
            texte = valeur.strip().replace(",", ".")
            contient_pourcentage = "%" in texte
            texte = texte.replace("%", "")
            nombre = float(texte)

            if contient_pourcentage:
                return nombre / 100

            if valeur_defaut <= 1 and nombre > 1:
                return nombre / 100

            return nombre

        nombre = float(valeur)

        if valeur_defaut <= 1 and nombre > 1:
            return nombre / 100

        return nombre

    except Exception:
        return valeur_defaut

def convertir_booleen(valeur, valeur_defaut=False):
    """
    Convertit une valeur Excel en booléen.

    Accepte :
        - Oui / Non
        - True / False
        - 1 / 0
        - yes / no
    """
    if valeur is None or valeur == "":
        return valeur_defaut

    if isinstance(valeur, bool):
        return valeur

    if isinstance(valeur, (int, float)):
        return bool(valeur)

    if isinstance(valeur, str):
        texte = valeur.strip().lower()

        if texte in ["oui", "yes", "true", "vrai", "1", "o"]:
            return True

        if texte in ["non", "no", "false", "faux", "0", "n"]:
            return False

    return valeur_defaut

def normaliser_hypotheses(hypotheses):
    """
    Sécurise les hypothèses DCF :
    - complète les valeurs manquantes avec les valeurs par défaut ;
    - force l'horizon DCF en entier ;
    - normalise les poids de croissance si leur somme n'est pas égale à 1.
    """
    hypotheses_finales = HYPOTHESES_DCF_DEFAUT.copy()

    if hypotheses:
        hypotheses_finales.update(hypotheses)

    hypotheses_finales["horizon_dcf"] = max(
        1,
        int(round(hypotheses_finales["horizon_dcf"]))
    )

    cles_poids = [
        "poids_g_historique",
        "poids_g_consensus",
        "poids_g_fondamental"
    ]

    somme_poids = sum(hypotheses_finales[cle] for cle in cles_poids)

    if somme_poids <= 0:
        hypotheses_finales["poids_g_historique"] = HYPOTHESES_DCF_DEFAUT["poids_g_historique"]
        hypotheses_finales["poids_g_consensus"] = HYPOTHESES_DCF_DEFAUT["poids_g_consensus"]
        hypotheses_finales["poids_g_fondamental"] = HYPOTHESES_DCF_DEFAUT["poids_g_fondamental"]
    elif abs(somme_poids - 1) > 0.0001:
        for cle in cles_poids:
            hypotheses_finales[cle] = hypotheses_finales[cle] / somme_poids

        # Sécurisation du bêta manuel
    hypotheses_finales["utiliser_beta_manuel"] = convertir_booleen(
        hypotheses_finales.get("utiliser_beta_manuel", False),
        valeur_defaut=False
    )
    
    beta_manuel = hypotheses_finales.get("beta_manuel", 1.0)
    
    try:
        beta_manuel = float(beta_manuel)
    except Exception:
        beta_manuel = 1.0
    
    if beta_manuel <= 0 or beta_manuel > 3:
        beta_manuel = 1.0
    
    hypotheses_finales["beta_manuel"] = beta_manuel

    return hypotheses_finales


def charger_hypotheses(nom_fichier):
    """
    Lit l'onglet Hypothèses si le fichier existe et s'il est valide.

    Si le fichier n'existe pas, si l'onglet Hypothèses est absent,
    ou si le fichier Excel est corrompu, retourne les hypothèses par défaut.
    """
    hypotheses = HYPOTHESES_DCF_DEFAUT.copy()

    if not Path(nom_fichier).exists():
        return normaliser_hypotheses(hypotheses)

    try:
        wb = load_workbook(nom_fichier, data_only=True)

    except (BadZipFile, KeyError, InvalidFileException, OSError) as e:
        print(
            f"Attention : le fichier '{nom_fichier}' existe mais n'est pas lisible "
            f"comme classeur Excel valide. Hypothèses par défaut utilisées. Détail : {e}"
        )
        return normaliser_hypotheses(hypotheses)

    if "Hypothèses" not in wb.sheetnames:
        wb.close()
        return normaliser_hypotheses(hypotheses)

    ws = wb["Hypothèses"]

    for row in range(2, ws.max_row + 1):
        cle = ws[f"D{row}"].value
        valeur = ws[f"B{row}"].value

        if cle in hypotheses:
            if cle == "utiliser_beta_manuel":
                hypotheses[cle] = convertir_booleen(
                    valeur=valeur,
                    valeur_defaut=hypotheses[cle]
                )
            else:
                hypotheses[cle] = convertir_hypothese(
                    valeur=valeur,
                    valeur_defaut=hypotheses[cle]
                )

    wb.close()

    return normaliser_hypotheses(hypotheses)

def calculer_fcff_historique(is_stmt, bs_stmt, cf_stmt, hypotheses=None, journal=None):
    """
    Calcule un FCFF analytique historique :

        FCFF = EBIT * (1 - T) + D&A - Capex - Variation BFR

    Retourne :
        - df_fcff : tableau détaillé des composantes du FCFF
        - fcff_reference : série utilisée pour le calcul du g historique
        - fcf_retenu : flux retenu comme base de projection DCF
        - methode_fcf : description de la méthode retenue
    """

    hypotheses = normaliser_hypotheses(hypotheses)

    # EBIT
    ebit = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=[
            "EBIT",
            "Operating Income",
            "Operating Income or Loss"
        ],
        journal=journal,
        categorie="Compte de Résultat",
        element="EBIT"
    )[0]

    # Impôt effectif
    tax_provision = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=[
            "Tax Provision",
            "Income Tax Expense"
        ],
        journal=journal,
        categorie="Compte de Résultat",
        element="Impôt"
    )[0]

    pretax_income = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=[
            "Pretax Income",
            "Income Before Tax"
        ],
        journal=journal,
        categorie="Compte de Résultat",
        element="Résultat avant impôt"
    )[0]

    taux_impot_effectif = tax_provision / pretax_income
    taux_impot_effectif = taux_impot_effectif.replace([np.inf, -np.inf], np.nan)

    taux_impot_retenu = taux_impot_effectif.copy()
    taux_impot_retenu = taux_impot_retenu.where(
        (taux_impot_retenu >= 0) & (taux_impot_retenu <= 0.35),
        hypotheses["taux_impot_normalise"]
    )

    nopat = ebit * (1 - taux_impot_retenu)

    # D&A
    amortissements = obtenir_premiere_ligne_disponible(
        df=cf_stmt,
        noms_lignes=[
            "Depreciation And Amortization",
            "Depreciation Amortization Depletion",
            "Reconciled Depreciation",
            "Depreciation"
        ],
        journal=journal,
        categorie="Cash Flow",
        element="Amortissements"
    )[0].abs()

    # Capex
    capex = obtenir_premiere_ligne_disponible(
        df=cf_stmt,
        noms_lignes=[
            "Capital Expenditure",
            "Capital Expenditures",
            "Purchase Of PPE"
        ],
        journal=journal,
        categorie="Cash Flow",
        element="Capex"
    )[0].abs()

    # BFR opérationnel = stocks + créances clients - dettes fournisseurs
    stocks = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Inventory",
            "Inventories"
        ],
        journal=journal,
        categorie="Bilan",
        element="Stocks"
    )[0]

    creances = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Accounts Receivable",
            "Receivables",
            "Accounts Receivable Net",
            "Net Receivables"
        ],
        journal=journal,
        categorie="Bilan",
        element="Créances clients"
    )[0]

    fournisseurs = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Accounts Payable",
            "Payables",
            "Accounts Payable And Accrued Expense"
        ],
        journal=journal,
        categorie="Bilan",
        element="Dettes fournisseurs"
    )[0]

    bfr_operationnel = stocks + creances - fournisseurs

    # yfinance présente généralement les colonnes de la plus récente à la plus ancienne.
    # ΔBFR = BFR année N - BFR année N-1
    variation_bfr = bfr_operationnel - bfr_operationnel.shift(-1)

    fcff_analytique = nopat + amortissements - capex - variation_bfr

    # FCF yfinance en comparaison / fallback
    fcf_yfinance = obtenir_premiere_ligne_disponible(
        df=cf_stmt,
        noms_lignes=[
            "Free Cash Flow"
        ],
        journal=journal,
        categorie="Cash Flow",
        element="Free Cash Flow yfinance"
    )[0]

    fcff_valides = fcff_analytique.dropna()
    fcff_positifs = fcff_valides[fcff_valides > 0]

    if len(fcff_positifs) >= 2:
        fcf_retenu = fcff_positifs.median()
        fcff_reference = fcff_analytique
        methode_fcf = "FCFF analytique médian positif"

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="FCFF retenu",
                statut="OK",
                message="Le FCFF retenu est la médiane des FCFF analytiques positifs.",
                impact=""
            )

    else:
        fcf_yfinance_valides = fcf_yfinance.dropna()
        fcf_yfinance_positifs = fcf_yfinance_valides[fcf_yfinance_valides > 0]

        if len(fcf_yfinance_positifs) >= 2:
            fcf_retenu = fcf_yfinance_positifs.median()
            fcff_reference = fcf_yfinance
            methode_fcf = "Free Cash Flow yfinance médian positif"

            if journal is not None:
                ajouter_controle(
                    journal=journal,
                    categorie="DCF",
                    element="FCFF retenu",
                    statut="Attention",
                    message="FCFF analytique insuffisant ; utilisation de la médiane des Free Cash Flow yfinance positifs.",
                    impact="Le DCF repose sur un proxy de FCF, pas sur un FCFF reconstruit."
                )

        elif len(fcf_yfinance_valides) >= 1:
            fcf_retenu = fcf_yfinance_valides.iloc[0]
            fcff_reference = fcf_yfinance
            methode_fcf = "Dernier Free Cash Flow yfinance disponible"

            if journal is not None:
                ajouter_controle(
                    journal=journal,
                    categorie="DCF",
                    element="FCFF retenu",
                    statut="Attention",
                    message="FCFF analytique insuffisant ; utilisation du dernier Free Cash Flow yfinance disponible.",
                    impact="Le flux retenu peut être sensible à une année exceptionnelle."
                )

        else:
            fcf_retenu = np.nan
            fcff_reference = fcff_analytique
            methode_fcf = "Aucun FCF exploitable"

            if journal is not None:
                ajouter_controle(
                    journal=journal,
                    categorie="DCF",
                    element="FCFF retenu",
                    statut="Erreur",
                    message="Aucun FCFF ou Free Cash Flow exploitable n'a été trouvé.",
                    impact="Le DCF n'est pas fiable."
                )

    df_fcff = pd.DataFrame({
        "EBIT": ebit,
        "Taux d'impôt retenu": taux_impot_retenu,
        "NOPAT": nopat,
        "Amortissements": amortissements,
        "Capex": capex,
        "Stocks": stocks,
        "Créances clients": creances,
        "Dettes fournisseurs": fournisseurs,
        "BFR opérationnel": bfr_operationnel,
        "Variation BFR": variation_bfr,
        "FCFF analytique": fcff_analytique,
        "Free Cash Flow yfinance": fcf_yfinance
    }).T

    return df_fcff, fcff_reference, fcf_retenu, methode_fcf

def analyser_fiabilite_flux_fcf(fcf_series, fcf_retenu, methode_fcf, journal=None):
    """
    Analyse la qualité de la série de FCFF/FCF utilisée pour le DCF.

    Contrôles :
    - nombre de périodes exploitables ;
    - nombre de flux positifs ;
    - présence de flux négatifs ou nuls ;
    - volatilité du flux ;
    - méthode utilisée pour retenir le flux de départ.
    """
    serie = pd.Series(fcf_series).dropna().astype(float)

    diagnostic = {
        "nb_observations": len(serie),
        "nb_positifs": 0,
        "nb_non_positifs": 0,
        "part_non_positifs": np.nan,
        "moyenne": np.nan,
        "mediane": np.nan,
        "ecart_type": np.nan,
        "coefficient_variation": np.nan,
        "fcf_retenu": fcf_retenu,
        "methode_fcf": methode_fcf
    }

    if len(serie) == 0:
        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Série FCFF",
                statut="Erreur",
                message="Aucune série de FCFF/FCF exploitable n'est disponible.",
                impact="Le DCF n'est pas fiable."
            )
        return diagnostic

    nb_positifs = int((serie > 0).sum())
    nb_non_positifs = int((serie <= 0).sum())

    moyenne = serie.mean()
    mediane = serie.median()
    ecart_type = serie.std()

    if pd.notna(mediane) and abs(mediane) > 0:
        coefficient_variation = ecart_type / abs(mediane)
    else:
        coefficient_variation = np.nan

    diagnostic.update({
        "nb_positifs": nb_positifs,
        "nb_non_positifs": nb_non_positifs,
        "part_non_positifs": nb_non_positifs / len(serie),
        "moyenne": moyenne,
        "mediane": mediane,
        "ecart_type": ecart_type,
        "coefficient_variation": coefficient_variation
    })

    if journal is not None:
        if len(serie) < 3:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Historique FCFF",
                statut="Attention",
                message=f"Seulement {len(serie)} période(s) de FCFF/FCF exploitable(s).",
                impact="La normalisation du flux est moins robuste."
            )

        if nb_non_positifs > 0:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="FCFF négatifs ou nuls",
                statut="Attention",
                message=f"{nb_non_positifs} période(s) présentent un FCFF/FCF négatif ou nul.",
                impact="Le profil de génération de cash-flow est moins stable."
            )

        if pd.notna(coefficient_variation):
            if coefficient_variation >= 1:
                statut = "Attention"
                message = f"Volatilité très élevée du FCFF : coefficient de variation de {coefficient_variation:.2f}."
                impact = "Le FCFF retenu peut être très sensible au choix de normalisation."
            elif coefficient_variation >= 0.5:
                statut = "Attention"
                message = f"Volatilité élevée du FCFF : coefficient de variation de {coefficient_variation:.2f}."
                impact = "Le DCF doit être interprété avec prudence."
            else:
                statut = "OK"
                message = f"Volatilité du FCFF contenue : coefficient de variation de {coefficient_variation:.2f}."
                impact = ""

            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Volatilité FCFF",
                statut=statut,
                message=message,
                impact=impact
            )

        if "yfinance" in str(methode_fcf).lower() or "dernier" in str(methode_fcf).lower():
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Méthode FCF retenu",
                statut="Attention",
                message=f"Méthode utilisée : {methode_fcf}.",
                impact="Le flux retenu repose sur un proxy ou sur une année isolée."
            )

    return diagnostic

def securiser_wacc_g_perpetuel(wacc, g_perp, journal=None):
    """
    Vérifie que WACC > croissance perpétuelle.

    Si WACC <= g perpétuel, le modèle de Gordon-Shapiro devient invalide.
    Dans ce cas, on corrige le WACC utilisé en le positionnant à g_perp + 1%.
    """
    wacc_initial = wacc
    g_perp_initial = g_perp

    if pd.isna(wacc) or pd.isna(g_perp):
        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="WACC / croissance perpétuelle",
                statut="Erreur",
                message="WACC ou croissance perpétuelle indisponible.",
                impact="La valeur terminale n'est pas fiable."
            )

        return wacc, g_perp, np.nan, False

    if wacc <= g_perp:
        wacc_corrige = g_perp + 0.01
        spread = wacc_corrige - g_perp

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="WACC / croissance perpétuelle",
                statut="Erreur",
                message=(
                    f"WACC initial ({wacc_initial:.2%}) inférieur ou égal à la croissance perpétuelle "
                    f"({g_perp_initial:.2%}). WACC corrigé à {wacc_corrige:.2%}."
                ),
                impact="Le DCF initial était mathématiquement invalide ; la correction évite une valeur terminale incohérente."
            )

        return wacc_corrige, g_perp, spread, True

    spread = wacc - g_perp

    if journal is not None:
        if spread < 0.015:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Spread WACC - g perpétuel",
                statut="Attention",
                message=f"Spread faible entre WACC et croissance perpétuelle : {spread:.2%}.",
                impact="La valeur terminale peut être très sensible aux hypothèses."
            )
        else:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Spread WACC - g perpétuel",
                statut="OK",
                message=f"Spread WACC - croissance perpétuelle satisfaisant : {spread:.2%}.",
                impact=""
            )

    return wacc, g_perp, spread, False

def evaluer_fiabilite_dcf(diagnostic_flux, wacc, g_perp, g_final, hypotheses, methode_fcf, journal=None):
    """
    Produit un score de fiabilité DCF sur 100.

    Le score tient compte :
    - du nombre de périodes de FCFF/FCF ;
    - de la présence de flux négatifs ;
    - de la volatilité des flux ;
    - de la méthode de FCF retenue ;
    - du spread WACC - croissance perpétuelle ;
    - du plafonnement éventuel de la croissance explicite.
    """
    score = 100

    nb_obs = diagnostic_flux.get("nb_observations", 0)
    nb_positifs = diagnostic_flux.get("nb_positifs", 0)
    part_non_positifs = diagnostic_flux.get("part_non_positifs", np.nan)
    cv = diagnostic_flux.get("coefficient_variation", np.nan)

    if nb_obs < 3:
        score -= 20

    if nb_positifs < 2:
        score -= 25

    if pd.notna(part_non_positifs) and part_non_positifs > 0:
        score -= min(25, part_non_positifs * 40)

    if pd.notna(cv):
        if cv >= 1:
            score -= 25
        elif cv >= 0.5:
            score -= 15
        elif cv >= 0.3:
            score -= 5

    methode_minuscule = str(methode_fcf).lower()

    if "dernier" in methode_minuscule:
        score -= 25
    elif "yfinance" in methode_minuscule:
        score -= 15

    spread = wacc - g_perp

    if spread <= 0:
        score -= 40
    elif spread < 0.015:
        score -= 25
    elif spread < 0.025:
        score -= 10

    plafond_croissance = hypotheses.get("plafond_croissance", 0.05)

    if abs(g_final - plafond_croissance) < 0.0001:
        score -= 5

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Croissance explicite",
                statut="Attention",
                message="Le taux de croissance retenu atteint le plafond défini dans les hypothèses.",
                impact="La valorisation dépend d'une hypothèse de croissance déjà plafonnée."
            )

    score = max(0, min(100, round(score, 0)))

    if score >= 80:
        niveau = "Élevée"
        statut = "OK"
    elif score >= 60:
        niveau = "Moyenne"
        statut = "Attention"
    elif score >= 40:
        niveau = "Faible"
        statut = "Attention"
    else:
        niveau = "Très faible"
        statut = "Erreur"

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="DCF",
            element="Fiabilité DCF",
            statut=statut,
            message=f"Niveau de fiabilité DCF : {niveau} — score {score}/100.",
            impact="Ce score synthétise la robustesse des flux, des hypothèses terminales et de la méthode de FCF retenue."
        )

    return {
        "score": score,
        "niveau": niveau,
        "spread_wacc_gperp": spread
    }

def calculer_dcf(stock, ticker_symbol, is_stmt, bs_stmt, cf_stmt, hypotheses=None, journal=None):
    """
    Calcule la valorisation DCF :
    - croissance historique du FCF
    - croissance consensus analystes
    - croissance fondamentale
    - WACC
    - valeur d'entreprise
    - valeur intrinsèque par action

    Retourne :
        - df_dcf : DataFrame pour l'onglet Excel
        - donnees_football_field : dictionnaire utilisé ensuite pour le graphique
    """
    
    hypotheses = normaliser_hypotheses(hypotheses)

    df_fcff, fcf_series_reference, fcf_retenu, methode_fcf = calculer_fcff_historique(
        is_stmt=is_stmt,
        bs_stmt=bs_stmt,
        cf_stmt=cf_stmt,
        hypotheses=hypotheses,
        journal=journal
    )

    diagnostic_flux = analyser_fiabilite_flux_fcf(
        fcf_series=fcf_series_reference,
        fcf_retenu=fcf_retenu,
        methode_fcf=methode_fcf,
        journal=journal
    )
    
    # --- CALCUL DU g HISTORIQUE : CAGR du Free Cash Flow ---
    fcf_series = fcf_series_reference.dropna()

    if len(fcf_series) >= 2:
        fcf_recent = fcf_series.iloc[0]
        fcf_ancien = fcf_series.iloc[-1]
        n_annees = len(fcf_series) - 1

        if fcf_ancien > 0 and fcf_recent > 0:
            g_historique = (fcf_recent / fcf_ancien) ** (1 / n_annees) - 1
        else:
            g_historique = 0.10
    else:
        g_historique = 0.10

    # --- EXTRACTION DU g CONSENSUS ---
    try:
        growth_est = stock.growth_estimates

        if growth_est is not None and not growth_est.empty:
            g_consensus = growth_est.loc["Stock", "Next 5 Years (per annum)"]

            if isinstance(g_consensus, str):
                g_consensus = float(g_consensus.strip("%")) / 100
        else:
            g_consensus = None
    except Exception:
        g_consensus = None

    # --- CALCUL DU g FONDAMENTAL ---
    try:
        ni_recent = obtenir_ligne(is_stmt, "Net Income").iloc[0]
        equity_recent = obtenir_ligne(bs_stmt, "Stockholders Equity").iloc[0]

        if "Cash Dividends Paid" in cf_stmt.index:
            div_recent = abs(cf_stmt.loc["Cash Dividends Paid"].iloc[0])
        else:
            div_recent = 0

        payout_ratio = div_recent / ni_recent if ni_recent > 0 else 0
        retention_ratio = 1 - payout_ratio
        roe_recent = ni_recent / equity_recent if equity_recent > 0 else 0

        g_fondamentale = retention_ratio * roe_recent
        g_fondamentale = max(0, g_fondamentale)

    except Exception:
        g_fondamentale = None

    # --- TAUX SANS RISQUE ---
    try:
        tnx = yf.Ticker("^TNX")
        rf = tnx.history(period="5d")["Close"].iloc[-1] / 100
        
    except Exception:
        rf = hypotheses["rf_us_defaut"]

    if ".PA" in ticker_symbol or ".DE" in ticker_symbol:
        rf = hypotheses["rf_europe"]

    # --- COÛT DES CAPITAUX PROPRES ---
    beta_auto = stock.info.get("beta", np.nan)

    try:
        beta_auto = float(beta_auto)
    except Exception:
        beta_auto = np.nan

    if pd.isna(beta_auto) or beta_auto <= 0:
        beta_auto = 1.0

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Bêta automatique",
                statut="Attention",
                message="Bêta yfinance indisponible ou invalide ; utilisation d'un bêta par défaut de 1.00.",
                impact="Le coût des capitaux propres peut être moins précis."
            )

    if hypotheses.get("utiliser_beta_manuel", False):
        beta = hypotheses.get("beta_manuel", 1.0)
        methode_beta = "Bêta manuel"

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Bêta utilisé",
                statut="Attention",
                message=f"Bêta manuel utilisé : {beta:.2f}.",
                impact="Le WACC repose sur une hypothèse utilisateur et non sur le bêta de marché récupéré automatiquement."
            )
    else:
        beta = beta_auto
        methode_beta = "Bêta yfinance"

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Bêta utilisé",
                statut="OK",
                message=f"Bêta yfinance utilisé : {beta:.2f}.",
                impact=""
            )

    equity_risk_premium = hypotheses["prime_risque_marche"]
    re = rf + (beta * equity_risk_premium)

    print(
        f"Hypothèses WACC : "
        f"Rf={rf:.2%} | Beta={beta:.2f} ({methode_beta}) | ERP={equity_risk_premium:.2%} "
        f"-> Coût Equity={re:.2%}"
    )

    # --- COÛT DE LA DETTE ET FISCALITÉ ---
    dette_totale = obtenir_ligne(bs_stmt, "Total Debt").iloc[0]

    try:
        interets = abs(obtenir_ligne(is_stmt, "Interest Expense").iloc[0])

        rd_calcul = interets / dette_totale if dette_totale > 0 else rf + 0.015
        rd = max(rd_calcul, rf + hypotheses["spread_min_dette"])

        tax_provision = obtenir_ligne(is_stmt, "Tax Provision").iloc[0]
        pretax_income = obtenir_ligne(is_stmt, "Pretax Income").iloc[0]

        tc = tax_provision / pretax_income if pretax_income > 0 else hypotheses["taux_impot_normalise"]

        if tc < 0 or tc > 0.35:
            tc = hypotheses["taux_impot_normalise"]

    except Exception:
        rd = rf + hypotheses["spread_dette_defaut"]
        tc = hypotheses["taux_impot_normalise"]

    # --- WACC ---
    market_cap = stock.info.get("marketCap", 1)
    v = market_cap + dette_totale

    if v > 0:
        wacc = (market_cap / v * re) + (dette_totale / v * rd * (1 - tc))
    else:
        wacc = re

    print(f"WACC calculé : {wacc:.2%}")

    # --- CROISSANCE RETENUE ---
    poids_hist = hypotheses["poids_g_historique"]
    poids_cons = hypotheses["poids_g_consensus"]
    poids_fond = hypotheses["poids_g_fondamental"]

    g_h = g_historique if g_historique is not None else 0.02
    g_c = g_consensus if g_consensus is not None else 0.05
    g_f = g_fondamentale if g_fondamentale is not None else 0.03

    g_raw = (g_h * poids_hist) + (g_c * poids_cons) + (g_f * poids_fond)
    g_final = min(g_raw, hypotheses["plafond_croissance"])

    print(f"Taux de croissance retenu (g) : {g_final:.2%} (Brut: {g_raw:.2%})")

    # --- PROJECTION DES FLUX ---
    fcf_actuel = fcf_retenu

    horizon_dcf = hypotheses["horizon_dcf"]

    flux_futurs_actualises = []
    details_flux = []

    for i in range(1, horizon_dcf + 1):
        fcf_projete = fcf_actuel * (1 + g_final) ** i
        facteur_actualisation = 1 / (1 + wacc) ** i
        fcf_actualise = fcf_projete * facteur_actualisation

        flux_futurs_actualises.append(fcf_actualise)

        details_flux.append({
            "Année": i,
            "FCF projeté": fcf_projete,
            "Facteur d'actualisation": facteur_actualisation,
            "FCF actualisé": fcf_actualise
        })

    # --- VALEUR TERMINALE ---
    g_perp = hypotheses["croissance_perpetuelle"]

    wacc, g_perp, spread_wacc_gperp, wacc_corrige = securiser_wacc_g_perpetuel(
        wacc=wacc,
        g_perp=g_perp,
        journal=journal
    )

    diagnostic_dcf = evaluer_fiabilite_dcf(
        diagnostic_flux=diagnostic_flux,
        wacc=wacc,
        g_perp=g_perp,
        g_final=g_final,
        hypotheses=hypotheses,
        methode_fcf=methode_fcf,
        journal=journal
    )

    valeur_terminale = (
        fcf_actuel
        * (1 + g_final) ** horizon_dcf
        * (1 + g_perp)
    ) / (wacc - g_perp)

    valeur_terminale_actu = valeur_terminale / (1 + wacc) ** horizon_dcf

    # --- VALEUR D'ENTREPRISE ET VALEUR PAR ACTION ---
    valeur_entreprise = sum(flux_futurs_actualises) + valeur_terminale_actu

    if "Net Debt" in bs_stmt.index:
        net_debt = bs_stmt.loc["Net Debt"].iloc[0]
    else:
        net_debt = 0

    valeur_equite = valeur_entreprise - net_debt

    nb_actions = stock.info.get("sharesOutstanding", 1)
    prix_actuel = stock.info.get("currentPrice", 0)

    prix_cible = valeur_equite / nb_actions if nb_actions > 0 else 0
    marge_securite = (prix_cible / prix_actuel) - 1 if prix_actuel > 0 else 0

    df_dcf_detail = pd.DataFrame(details_flux)

    df_dcf_synthese = pd.DataFrame({
        "Élément": [
            "FCF actuel",
            "Somme des FCF actualisés",
            "Valeur terminale",
            "Valeur terminale actualisée",
            "Valeur d'entreprise",
            "Dette nette",
            "Valeur des capitaux propres",
            "Nombre d'actions",
            "Prix cible",
            "Prix du marché",
            "Marge de sécurité"
        ],
        "Valeur": [
            fcf_actuel,
            sum(flux_futurs_actualises),
            valeur_terminale,
            valeur_terminale_actu,
            valeur_entreprise,
            net_debt,
            valeur_equite,
            nb_actions,
            prix_cible,
            prix_actuel,
            marge_securite
        ],
        "Format": [
            "montant",
            "montant",
            "montant",
            "montant",
            "montant",
            "montant",
            "montant",
            "nombre",
            "prix",
            "prix",
            "pourcentage"
        ]
    })

    df_dcf = pd.DataFrame({
        "Paramètre": [
            "g historique (CAGR FCF)",
            "g consensus (Analystes 5 ans)",
            "g approche fondamentale",
            "g pondéré",
            "Bêta utilisé",
            "Méthode bêta",
            "WACC (Taux actualisation)",
            "FCFF retenu",
            "Méthode FCF retenu",
            "Volatilité FCFF (CV)",
            "Part FCFF non positifs",
            "Spread WACC - g perpétuel",
            "Score fiabilité DCF",
            "Niveau fiabilité DCF",
            "Valeur d'Entreprise",
            "Dette Nette",
            "VALEUR INTRINSÈQUE / ACTION",
            "PRIX DU MARCHÉ",
            "MARGE DE SÉCURITÉ"
        ],
        "Valeur": [
            g_historique,
            g_consensus if g_consensus is not None else np.nan,
            g_fondamentale if g_fondamentale is not None else np.nan,
            g_final,
            beta,
            methode_beta,
            wacc,
            fcf_actuel,
            methode_fcf,
            diagnostic_flux["coefficient_variation"],
            diagnostic_flux["part_non_positifs"],
            diagnostic_dcf["spread_wacc_gperp"],
            diagnostic_dcf["score"],
            diagnostic_dcf["niveau"],
            valeur_entreprise,
            net_debt,
            prix_cible,
            prix_actuel,
            marge_securite
        ],
        "Format": [
            "pourcentage",
            "pourcentage",
            "pourcentage",
            "pourcentage",
            "multiple",
            "texte",
            "pourcentage",
            "montant",
            "texte",
            "multiple",
            "pourcentage",
            "pourcentage",
            "nombre",
            "texte",
            "montant",
            "montant",
            "prix",
            "prix",
            "pourcentage"
        ]
    })

    donnees_football_field = {
        "wacc": wacc,
        "g_final": g_final,
        "g_perp": g_perp,
        "horizon_dcf": horizon_dcf,
        "fcf_actuel": fcf_actuel,
        "net_debt": net_debt,
        "nb_actions": nb_actions,
        "prix_actuel": prix_actuel,
        "prix_cible": prix_cible,
        "methode_fcf": methode_fcf,
        "score_fiabilite_dcf": diagnostic_dcf["score"],
        "niveau_fiabilite_dcf": diagnostic_dcf["niveau"],
        "spread_wacc_gperp": diagnostic_dcf["spread_wacc_gperp"],
        "volatilite_fcff": diagnostic_flux["coefficient_variation"],
        "part_fcff_non_positifs": diagnostic_flux["part_non_positifs"],
        "wacc_corrige": wacc_corrige,
        "beta_utilise": beta,
        "methode_beta": methode_beta
    }

    return df_dcf, df_dcf_detail, df_dcf_synthese, df_fcff, donnees_football_field

def creer_football_field_plot(stock, ticker_symbol, donnees_football_field):
    """
    Crée un Football Field Plot à partir des résultats du DCF,
    des objectifs analystes et du range 52 semaines.

    Retourne :
        - nom_image_temp : chemin de l'image temporaire générée
        - None si aucune donnée exploitable n'est disponible
    """

    print(f"--- Construction du Football Field Plot pour {ticker_symbol} ---")

    wacc = donnees_football_field["wacc"]
    g_final = donnees_football_field["g_final"]
    g_perp = donnees_football_field["g_perp"]
    horizon_dcf = donnees_football_field.get("horizon_dcf", 5)
    fcf_actuel = donnees_football_field["fcf_actuel"]
    net_debt = donnees_football_field["net_debt"]
    nb_actions = donnees_football_field["nb_actions"]
    prix_actuel = donnees_football_field["prix_actuel"]
    prix_cible = donnees_football_field["prix_cible"]

    ranges_data = {}

    # 1. Analyse de sensibilité DCF
    try:
        wacc_bear = wacc + 0.01
        g_bear = g_final - 0.005

        if wacc_bear <= g_perp:
            wacc_bear = g_perp + 0.01

        flux_bear = sum([
            (fcf_actuel * (1 + g_bear) ** i) / (1 + wacc_bear) ** i
            for i in range(1, horizon_dcf + 1)
        ])

        term_bear = (
            (fcf_actuel * (1 + g_bear) ** 5 * (1 + g_perp))
            / (wacc_bear - g_perp)
        ) / (1 + wacc_bear) ** 5

        val_bear = ((flux_bear + term_bear) - net_debt) / nb_actions

        wacc_bull = wacc - 0.01
        g_bull = g_final + 0.005

        if wacc_bull <= g_perp:
            wacc_bull = g_perp + 0.01

        flux_bull = sum([
            (fcf_actuel * (1 + g_bull) ** i) / (1 + wacc_bull) ** i
            for i in range(1, horizon_dcf + 1)
        ])

        term_bull = (
            (fcf_actuel * (1 + g_bull) ** horizon_dcf * (1 + g_perp))
            / (wacc_bull - g_perp)
        ) / (1 + wacc_bull) ** horizon_dcf

        val_bull = ((flux_bull + term_bull) - net_debt) / nb_actions

        if np.isfinite(val_bear) and np.isfinite(val_bull):
            ranges_data["DCF (Sensibilité)"] = [
                min(val_bear, val_bull),
                max(val_bear, val_bull)
            ]

    except Exception as e:
        print(f"Impossible de calculer la sensibilité DCF : {e}")

    # 2. Objectifs analystes
    tgt_low = stock.info.get("targetLowPrice")
    tgt_high = stock.info.get("targetHighPrice")

    if tgt_low and tgt_high:
        ranges_data["Analyst Targets"] = [tgt_low, tgt_high]

    # 3. Range 52 semaines
    yr_low = stock.info.get("fiftyTwoWeekLow")
    yr_high = stock.info.get("fiftyTwoWeekHigh")

    if yr_low and yr_high:
        ranges_data["52-Week Range"] = [yr_low, yr_high]

    if not ranges_data:
        print("Aucune donnée disponible pour générer le Football Field Plot.")
        return None

    labels = list(ranges_data.keys())
    mins = [v[0] for v in ranges_data.values()]
    maxs = [v[1] for v in ranges_data.values()]
    widths = [h - l for h, l in zip(maxs, mins)]
    y_pos = np.arange(len(labels))

    fig, ax = plt.subplots(figsize=(8, 4))

    global_min = min(mins)
    global_max = max(maxs)
    padding = (global_max - global_min) * 0.15

    if padding == 0:
        padding = max(abs(global_max) * 0.10, 1)

    ax.set_xlim(global_min - padding, global_max + padding)

    bars = ax.barh(
        y_pos,
        widths,
        left=mins,
        height=0.4,
        color="skyblue",
        edgecolor="navy",
        alpha=0.7
    )

    ax.set_yticks([])

    for i, bar in enumerate(bars):
        ax.text(
            mins[i],
            i + 0.25,
            labels[i],
            fontsize=10,
            fontweight="bold",
            color="#333333",
            va="bottom",
            ha="left"
        )

        ax.text(
            mins[i],
            i,
            f"{mins[i]:.2f} ",
            va="center",
            ha="right",
            fontsize=9,
            fontweight="bold"
        )

        ax.text(
            maxs[i],
            i,
            f" {maxs[i]:.2f}",
            va="center",
            ha="left",
            fontsize=9,
            fontweight="bold"
        )

    if prix_actuel and prix_actuel > 0:
        ax.axvline(
            prix_actuel,
            color="red",
            linestyle="--",
            linewidth=1.5,
            label=f"Prix Actuel: {prix_actuel:.2f}"
        )

    if prix_cible and np.isfinite(prix_cible):
        ax.axvline(
            prix_cible,
            color="green",
            linestyle="-",
            linewidth=1.5,
            label=f"DCF Base: {prix_cible:.2f}"
        )

    ax.set_title(f"Football Field Valuation - {ticker_symbol}", pad=20)
    ax.legend(loc="lower right")
    ax.grid(axis="x", linestyle="--", alpha=0.5)

    ax.spines["left"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["top"].set_visible(False)

    plt.tight_layout()

    nom_image_temp = f"temp_plot_{ticker_symbol}.png"
    plt.savefig(nom_image_temp)
    plt.close()

    return nom_image_temp

def inserer_image_dans_excel(nom_fichier, nom_feuille, chemin_image, cellule="E2"):
    """
    Insère une image dans une feuille Excel existante.

    Si la feuille contient déjà des images, elles sont supprimées pour éviter
    l'empilement à chaque mise à jour du fichier.
    """
    if chemin_image is None:
        return

    if not os.path.exists(chemin_image):
        return

    wb = load_workbook(nom_fichier)

    if nom_feuille not in wb.sheetnames:
        wb.close()
        raise ValueError(f"La feuille '{nom_feuille}' n'existe pas dans {nom_fichier}")

    ws = wb[nom_feuille]

    ws._images = []

    img = Image(chemin_image)
    ws.add_image(img, cellule)

    wb.save(nom_fichier)
    wb.close()

    os.remove(chemin_image)

def creer_ou_mettre_a_jour_onglet_hypotheses(nom_fichier, hypotheses):
    """
    Crée l'onglet Hypothèses s'il n'existe pas.
    S'il existe déjà, ajoute uniquement les hypothèses manquantes.
    Les valeurs déjà saisies par l'utilisateur ne sont pas écrasées.
    """
    wb = load_workbook(nom_fichier)

    if "Hypothèses" not in wb.sheetnames:
        ws = wb.create_sheet("Hypothèses")

        ws["A1"] = "Paramètre"
        ws["B1"] = "Valeur"
        ws["C1"] = "Description"
        ws["D1"] = "Clé Python"

        header_fill = PatternFill("solid", fgColor="1F4E78")
        header_font = Font(color="FFFFFF", bold=True)

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

    else:
        ws = wb["Hypothèses"]

    # Clés déjà présentes dans la colonne D
    cles_existantes = set()

    for row in range(2, ws.max_row + 1):
        cle = ws[f"D{row}"].value

        if cle:
            cles_existantes.add(cle)

    # Ajout uniquement des hypothèses absentes
    ligne = ws.max_row + 1

    for cle, libelle, valeur_defaut, description in HYPOTHESES_DCF_META:
        if cle in cles_existantes:
            continue

        valeur = hypotheses.get(cle, valeur_defaut)

        ws[f"A{ligne}"] = libelle
        ws[f"C{ligne}"] = description
        ws[f"D{ligne}"] = cle

        if cle == "utiliser_beta_manuel":
            ws[f"B{ligne}"] = "Oui" if valeur else "Non"
            ws[f"B{ligne}"].number_format = "@"

        elif cle == "horizon_dcf":
            ws[f"B{ligne}"] = valeur
            ws[f"B{ligne}"].number_format = "0"

        elif cle == "beta_manuel":
            ws[f"B{ligne}"] = valeur
            ws[f"B{ligne}"].number_format = "0.00"

        else:
            ws[f"B{ligne}"] = valeur
            ws[f"B{ligne}"].number_format = "0.00%"

        ligne += 1

    # Mise en forme générale
    ws.column_dimensions["A"].width = 35
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 75
    ws.column_dimensions["D"].width = 30

    ws.freeze_panes = "A2"

    wb.save(nom_fichier)
    wb.close()


def appliquer_formules_excel_dcf(nom_fichier, donnees_football_field):
    """
    Remplace les valeurs statiques des onglets DCF Détaillé et Synthèse DCF
    par des formules Excel.

    Cela rend le DCF plus transparent et plus proche d'un vrai modèle financier.
    """
    wb = load_workbook(nom_fichier)

    if "DCF Détaillé" not in wb.sheetnames or "Synthèse DCF" not in wb.sheetnames:
        wb.close()
        raise ValueError("Les onglets 'DCF Détaillé' et/ou 'Synthèse DCF' sont absents.")

    ws_detail = wb["DCF Détaillé"]
    ws_synthese = wb["Synthèse DCF"]

    horizon_dcf = int(donnees_football_field.get("horizon_dcf", 5))

    # Inputs utilisés par le modèle
    fcf_actuel = donnees_football_field["fcf_actuel"]
    g_final = donnees_football_field["g_final"]
    wacc = donnees_football_field["wacc"]
    g_perp = donnees_football_field["g_perp"]
    net_debt = donnees_football_field["net_debt"]
    nb_actions = donnees_football_field["nb_actions"]
    prix_actuel = donnees_football_field["prix_actuel"]

    # Nettoyage des anciennes zones
    for row in ws_detail.iter_rows():
        for cell in row:
            cell.value = None

    for row in ws_synthese.iter_rows():
        for cell in row:
            cell.value = None

    # =========================
    # Onglet DCF Détaillé
    # =========================

    ws_detail["A1"] = "Année"
    ws_detail["B1"] = "FCF projeté"
    ws_detail["C1"] = "Facteur d'actualisation"
    ws_detail["D1"] = "FCF actualisé"

    for cell in ws_detail[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # Bloc d'inputs à droite
    ws_detail["F1"] = "Inputs DCF"
    ws_detail["F1"].font = Font(bold=True)

    inputs = [
        ("FCF actuel", fcf_actuel, "montant"),
        ("g retenu", g_final, "pourcentage"),
        ("WACC", wacc, "pourcentage"),
        ("Croissance perpétuelle", g_perp, "pourcentage"),
        ("Dette nette", net_debt, "montant"),
        ("Nombre d'actions", nb_actions, "nombre"),
        ("Prix du marché", prix_actuel, "prix")
    ]

    for i, (libelle, valeur, fmt) in enumerate(inputs, start=2):
        ws_detail[f"F{i}"] = libelle
        ws_detail[f"G{i}"] = valeur

        if fmt == "pourcentage":
            ws_detail[f"G{i}"].number_format = "0.00%"
        elif fmt == "montant":
            ws_detail[f"G{i}"].number_format = '#,##0'
        elif fmt == "prix":
            ws_detail[f"G{i}"].number_format = '#,##0.00'
        else:
            ws_detail[f"G{i}"].number_format = '#,##0'

    # Formules année par année
    for row in range(2, horizon_dcf + 2):
        annee = row - 1

        ws_detail[f"A{row}"] = annee
        ws_detail[f"B{row}"] = f"=$G$2*(1+$G$3)^A{row}"
        ws_detail[f"C{row}"] = f"=1/(1+$G$4)^A{row}"
        ws_detail[f"D{row}"] = f"=B{row}*C{row}"

        ws_detail[f"A{row}"].number_format = "0"
        ws_detail[f"B{row}"].number_format = '#,##0'
        ws_detail[f"C{row}"].number_format = "0.00%"
        ws_detail[f"D{row}"].number_format = '#,##0'

    total_row = horizon_dcf + 3

    ws_detail[f"C{total_row}"] = "Somme des FCF actualisés"
    ws_detail[f"D{total_row}"] = f"=SUM(D2:D{horizon_dcf + 1})"

    ws_detail[f"C{total_row + 1}"] = "Valeur terminale"
    ws_detail[f"D{total_row + 1}"] = f"=B{horizon_dcf + 1}*(1+$G$5)/($G$4-$G$5)"

    ws_detail[f"C{total_row + 2}"] = "Valeur terminale actualisée"
    ws_detail[f"D{total_row + 2}"] = f"=D{total_row + 1}/(1+$G$4)^{horizon_dcf}"

    ws_detail[f"C{total_row + 3}"] = "Valeur d'entreprise"
    ws_detail[f"D{total_row + 3}"] = f"=D{total_row}+D{total_row + 2}"

    ws_detail[f"C{total_row + 4}"] = "Dette nette"
    ws_detail[f"D{total_row + 4}"] = "=$G$6"

    ws_detail[f"C{total_row + 5}"] = "Valeur des capitaux propres"
    ws_detail[f"D{total_row + 5}"] = f"=D{total_row + 3}-D{total_row + 4}"

    ws_detail[f"C{total_row + 6}"] = "Nombre d'actions"
    ws_detail[f"D{total_row + 6}"] = "=$G$7"

    ws_detail[f"C{total_row + 7}"] = "Prix cible"
    ws_detail[f"D{total_row + 7}"] = f"=D{total_row + 5}/D{total_row + 6}"

    ws_detail[f"C{total_row + 8}"] = "Prix du marché"
    ws_detail[f"D{total_row + 8}"] = "=$G$8"

    ws_detail[f"C{total_row + 9}"] = "Marge de sécurité"
    ws_detail[f"D{total_row + 9}"] = f"=D{total_row + 7}/D{total_row + 8}-1"

    for row in range(total_row, total_row + 10):
        ws_detail[f"C{row}"].font = Font(bold=True)
        ws_detail[f"D{row}"].font = Font(bold=True)

        if row == total_row + 9:
            ws_detail[f"D{row}"].number_format = "0.00%"
        elif row in [total_row + 7, total_row + 8]:
            ws_detail[f"D{row}"].number_format = '#,##0.00'
        else:
            ws_detail[f"D{row}"].number_format = '#,##0'

    ws_detail.column_dimensions["A"].width = 12
    ws_detail.column_dimensions["B"].width = 20
    ws_detail.column_dimensions["C"].width = 30
    ws_detail.column_dimensions["D"].width = 22
    ws_detail.column_dimensions["F"].width = 26
    ws_detail.column_dimensions["G"].width = 18

    ws_detail.freeze_panes = "A2"

    # =========================
    # Onglet Synthèse DCF
    # =========================

    ws_synthese["A1"] = "Élément"
    ws_synthese["B1"] = "Valeur"
    ws_synthese["C1"] = "Format"

    for cell in ws_synthese[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    lignes_synthese = [
        ("FCF actuel", "='DCF Détaillé'!$G$2", "montant"),
        ("Somme des FCF actualisés", f"='DCF Détaillé'!$D${total_row}", "montant"),
        ("Valeur terminale", f"='DCF Détaillé'!$D${total_row + 1}", "montant"),
        ("Valeur terminale actualisée", f"='DCF Détaillé'!$D${total_row + 2}", "montant"),
        ("Valeur d'entreprise", f"='DCF Détaillé'!$D${total_row + 3}", "montant"),
        ("Dette nette", f"='DCF Détaillé'!$D${total_row + 4}", "montant"),
        ("Valeur des capitaux propres", f"='DCF Détaillé'!$D${total_row + 5}", "montant"),
        ("Nombre d'actions", f"='DCF Détaillé'!$D${total_row + 6}", "nombre"),
        ("Prix cible", f"='DCF Détaillé'!$D${total_row + 7}", "prix"),
        ("Prix du marché", f"='DCF Détaillé'!$D${total_row + 8}", "prix"),
        ("Marge de sécurité", f"='DCF Détaillé'!$D${total_row + 9}", "pourcentage")
    ]

    for row, (element, formule, fmt) in enumerate(lignes_synthese, start=2):
        ws_synthese[f"A{row}"] = element
        ws_synthese[f"B{row}"] = formule
        ws_synthese[f"C{row}"] = fmt

        if fmt == "pourcentage":
            ws_synthese[f"B{row}"].number_format = "0.00%"
        elif fmt == "montant":
            ws_synthese[f"B{row}"].number_format = '#,##0'
        elif fmt == "prix":
            ws_synthese[f"B{row}"].number_format = '#,##0.00'
        elif fmt == "nombre":
            ws_synthese[f"B{row}"].number_format = '#,##0'
        else:
            ws_synthese[f"B{row}"].number_format = "0.00"

    ws_synthese.column_dimensions["A"].width = 35
    ws_synthese.column_dimensions["B"].width = 22
    ws_synthese.column_dimensions["C"].width = 16

    ws_synthese.freeze_panes = "A2"
    
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    
    wb.save(nom_fichier)
    wb.close()

def creer_onglet_sensibilite_dcf(nom_fichier, donnees_football_field):
    """
    Crée un onglet de sensibilité DCF.

    La table teste l'impact de deux hypothèses :
    - WACC
    - croissance perpétuelle

    Elle génère :
    - une table de prix cible par action ;
    - une table de marge de sécurité par rapport au prix de marché.
    """

    wb = load_workbook(nom_fichier)

    nom_feuille = "Sensibilité DCF"

    if nom_feuille in wb.sheetnames:
        del wb[nom_feuille]

    if "Synthèse DCF" in wb.sheetnames:
        index_position = wb.sheetnames.index("Synthèse DCF") + 1
        ws = wb.create_sheet(nom_feuille, index_position)
    else:
        ws = wb.create_sheet(nom_feuille)

    horizon_dcf = int(donnees_football_field.get("horizon_dcf", 5))

    wacc_central = float(donnees_football_field["wacc"])
    g_perp_central = float(donnees_football_field["g_perp"])

    # Scénarios autour des hypothèses centrales
    wacc_values = [
        max(0.001, wacc_central - 0.010),
        max(0.001, wacc_central - 0.005),
        wacc_central,
        wacc_central + 0.005,
        wacc_central + 0.010
    ]

    g_perp_values = [
        max(0.000, g_perp_central - 0.010),
        max(0.000, g_perp_central - 0.005),
        g_perp_central,
        g_perp_central + 0.005,
        g_perp_central + 0.010
    ]

    # Références vers l'onglet DCF Détaillé
    fcf_ref = "'DCF Détaillé'!$G$2"
    g_ref = "'DCF Détaillé'!$G$3"
    dette_ref = "'DCF Détaillé'!$G$6"
    actions_ref = "'DCF Détaillé'!$G$7"
    prix_marche_ref = "'DCF Détaillé'!$G$8"

    # =========================
    # Table 1 : Prix cible
    # =========================

    ws["A1"] = "Sensibilité DCF - Prix cible par action"
    ws["A1"].font = Font(bold=True, size=13)

    ws["A2"] = "WACC \\ Croissance perpétuelle"
    ws["A2"].font = Font(bold=True)

    for col_idx, g_perp in enumerate(g_perp_values, start=2):
        cell = ws.cell(row=2, column=col_idx)
        cell.value = g_perp
        cell.number_format = "0.00%"
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for row_idx, wacc in enumerate(wacc_values, start=3):
        ws.cell(row=row_idx, column=1).value = wacc
        ws.cell(row=row_idx, column=1).number_format = "0.00%"
        ws.cell(row=row_idx, column=1).font = Font(bold=True)

        for col_idx, _ in enumerate(g_perp_values, start=2):
            col_letter = get_column_letter(col_idx)

            flux_actualises = "+".join([
                f"({fcf_ref}*(1+{g_ref})^{annee}/(1+$A{row_idx})^{annee})"
                for annee in range(1, horizon_dcf + 1)
            ])

            valeur_terminale = (
                f"(({fcf_ref}*(1+{g_ref})^{horizon_dcf}"
                f"*(1+{col_letter}$2)/($A{row_idx}-{col_letter}$2))"
                f"/(1+$A{row_idx})^{horizon_dcf})"
            )

            formule = (
                f"=IF($A{row_idx}>{col_letter}$2,"
                f"(({flux_actualises})+{valeur_terminale}-{dette_ref})/{actions_ref},"
                f"NA())"
            )

            cell = ws.cell(row=row_idx, column=col_idx)
            cell.value = formule
            cell.number_format = '#,##0.00'

    # =========================
    # Table 2 : Marge de sécurité
    # =========================

    ligne_debut_marge = 11

    ws[f"A{ligne_debut_marge}"] = "Sensibilité DCF - Marge de sécurité vs prix de marché"
    ws[f"A{ligne_debut_marge}"].font = Font(bold=True, size=13)

    ws[f"A{ligne_debut_marge + 1}"] = "WACC \\ Croissance perpétuelle"
    ws[f"A{ligne_debut_marge + 1}"].font = Font(bold=True)

    for col_idx, g_perp in enumerate(g_perp_values, start=2):
        cell = ws.cell(row=ligne_debut_marge + 1, column=col_idx)
        cell.value = g_perp
        cell.number_format = "0.00%"
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for row_offset, wacc in enumerate(wacc_values):
        row_idx = ligne_debut_marge + 2 + row_offset
        source_row = 3 + row_offset

        ws.cell(row=row_idx, column=1).value = wacc
        ws.cell(row=row_idx, column=1).number_format = "0.00%"
        ws.cell(row=row_idx, column=1).font = Font(bold=True)

        for col_idx, _ in enumerate(g_perp_values, start=2):
            col_letter = get_column_letter(col_idx)
            source_cell = f"{col_letter}{source_row}"

            cell = ws.cell(row=row_idx, column=col_idx)
            cell.value = f"=IFERROR({source_cell}/{prix_marche_ref}-1,NA())"
            cell.number_format = "0.00%"

    # =========================
    # Mise en forme
    # =========================

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    for row in [2, ligne_debut_marge + 1]:
        for col in range(1, 7):
            cell = ws.cell(row=row, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

    for row in list(range(3, 8)) + list(range(ligne_debut_marge + 2, ligne_debut_marge + 7)):
        ws.cell(row=row, column=1).fill = PatternFill("solid", fgColor="D9EAF7")

    ws.column_dimensions["A"].width = 32

    for col_idx in range(2, 7):
        ws.column_dimensions[get_column_letter(col_idx)].width = 16

    ws.freeze_panes = "B3"

    # Force le recalcul à l'ouverture du fichier par Excel
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True

    wb.save(nom_fichier)
    wb.close()

def creer_onglet_dashboard(nom_fichier, ticker_symbol, donnees_football_field):
    """
    Crée un onglet Dashboard en première position du classeur.

    Le dashboard résume :
    - la valorisation DCF ;
    - les principales hypothèses ;
    - le score de fiabilité ;
    - quelques ratios financiers clés.
    """
    wb = load_workbook(nom_fichier)

    nom_feuille = "Dashboard"

    if nom_feuille in wb.sheetnames:
        del wb[nom_feuille]

    ws = wb.create_sheet(nom_feuille, 0)

    horizon_dcf = int(donnees_football_field.get("horizon_dcf", 5))
    total_row = horizon_dcf + 3

    row_ve = total_row + 3
    row_equity = total_row + 5
    row_prix_cible = total_row + 7
    row_prix_marche = total_row + 8
    row_marge = total_row + 9

    # =========================
    # Styles
    # =========================
    bleu_fonce = "1F4E78"
    bleu_clair = "D9EAF7"
    gris_clair = "F2F2F2"

    titre_fill = PatternFill("solid", fgColor=bleu_fonce)
    section_fill = PatternFill("solid", fgColor=bleu_clair)
    header_fill = PatternFill("solid", fgColor=gris_clair)

    vert_fill = PatternFill("solid", fgColor="C6EFCE")
    jaune_fill = PatternFill("solid", fgColor="FFEB9C")
    rouge_fill = PatternFill("solid", fgColor="FFC7CE")

    titre_font = Font(color="FFFFFF", bold=True, size=14)
    section_font = Font(bold=True)
    header_font = Font(bold=True)

    # =========================
    # Titre
    # =========================
    ws["A1"] = f"Dashboard - Analyse Financière {ticker_symbol}"
    ws["A1"].fill = titre_fill
    ws["A1"].font = titre_font
    ws["A1"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A1:D1")

    ws["A2"] = "Synthèse automatisée du rapport financier"
    ws["A2"].font = Font(italic=True)
    ws.merge_cells("A2:D2")

    # =========================
    # Bloc Valorisation
    # =========================
    ws["A4"] = "Valorisation DCF"
    ws["A4"].fill = section_fill
    ws["A4"].font = section_font
    ws.merge_cells("A4:D4")

    lignes_valorisation = [
        ("Prix de marché", f"='DCF Détaillé'!$D${row_prix_marche}", "prix"),
        ("Prix cible DCF", f"='DCF Détaillé'!$D${row_prix_cible}", "prix"),
        ("Marge de sécurité", f"='DCF Détaillé'!$D${row_marge}", "pourcentage"),
        ("Valeur d'entreprise", f"='DCF Détaillé'!$D${row_ve}", "montant"),
        ("Valeur des capitaux propres", f"='DCF Détaillé'!$D${row_equity}", "montant"),
        ("FCFF retenu", "='DCF Détaillé'!$G$2", "montant"),
        ("Méthode FCF", donnees_football_field.get("methode_fcf", ""), "texte"),
        ("WACC", "='DCF Détaillé'!$G$4", "pourcentage"),
        ("Croissance explicite", "='DCF Détaillé'!$G$3", "pourcentage"),
        ("Croissance perpétuelle", "='DCF Détaillé'!$G$5", "pourcentage"),
        ("Bêta utilisé", donnees_football_field.get("beta_utilise", ""), "multiple"),
        ("Méthode bêta", donnees_football_field.get("methode_beta", ""), "texte"),
        ("Score fiabilité DCF", donnees_football_field.get("score_fiabilite_dcf", ""), "nombre"),
        ("Niveau fiabilité DCF", donnees_football_field.get("niveau_fiabilite_dcf", ""), "texte")
    ]

    ws["A5"] = "Indicateur"
    ws["B5"] = "Valeur"
    ws["C5"] = "Lecture"
    ws["D5"] = "Source"

    for cell in ws[5]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for i, (libelle, valeur, fmt) in enumerate(lignes_valorisation, start=6):
        ws[f"A{i}"] = libelle
        ws[f"B{i}"] = valeur
        ws[f"D{i}"] = "DCF"

        if fmt == "pourcentage":
            ws[f"B{i}"].number_format = "0.00%"
        elif fmt == "montant":
            ws[f"B{i}"].number_format = '#,##0'
        elif fmt == "prix":
            ws[f"B{i}"].number_format = '#,##0.00'
        elif fmt == "multiple":
            ws[f"B{i}"].number_format = "0.00x"
        elif fmt == "nombre":
            ws[f"B{i}"].number_format = "0"
        else:
            ws[f"B{i}"].number_format = "@"

    ws["C6"] = "Prix observé sur le marché"
    ws["C7"] = "Valeur intrinsèque estimée"
    ws["C8"] = "Écart entre valeur DCF et prix de marché"
    ws["C11"] = "Flux de référence projeté"
    ws["C13"] = "Taux d'actualisation"
    ws["C18"] = "Score interne de robustesse"

    ws["B8"].fill = jaune_fill
    ws["B8"].font = Font(bold=True)

    # =========================
    # Conclusion automatique
    # =========================
    ligne_conclusion = 22

    ws[f"A{ligne_conclusion}"] = "Conclusion automatique"
    ws[f"A{ligne_conclusion}"].fill = section_fill
    ws[f"A{ligne_conclusion}"].font = section_font
    ws.merge_cells(
        start_row=ligne_conclusion,
        start_column=1,
        end_row=ligne_conclusion,
        end_column=4
    )

    ws[f"A{ligne_conclusion + 1}"] = "Lecture"
    ws[f"B{ligne_conclusion + 1}"] = (
        '=IF(B8>0.2,'
        '"Sous-valorisation significative selon le DCF",'
        'IF(B8>0,'
        '"Sous-valorisation modérée selon le DCF",'
        'IF(B8>-0.1,'
        '"Valorisation proche du marché",'
        '"Survalorisation selon le DCF")))'
    )

    ws[f"B{ligne_conclusion + 1}"].font = Font(bold=True)
    ws[f"B{ligne_conclusion + 1}"].fill = vert_fill

    ws[f"A{ligne_conclusion + 2}"] = "Réserve"
    ws[f"B{ligne_conclusion + 2}"] = (
        "Conclusion conditionnelle aux hypothèses de FCFF, WACC, croissance explicite et croissance perpétuelle."
    )
    ws.merge_cells(
        start_row=ligne_conclusion + 2,
        start_column=2,
        end_row=ligne_conclusion + 2,
        end_column=4
    )

    # =========================
    # KPIs financiers
    # =========================
    ligne_kpi = 26

    ws[f"A{ligne_kpi}"] = "Principaux ratios financiers"
    ws[f"A{ligne_kpi}"].fill = section_fill
    ws[f"A{ligne_kpi}"].font = section_font
    ws.merge_cells(
        start_row=ligne_kpi,
        start_column=1,
        end_row=ligne_kpi,
        end_column=4
    )

    ws[f"A{ligne_kpi + 1}"] = "Ratio"
    ws[f"B{ligne_kpi + 1}"] = "Dernière période"
    ws[f"C{ligne_kpi + 1}"] = "Commentaire"
    ws[f"D{ligne_kpi + 1}"] = "Source"

    for cell in ws[ligne_kpi + 1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    kpis = [
        ("Marge nette", "='Analyse Ratios'!$B$2", "Rentabilité nette", "Analyse Ratios", "pourcentage"),
        ("ROE moyen", "='Analyse Ratios'!$B$3", "Rentabilité des fonds propres moyens", "Analyse Ratios", "pourcentage"),
        ("ROA moyen", "='Analyse Ratios'!$B$4", "Rentabilité de l'actif moyen", "Analyse Ratios", "pourcentage"),
        ("Conversion cash", "='Analyse Ratios'!$B$5", "FCF / Résultat net", "Analyse Ratios", "pourcentage"),
        ("Rotation stocks", "='Ratios de Rotation'!$B$2", "Nombre de rotations annuelles", "Ratios de Rotation", "multiple"),
        ("Délai stocks", "='Ratios de Rotation'!$B$4", "Durée moyenne en jours", "Ratios de Rotation", "jours"),
        ("Délai recouvrement clients", "='Ratios de Rotation'!$B$6", "Durée moyenne en jours", "Ratios de Rotation", "jours"),
        ("Liquidité générale", "='Ratios Equilibre'!$B$4", "Actif circulant / passif circulant", "Ratios Equilibre", "pourcentage"),
        ("Dette LT / CAF", "='Structure Financière'!$B$10", "Années de CAF nécessaires", "Structure Financière", "nombre"),
        ("Couverture intérêts", "='Structure Financière'!$B$13", "EBIT / frais financiers", "Structure Financière", "multiple")
    ]

    for i, (ratio, formule, commentaire, source, fmt) in enumerate(kpis, start=ligne_kpi + 2):
        ws[f"A{i}"] = ratio
        ws[f"B{i}"] = formule
        ws[f"C{i}"] = commentaire
        ws[f"D{i}"] = source

        if fmt == "pourcentage":
            ws[f"B{i}"].number_format = "0.00"
        elif fmt == "multiple":
            ws[f"B{i}"].number_format = "0.00x"
        elif fmt == "jours":
            ws[f"B{i}"].number_format = "0.0"
        elif fmt == "nombre":
            ws[f"B{i}"].number_format = "0.00"
        else:
            ws[f"B{i}"].number_format = "0.00"

    # =========================
    # Finitions
    # =========================
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 48
    ws.column_dimensions["D"].width = 24

    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    ws.freeze_panes = "A5"

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True

    wb.save(nom_fichier)
    wb.close()

def generer_rapport_financier(ticker_symbol):
    
    print(f"--- Génération du rapport pour {ticker_symbol} ---")
    
    dossier_sortie = Path("rapports")
    dossier_sortie.mkdir(parents=True, exist_ok=True)

    ticker_nettoye = ticker_symbol.strip().upper()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    identifiant = uuid4().hex[:8]

    nom_fichier = dossier_sortie / f"Rapport_Financier_{ticker_nettoye}_{timestamp}_{identifiant}.xlsx"
    hypotheses = charger_hypotheses(nom_fichier)
    
    try:
        stock, is_stmt, bs_stmt, cf_stmt = recuperer_donnees_financieres(ticker_symbol)
        
        journal_controles = initialiser_journal_controles()

        verifier_qualite_donnees(
            is_stmt=is_stmt,
            bs_stmt=bs_stmt,
            cf_stmt=cf_stmt,
            journal=journal_controles
        )
        
        ratios = calculer_tous_les_ratios(
            is_stmt=is_stmt,
            bs_stmt=bs_stmt,
            cf_stmt=cf_stmt,
            journal=journal_controles
        )

        df_dcf, df_dcf_detail, df_dcf_synthese, df_fcff, donnees_football_field = calculer_dcf(
            stock=stock,
            ticker_symbol=ticker_symbol,
            is_stmt=is_stmt,
            bs_stmt=bs_stmt,
            cf_stmt=cf_stmt,
            hypotheses=hypotheses,
            journal=journal_controles
        )

        nom_image_temp = creer_football_field_plot(
            stock=stock,
            ticker_symbol=ticker_symbol,
            donnees_football_field=donnees_football_field
        )

        onglets_ratios = list(ratios.keys())

        df_controle_donnees = convertir_journal_en_dataframe(journal_controles)
            
        dataframes_excel = {
            "Compte de Résultat": {
                "df": is_stmt
            },
            "Bilan": {
                "df": bs_stmt
            },
            "Cash Flow": {
                "df": cf_stmt
            },
            "Valorisation DCF": {
                "df": df_dcf,
                "index": False
            },
            "DCF Détaillé": {
                "df": df_dcf_detail,
                "index": False
            },
            "Synthèse DCF": {
                "df": df_dcf_synthese,
                "index": False
            },
            "Contrôle Données": {
                "df": df_controle_donnees,
                "index": False
            },
            "FCFF Historique": {
                "df": df_fcff
            },
        }
                
        for nom_onglet, df in ratios.items():
            dataframes_excel[nom_onglet] = {
                "df": df
            }
                
        ecrire_ou_mettre_a_jour_excel(
            nom_fichier=nom_fichier,
            dataframes=dataframes_excel,
            onglets_ratios=onglets_ratios
        )

        appliquer_formules_excel_dcf(
            nom_fichier=nom_fichier,
            donnees_football_field=donnees_football_field
        )

        creer_onglet_sensibilite_dcf(
            nom_fichier=nom_fichier,
            donnees_football_field=donnees_football_field
        )
        
        creer_ou_mettre_a_jour_onglet_hypotheses(
            nom_fichier=nom_fichier,
            hypotheses=hypotheses
        )

        creer_onglet_dashboard(
            nom_fichier=nom_fichier,
            ticker_symbol=ticker_symbol,
            donnees_football_field=donnees_football_field
        )

        inserer_image_dans_excel(
            nom_fichier=nom_fichier,
            nom_feuille="Valorisation DCF",
            chemin_image=nom_image_temp,
            cellule="E2"
        )
        
        print(f"Le fichier '{nom_fichier}' a été mis à jour avec succès.\n")
        
    except PermissionError:
        print(
            f"Impossible de modifier le fichier '{nom_fichier}'. "
            "Ferme le fichier Excel puis relance le script."
        )
    
    except Exception as e:
        print(f"Une erreur est survenue pour {ticker_symbol} : {e}")
        import traceback
        traceback.print_exc()
        
    return nom_fichier

# --- UTILISATION ---
# Tu peux maintenant appeler la fonction pour n'importe quelle entreprise
if __name__ == "__main__":
    generer_rapport_financier("MC.PA")