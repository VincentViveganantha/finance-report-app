"""Ratios financiers : rentabilité, patrimoine, structure, rotation et équilibre.

Chaque fonction prend des états financiers au format yfinance (lignes = postes,
colonnes = exercices, du plus récent au plus ancien) et renvoie un DataFrame
dont les lignes sont les ratios et les colonnes les exercices.

Les anomalies (postes absents, libellés alternatifs, approximations) sont
consignées dans le journal de contrôle passé en argument.
"""

from __future__ import annotations

import numpy as np
import pandas as pd

from finance_report.controles import Journal, ajouter_controle
from finance_report.extraction import (
    calculer_moyenne_bilancielle,
    division_controlee,
    obtenir_ligne_controlee,
    obtenir_premiere_ligne_disponible,
)


def calculer_ratios_rentabilite(
    is_stmt: pd.DataFrame,
    bs_stmt: pd.DataFrame,
    cf_stmt: pd.DataFrame,
    journal: Journal | None = None,
) -> pd.DataFrame:
    """
    Calcule les ratios de rentabilité principaux avec une méthodologie
    plus robuste.

    Améliorations :
    - ROE calculé sur capitaux propres moyens ;
    - ROA calculé sur actif total moyen ;
    - divisions contrôlées ;
    - anomalies remontées dans l'onglet Contrôle Données.
    """

    resultat_net = obtenir_ligne_controlee(is_stmt, "Net Income", journal=journal, categorie="Compte de Résultat")

    chiffre_affaires = obtenir_ligne_controlee(
        is_stmt, "Total Revenue", journal=journal, categorie="Compte de Résultat"
    )

    capitaux_propres = obtenir_ligne_controlee(bs_stmt, "Stockholders Equity", journal=journal, categorie="Bilan")

    actif_total = obtenir_ligne_controlee(bs_stmt, "Total Assets", journal=journal, categorie="Bilan")

    free_cash_flow = obtenir_ligne_controlee(cf_stmt, "Free Cash Flow", journal=journal, categorie="Cash Flow")

    capitaux_propres_moyens = calculer_moyenne_bilancielle(
        capitaux_propres, journal=journal, element="ROE - Capitaux propres moyens"
    )

    actif_total_moyen = calculer_moyenne_bilancielle(actif_total, journal=journal, element="ROA - Actif total moyen")

    marge_nette = division_controlee(
        numerateur=resultat_net,
        denominateur=chiffre_affaires,
        journal=journal,
        categorie="Ratio de rentabilité",
        element="Marge nette",
        multiplicateur=100,
    )

    roe = division_controlee(
        numerateur=resultat_net,
        denominateur=capitaux_propres_moyens,
        journal=journal,
        categorie="Ratio de rentabilité",
        element="ROE",
        multiplicateur=100,
    )

    roa = division_controlee(
        numerateur=resultat_net,
        denominateur=actif_total_moyen,
        journal=journal,
        categorie="Ratio de rentabilité",
        element="ROA",
        multiplicateur=100,
    )

    conversion_cash = division_controlee(
        numerateur=free_cash_flow,
        denominateur=resultat_net,
        journal=journal,
        categorie="Ratio de rentabilité",
        element="Conversion cash",
        multiplicateur=100,
    )

    if (capitaux_propres_moyens <= 0).any() and journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Ratio de rentabilité",
            element="ROE",
            statut="Attention",
            message="Capitaux propres moyens négatifs ou nuls sur au moins une période.",
            impact="Le ROE peut devenir difficile à interpréter.",
        )

    if (resultat_net <= 0).any() and journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Ratio de rentabilité",
            element="Conversion cash",
            statut="Attention",
            message="Résultat net négatif ou nul sur au moins une période.",
            impact="Le ratio FCF / résultat net peut être peu interprétable.",
        )

    df_ratios = pd.DataFrame(
        {
            "Marge Nette (%)": marge_nette,
            "ROE moyen (%)": roe,
            "ROA moyen (%)": roa,
            "Conversion Cash (%)": conversion_cash,
        }
    ).T

    return df_ratios


def calculer_ratios_patrimoine(bs_stmt: pd.DataFrame, journal: Journal | None = None) -> pd.DataFrame:
    """
    Calcule les ratios de patrimoine RS1 à RS7 avec une logique robuste.

    Améliorations :
    - lignes financières récupérées avec contrôle ;
    - prise en charge de plusieurs libellés yfinance ;
    - conservation des NaN lorsque la donnée n'est pas fiable ;
    - documentation des approximations dans Contrôle Données.
    """

    actif_total = obtenir_ligne_controlee(bs_stmt, "Total Assets", journal=journal, categorie="Bilan")

    # RS1 : Immobilisations corporelles nettes / Actif total
    net_ppe = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=["Net PPE", "Property Plant Equipment", "Gross PPE"],
        journal=journal,
        categorie="Bilan",
        element="Immobilisations corporelles",
    )[0]

    rs1 = division_controlee(
        numerateur=net_ppe,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS1 - Immobilisations corporelles / actif total",
        multiplicateur=100,
    )

    # RS2 : Immobilisations financières / Actif total
    immo_fi = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Long Term Investments",
            "Investments And Advances",
            "Investmentin Financial Assets",
            "Other Investments",
        ],
        journal=journal,
        categorie="Bilan",
        element="Immobilisations financières",
    )[0]

    rs2 = division_controlee(
        numerateur=immo_fi,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS2 - Immobilisations financières / actif total",
        multiplicateur=100,
    )

    # RS3 : Stocks / Actif total
    stocks = obtenir_premiere_ligne_disponible(
        df=bs_stmt, noms_lignes=["Inventory", "Inventories"], journal=journal, categorie="Bilan", element="Stocks"
    )[0]

    rs3 = division_controlee(
        numerateur=stocks,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS3 - Stocks / actif total",
        multiplicateur=100,
    )

    # RS4 : Créances clients / Actif total
    creances = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=["Accounts Receivable", "Receivables", "Accounts Receivable Net", "Net Receivables"],
        journal=journal,
        categorie="Bilan",
        element="Créances clients",
    )[0]

    rs4 = division_controlee(
        numerateur=creances,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS4 - Créances clients / actif total",
        multiplicateur=100,
    )

    # RS5 : Disponibilités / Actif total
    disponibilites = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Cash And Cash Equivalents",
            "Cash Cash Equivalents And Short Term Investments",
            "Cash And Short Term Investments",
        ],
        journal=journal,
        categorie="Bilan",
        element="Disponibilités",
    )[0]

    rs5 = division_controlee(
        numerateur=disponibilites,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS5 - Disponibilités / actif total",
        multiplicateur=100,
    )

    # RS6 : Capitaux permanents / Actif total
    capitaux_propres = obtenir_ligne_controlee(bs_stmt, "Stockholders Equity", journal=journal, categorie="Bilan")

    dette_lt = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Long Term Debt",
            "Long Term Debt And Capital Lease Obligation",
            "Long Term Debt And Finance Lease Obligation",
            "Long Term Debt Non Current",
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette long terme",
    )[0]

    capitaux_permanents = capitaux_propres + dette_lt

    rs6 = division_controlee(
        numerateur=capitaux_permanents,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS6 - Capitaux permanents / actif total",
        multiplicateur=100,
    )

    # RS7 : Dette court terme / Actif total
    dette_ct = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Current Debt",
            "Current Debt And Capital Lease Obligation",
            "Current Debt And Finance Lease Obligation",
            "Short Term Debt",
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette court terme",
    )[0]

    rs7 = division_controlee(
        numerateur=dette_ct,
        denominateur=actif_total,
        journal=journal,
        categorie="Ratio de patrimoine",
        element="RS7 - Dette court terme / actif total",
        multiplicateur=100,
    )

    df_patrimoine = pd.DataFrame(
        {
            "RS1 - Immo Corporelles / Actif Total (%)": rs1,
            "RS2 - Immo Financières / Actif Total (%)": rs2,
            "RS3 - Stocks / Actif Total (%)": rs3,
            "RS4 - Créances Clients / Actif Total (%)": rs4,
            "RS5 - Disponibilités / Actif Total (%)": rs5,
            "RS6 - Capitaux Permanents / Actif Total (%)": rs6,
            "RS7 - Dette CT / Actif Total (%)": rs7,
        }
    ).T

    return df_patrimoine


def calculer_ratios_structure(
    is_stmt: pd.DataFrame,
    bs_stmt: pd.DataFrame,
    cf_stmt: pd.DataFrame,
    journal: Journal | None = None,
) -> pd.DataFrame:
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

    fonds_propres = obtenir_ligne_controlee(bs_stmt, "Stockholders Equity", journal=journal, categorie="Bilan")

    actif_total = obtenir_ligne_controlee(bs_stmt, "Total Assets", journal=journal, categorie="Bilan")

    dette_lt = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Long Term Debt",
            "Long Term Debt And Capital Lease Obligation",
            "Long Term Debt And Finance Lease Obligation",
            "Long Term Debt Non Current",
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette long terme",
    )[0]

    dette_totale = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Total Debt",
            "Total Debt And Capital Lease Obligation",
            "Total Debt And Finance Lease Obligation",
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette totale",
    )[0]

    dette_ct = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=[
            "Current Debt",
            "Current Debt And Capital Lease Obligation",
            "Current Debt And Finance Lease Obligation",
        ],
        journal=journal,
        categorie="Bilan",
        element="Dette court terme",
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
                impact="Les ratios sur actifs tangibles peuvent être approximatifs.",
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
                impact="Les ratios sur actifs tangibles ne sont pas calculables de manière fiable.",
            )

    actif_tangible = actif_total - intangibles
    fonds_propres_tangibles = fonds_propres - intangibles

    caf = obtenir_premiere_ligne_disponible(
        df=cf_stmt,
        noms_lignes=["Operating Cash Flow", "Total Cash From Operating Activities"],
        journal=journal,
        categorie="Cash Flow",
        element="CAF proxy - Operating Cash Flow",
    )[0]

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="CAF",
            statut="Attention",
            message="La CAF est approximée par l'Operating Cash Flow.",
            impact="RS16 est une approximation, pas une CAF comptable stricte.",
        )

    ebe = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=["EBITDA", "Normalized EBITDA"],
        journal=journal,
        categorie="Compte de Résultat",
        element="EBE proxy - EBITDA",
    )[0]

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="EBE",
            statut="Attention",
            message="L'EBE est approximé par l'EBITDA disponible dans yfinance.",
            impact="RS17 et RS18 sont des approximations.",
        )

    ebit = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=["EBIT", "Operating Income", "Pretax Income"],
        journal=journal,
        categorie="Compte de Résultat",
        element="EBIT pour couverture des intérêts",
    )[0]

    interets = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=["Interest Expense", "Interest Expense Non Operating"],
        journal=journal,
        categorie="Compte de Résultat",
        element="Frais financiers",
    )[0].abs()

    capitaux_perm = fonds_propres + dette_lt

    # RS8 : Fonds propres / Total bilan
    rs8 = division_controlee(
        numerateur=fonds_propres,
        denominateur=actif_total,
        journal=journal,
        categorie="Structure financière",
        element="RS8 - Solvabilité globale",
        multiplicateur=100,
    )

    # RS9 : Fonds propres / Capitaux permanents
    rs9 = division_controlee(
        numerateur=fonds_propres,
        denominateur=capitaux_perm,
        journal=journal,
        categorie="Structure financière",
        element="RS9 - Autonomie financière",
        multiplicateur=100,
    )

    # RS10 : Dette LT / Capitaux permanents
    rs10 = division_controlee(
        numerateur=dette_lt,
        denominateur=capitaux_perm,
        journal=journal,
        categorie="Structure financière",
        element="RS10 - Dépendance dette LT",
        multiplicateur=100,
    )

    # RS11 : Capitaux permanents / Dette LT
    rs11 = division_controlee(
        numerateur=capitaux_perm,
        denominateur=dette_lt,
        journal=journal,
        categorie="Structure financière",
        element="RS11 - Couverture dette LT par capitaux permanents",
        multiplicateur=1,
    )

    # RS12 : Dette totale / Total bilan
    rs12 = division_controlee(
        numerateur=dette_totale,
        denominateur=actif_total,
        journal=journal,
        categorie="Structure financière",
        element="RS12 - Endettement global",
        multiplicateur=100,
    )

    # RS13 : Dette LT / Fonds propres
    rs13 = division_controlee(
        numerateur=dette_lt,
        denominateur=fonds_propres,
        journal=journal,
        categorie="Structure financière",
        element="RS13 - Gearing LT",
        multiplicateur=100,
    )

    # RS14 : Dette totale / Fonds propres tangibles
    rs14 = division_controlee(
        numerateur=dette_totale,
        denominateur=fonds_propres_tangibles,
        journal=journal,
        categorie="Structure financière",
        element="RS14 - Dette / fonds propres tangibles",
        multiplicateur=100,
    )

    # RS15 : Dette totale / Actif tangible
    rs15 = division_controlee(
        numerateur=dette_totale,
        denominateur=actif_tangible,
        journal=journal,
        categorie="Structure financière",
        element="RS15 - Dette / actif tangible",
        multiplicateur=100,
    )

    # RS16 : Dette LT / CAF
    # Méthodologiquement, ce ratio s'interprète plutôt en années de remboursement.
    rs16 = division_controlee(
        numerateur=dette_lt,
        denominateur=caf,
        journal=journal,
        categorie="Structure financière",
        element="RS16 - Dette LT / CAF",
        multiplicateur=1,
    )

    # RS17 : EBITDA / Dette court terme
    rs17 = division_controlee(
        numerateur=ebe,
        denominateur=dette_ct,
        journal=journal,
        categorie="Structure financière",
        element="RS17 - Couverture dette CT",
        multiplicateur=100,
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
            impact="RS18 doit être interprété avec prudence.",
        )

    # RS19 : EBIT / Frais financiers
    rs19 = division_controlee(
        numerateur=ebit,
        denominateur=interets,
        journal=journal,
        categorie="Structure financière",
        element="RS19 - Couverture des intérêts",
        multiplicateur=1,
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
            impact="RS20 est laissé vide plutôt que calculé artificiellement.",
        )

    df_structure = pd.DataFrame(
        {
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
            "RS20 - Leasing / Données indisponibles": rs20,
        }
    ).T

    return df_structure


def calculer_ratios_rotation(
    is_stmt: pd.DataFrame, bs_stmt: pd.DataFrame, journal: Journal | None = None
) -> pd.DataFrame:
    """
    Calcule les ratios de rotation RAA avec une méthodologie améliorée.

    Améliorations :
    - RAA1 : rotation des stocks calculée avec stock moyen ;
    - RAA2 : rotation des approvisionnements conservée comme proxy du coût des ventes ;
    - RAA3 : délai de rotation des stocks exprimé en jours ;
    - RAA4 et RAA5 : créances conservées pour l'instant dans leur logique actuelle ;
    - RAA8, RAA9, RAA10 : rotations globales conservées.
    """

    ca = obtenir_ligne_controlee(is_stmt, "Total Revenue", journal=journal, categorie="Compte de Résultat")

    cmv = obtenir_ligne_controlee(is_stmt, "Cost Of Revenue", journal=journal, categorie="Compte de Résultat")

    stocks = obtenir_ligne_controlee(bs_stmt, "Inventory", journal=journal, categorie="Bilan")

    creances = obtenir_ligne_controlee(bs_stmt, "Accounts Receivable", journal=journal, categorie="Bilan")

    actif_total = obtenir_ligne_controlee(bs_stmt, "Total Assets", journal=journal, categorie="Bilan")

    fonds_propres = obtenir_ligne_controlee(bs_stmt, "Stockholders Equity", journal=journal, categorie="Bilan")

    # Stock moyen
    stock_moyen = calculer_moyenne_bilancielle(stocks, journal=journal, element="RAA1 / RAA3 - Stock moyen")

    creances_moyennes = calculer_moyenne_bilancielle(
        creances, journal=journal, element="RAA4 / RAA5 - Créances clients moyennes"
    )

    actif_total_moyen = calculer_moyenne_bilancielle(actif_total, journal=journal, element="RAA8 - Actif total moyen")

    fonds_propres_moyens = calculer_moyenne_bilancielle(
        fonds_propres, journal=journal, element="RAA9 - Fonds propres moyens"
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
                impact="Le ratio de rotation des actifs tangibles peut être approximatif.",
            )

    actif_tangible = actif_total - incorporels

    actif_tangible_moyen = calculer_moyenne_bilancielle(
        actif_tangible, journal=journal, element="RAA10 - Actifs tangibles moyens"
    )

    # RAA1 : Coût des ventes / Stock moyen
    raa1 = division_controlee(
        numerateur=cmv,
        denominateur=stock_moyen,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA1 - Rotation des stocks",
        multiplicateur=1,
    )

    # RAA2 : Approvisionnements / Stock moyen
    # Proxy : on conserve le coût des ventes comme approximation des approvisionnements.
    raa2 = division_controlee(
        numerateur=cmv,
        denominateur=stock_moyen,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA2 - Rotation approvisionnements proxy",
        multiplicateur=1,
    )

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="Méthodologie",
            element="RAA2",
            statut="Attention",
            message="Les approvisionnements ne sont pas disponibles dans yfinance ; le coût des ventes est utilisé comme proxy.",
            impact="Le ratio RAA2 est une approximation.",
        )

    # RAA3 : Délai de rotation des stocks en jours
    raa3 = division_controlee(
        numerateur=stock_moyen,
        denominateur=cmv,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA3 - Délai de rotation des stocks",
        multiplicateur=365,
    )

    # RAA4 : CA / Créances clients
    raa4 = division_controlee(
        numerateur=ca,
        denominateur=creances_moyennes,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA4 - Rotation créances",
        multiplicateur=1,
    )

    # RAA5 : Délai de recouvrement simplifié
    raa5 = division_controlee(
        numerateur=creances_moyennes,
        denominateur=ca,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA5 - Délai recouvrement",
        multiplicateur=365,
    )

    # RAA8 : CA / Actif total
    raa8 = division_controlee(
        numerateur=ca,
        denominateur=actif_total_moyen,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA8 - Rotation actif total moyen",
        multiplicateur=1,
    )

    # RAA9 : CA / Fonds propres
    raa9 = division_controlee(
        numerateur=ca,
        denominateur=fonds_propres_moyens,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA9 - Rotation fonds propres moyens",
        multiplicateur=1,
    )

    # RAA10 : CA / Actifs tangibles
    raa10 = division_controlee(
        numerateur=ca,
        denominateur=actif_tangible_moyen,
        journal=journal,
        categorie="Ratio de rotation",
        element="RAA10 - Rotation actifs tangibles moyens",
        multiplicateur=1,
    )

    df_rotation = pd.DataFrame(
        {
            "RAA1 - Rotation Stocks (x)": raa1,
            "RAA2 - Rotation Approvisionnements Proxy (x)": raa2,
            "RAA3 - Délai Stocks (jours)": raa3,
            "RAA4 - Rotation Créances (x)": raa4,
            "RAA5 - Délai Recouvrement (jours)": raa5,
            "RAA8 - Rotation Actif Total Moyen (x)": raa8,
            "RAA9 - Rotation Fonds Propres Moyens (x)": raa9,
            "RAA10 - Rotation Actifs Tangibles Moyens (x)": raa10,
        }
    ).T

    return df_rotation


def calculer_ratios_equilibre(bs_stmt: pd.DataFrame, journal: Journal | None = None) -> pd.DataFrame:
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
    actifs_immobilises, _ligne_actifs_immobilises = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=["Total Non Current Assets", "Net PPE"],
        journal=journal,
        categorie="Bilan",
        element="Actifs immobilisés",
    )

    actif_circulant = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=["Total Current Assets", "Current Assets"],
        journal=journal,
        categorie="Bilan",
        element="Actif circulant",
    )[0]

    passif_circulant = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=["Total Current Liabilities", "Current Liabilities"],
        journal=journal,
        categorie="Bilan",
        element="Passif circulant",
    )[0]

    stocks = obtenir_ligne_controlee(bs_stmt, "Inventory", journal=journal, categorie="Bilan", valeur_defaut=np.nan)

    cash = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=["Cash And Cash Equivalents", "Cash Cash Equivalents And Short Term Investments"],
        journal=journal,
        categorie="Bilan",
        element="Trésorerie",
    )[0]

    equity = obtenir_ligne_controlee(bs_stmt, "Stockholders Equity", journal=journal, categorie="Bilan")

    dette_lt = obtenir_ligne_controlee(
        bs_stmt, "Long Term Debt", journal=journal, categorie="Bilan", valeur_defaut=np.nan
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
            impact="RE1 peut être incomplet.",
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
            impact="RE4 peut être non calculable ou approximatif.",
        )

    # RE1 : Capitaux permanents / Actifs immobilisés
    re1 = division_controlee(
        numerateur=capitaux_perm,
        denominateur=actifs_immobilises,
        journal=journal,
        categorie="Ratio d'équilibre",
        element="RE1 - Couverture des emplois stables",
        multiplicateur=100,
    )

    # RE2 : Capitaux propres / Actifs immobilisés
    re2 = division_controlee(
        numerateur=equity,
        denominateur=actifs_immobilises,
        journal=journal,
        categorie="Ratio d'équilibre",
        element="RE2 - Couverture FP / immobilisations",
        multiplicateur=100,
    )

    # RE3 : Actif circulant / Passif circulant
    re3 = division_controlee(
        numerateur=actif_circulant,
        denominateur=passif_circulant,
        journal=journal,
        categorie="Ratio de liquidité",
        element="RE3 - Liquidité générale",
        multiplicateur=100,
    )

    # RE4 : Actif circulant hors stocks / Passif circulant
    re4 = division_controlee(
        numerateur=actifs_rapides,
        denominateur=passif_circulant,
        journal=journal,
        categorie="Ratio de liquidité",
        element="RE4 - Liquidité réduite",
        multiplicateur=100,
    )

    # RE5 : Trésorerie / Passif circulant
    re5 = division_controlee(
        numerateur=cash,
        denominateur=passif_circulant,
        journal=journal,
        categorie="Ratio de liquidité",
        element="RE5 - Liquidité immédiate",
        multiplicateur=100,
    )

    df_equilibre = pd.DataFrame(
        {
            "RE1 - Couverture Emplois Stables (%)": re1,
            "RE2 - Couverture FP / Immo (%)": re2,
            "RE3 - Liquidité Générale (%)": re3,
            "RE4 - Liquidité Réduite (%)": re4,
            "RE5 - Liquidité Immédiate (%)": re5,
        }
    ).T

    return df_equilibre


def calculer_tous_les_ratios(
    is_stmt: pd.DataFrame,
    bs_stmt: pd.DataFrame,
    cf_stmt: pd.DataFrame,
    journal: Journal | None = None,
) -> dict[str, pd.DataFrame]:
    """
    Calcule l'ensemble des ratios financiers du rapport.
    Retourne un dictionnaire de DataFrames.
    """

    df_ratios = calculer_ratios_rentabilite(is_stmt=is_stmt, bs_stmt=bs_stmt, cf_stmt=cf_stmt, journal=journal)

    df_patrimoine = calculer_ratios_patrimoine(bs_stmt=bs_stmt, journal=journal)

    df_structure = calculer_ratios_structure(is_stmt=is_stmt, bs_stmt=bs_stmt, cf_stmt=cf_stmt, journal=journal)

    df_rotation = calculer_ratios_rotation(is_stmt=is_stmt, bs_stmt=bs_stmt, journal=journal)

    df_equilibre = calculer_ratios_equilibre(bs_stmt=bs_stmt, journal=journal)

    return {
        "Analyse Ratios": df_ratios,
        "Ratios de Patrimoine": df_patrimoine,
        "Structure Financière": df_structure,
        "Ratios de Rotation": df_rotation,
        "Ratios Equilibre": df_equilibre,
    }
