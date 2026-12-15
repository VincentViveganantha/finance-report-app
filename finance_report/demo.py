"""Société fictive « DEMO » au format yfinance.

Sert de mode démonstration hors ligne dans l'application (ticker ``DEMO``) et
de jeu de données de référence pour les tests. Les montants sont simples (en
millions) pour que les ratios attendus puissent être recalculés à la main.
"""

from __future__ import annotations

import pandas as pd

from finance_report.donnees import (
    DonneesSociete,
    EtatsFinanciers,
    construire_donnees_marche,
)

TICKER_DEMO = "DEMO"

M = 1_000_000

PERIODES = pd.to_datetime(["2024-12-31", "2023-12-31", "2022-12-31", "2021-12-31"])


def _etat(lignes: dict[str, list[float]]) -> pd.DataFrame:
    """Construit un état financier : lignes = postes, colonnes = périodes (récente d'abord)."""
    return pd.DataFrame(
        {nom: [v * M for v in valeurs] for nom, valeurs in lignes.items()},
        index=PERIODES,
    ).T


def compte_de_resultat() -> pd.DataFrame:
    return _etat(
        {
            "Total Revenue": [1000, 900, 820, 750],
            "Cost Of Revenue": [600, 550, 500, 460],
            "EBITDA": [260, 235, 210, 185],
            "EBIT": [200, 180, 160, 140],
            "Operating Income": [200, 180, 160, 140],
            "Interest Expense": [10, 11, 12, 12],
            "Pretax Income": [190, 169, 148, 128],
            "Tax Provision": [47.5, 42.25, 37, 32],
            "Net Income": [142.5, 126.75, 111, 96],
        }
    )


def bilan() -> pd.DataFrame:
    return _etat(
        {
            "Total Assets": [2000, 1900, 1800, 1700],
            "Stockholders Equity": [900, 850, 800, 750],
            "Total Debt": [500, 520, 540, 560],
            "Long Term Debt": [400, 420, 440, 460],
            "Current Debt": [100, 100, 100, 100],
            "Net Debt": [350, 380, 410, 440],
            "Cash And Cash Equivalents": [150, 140, 130, 120],
            "Inventory": [120, 110, 100, 95],
            "Accounts Receivable": [150, 140, 130, 120],
            "Accounts Payable": [100, 95, 90, 85],
            "Net PPE": [700, 680, 660, 640],
            "Long Term Investments": [50, 50, 50, 50],
            "Goodwill And Other Intangible Assets": [300, 300, 300, 300],
            "Total Non Current Assets": [1300, 1250, 1200, 1150],
            "Current Assets": [700, 650, 600, 550],
            "Current Liabilities": [400, 380, 360, 340],
        }
    )


def flux_de_tresorerie() -> pd.DataFrame:
    return _etat(
        {
            "Operating Cash Flow": [230, 210, 190, 170],
            "Depreciation And Amortization": [60, 55, 50, 45],
            "Capital Expenditure": [-80, -75, -70, -65],
            "Free Cash Flow": [150, 135, 120, 105],
            "Cash Dividends Paid": [-50, -45, -40, -35],
        }
    )


INFO: dict[str, object] = {
    "shortName": "Société Démo SA",
    "longName": "Société Démo SA",
    "currency": "USD",
    "financialCurrency": "USD",
    "beta": 1.1,
    "marketCap": 1_500 * M,
    "sharesOutstanding": 100 * M,
    "currentPrice": 15.0,
    "targetLowPrice": 12.0,
    "targetHighPrice": 21.0,
    "fiftyTwoWeekLow": 13.0,
    "fiftyTwoWeekHigh": 19.0,
    "sector": "Industrials",
}

CROISSANCE_CONSENSUS_LT = 0.06


def charger_donnees_demo(ticker: str = TICKER_DEMO) -> DonneesSociete:
    """Données complètes de la société fictive (aucun accès réseau)."""
    marche = construire_donnees_marche(
        ticker,
        INFO,
        croissance_consensus=CROISSANCE_CONSENSUS_LT,
        taux_sans_risque_us=0.042,
    )
    etats = EtatsFinanciers(compte_de_resultat(), bilan(), flux_de_tresorerie())
    return DonneesSociete(etats=etats, marche=marche)
