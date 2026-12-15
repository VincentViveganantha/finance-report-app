"""Génération automatisée de rapports d'analyse financière (ratios, FCFF, DCF, Excel)."""

from finance_report.erreurs import (
    DonneesIndisponiblesError,
    RapportFinancierError,
    TickerInvalideError,
)
from finance_report.hypotheses import (
    HYPOTHESES_DCF_DEFAUT,
    HYPOTHESES_DCF_META,
    lire_hypotheses_excel,
    normaliser_hypotheses,
)
from finance_report.rapport import Analyse, Rapport, analyser, exporter_excel, generer_rapport

__version__ = "2.0.0"

__all__ = [
    "HYPOTHESES_DCF_DEFAUT",
    "HYPOTHESES_DCF_META",
    "Analyse",
    "DonneesIndisponiblesError",
    "Rapport",
    "RapportFinancierError",
    "TickerInvalideError",
    "analyser",
    "exporter_excel",
    "generer_rapport",
    "lire_hypotheses_excel",
    "normaliser_hypotheses",
]
