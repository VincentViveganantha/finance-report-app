"""Orchestration : données → contrôles → ratios → DCF → graphique → Excel."""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import pandas as pd

from finance_report.controles import (
    Journal,
    ajouter_controle,
    initialiser_journal_controles,
    verifier_qualite_donnees,
)
from finance_report.dcf import ResultatDCF, calculer_dcf, fourchettes_football_field
from finance_report.demo import TICKER_DEMO, charger_donnees_demo
from finance_report.donnees import (
    DonneesSociete,
    FournisseurDonnees,
    charger_donnees_yfinance,
    normaliser_ticker,
)
from finance_report.excel import construire_classeur
from finance_report.graphiques import creer_football_field, figure_en_png
from finance_report.hypotheses import Hypotheses, normaliser_hypotheses
from finance_report.ratios import calculer_tous_les_ratios

logger = logging.getLogger(__name__)

DOSSIER_RAPPORTS = Path("rapports")


def charger_donnees(ticker: str) -> DonneesSociete:
    """Fournisseur par défaut : Yahoo Finance, ou la société fictive pour « DEMO »."""
    ticker = normaliser_ticker(ticker)
    if ticker == TICKER_DEMO:
        return charger_donnees_demo()
    return charger_donnees_yfinance(ticker)


@dataclass(frozen=True)
class Analyse:
    """Résultat complet d'une analyse, avant export Excel."""

    donnees: DonneesSociete
    ratios: dict[str, pd.DataFrame]
    dcf: ResultatDCF
    journal: Journal
    fourchettes: dict[str, tuple[float, float]]

    @property
    def ticker(self) -> str:
        return self.donnees.marche.ticker


@dataclass(frozen=True)
class Rapport:
    analyse: Analyse
    nom_fichier: str
    contenu: bytes
    chemin: Path | None = None


def analyser(donnees: DonneesSociete, hypotheses: Hypotheses | None = None) -> Analyse:
    """Calcule contrôles, ratios et DCF à partir de données déjà chargées."""
    hypotheses = normaliser_hypotheses(hypotheses)
    etats = donnees.etats
    journal = initialiser_journal_controles()

    verifier_qualite_donnees(etats.compte_resultat, etats.bilan, etats.flux_tresorerie, journal)
    for avertissement in donnees.marche.avertissements:
        ajouter_controle(journal, "Marché", "Données de marché", "Attention", avertissement)

    ratios = calculer_tous_les_ratios(etats.compte_resultat, etats.bilan, etats.flux_tresorerie, journal=journal)
    dcf = calculer_dcf(etats, donnees.marche, hypotheses, journal=journal)
    fourchettes = fourchettes_football_field(dcf.parametres, donnees.marche)
    return Analyse(donnees=donnees, ratios=ratios, dcf=dcf, journal=journal, fourchettes=fourchettes)


def football_field_png(analyse: Analyse) -> bytes | None:
    p, marche = analyse.dcf.parametres, analyse.donnees.marche
    figure = creer_football_field(
        analyse.fourchettes,
        titre=f"Football field - {marche.ticker}",
        prix_actuel=p.prix_actuel,
        prix_cible=p.prix_cible,
        devise=marche.devise,
    )
    return figure_en_png(figure) if figure is not None else None


def nom_fichier_rapport(ticker: str, horodatage: datetime | None = None) -> str:
    horodatage = horodatage or datetime.now()
    ticker_fichier = re.sub(r"[^A-Z0-9.\-]", "_", ticker.upper())
    return f"Rapport_Financier_{ticker_fichier}_{horodatage:%Y%m%d_%H%M%S}.xlsx"


def exporter_excel(analyse: Analyse, dossier_sortie: Path | None = None) -> Rapport:
    """Construit le classeur ; l'enregistre dans ``dossier_sortie`` si fourni."""
    contenu = construire_classeur(
        analyse.donnees, analyse.ratios, analyse.dcf, analyse.journal, football_field_png(analyse)
    )
    nom = nom_fichier_rapport(analyse.ticker)
    chemin = None
    if dossier_sortie is not None:
        dossier_sortie.mkdir(parents=True, exist_ok=True)
        chemin = dossier_sortie / nom
        chemin.write_bytes(contenu)
        logger.info("Rapport enregistré : %s", chemin)
    return Rapport(analyse=analyse, nom_fichier=nom, contenu=contenu, chemin=chemin)


def generer_rapport(
    ticker: str,
    hypotheses: Hypotheses | None = None,
    *,
    dossier_sortie: Path | None = DOSSIER_RAPPORTS,
    fournisseur: FournisseurDonnees = charger_donnees,
) -> Rapport:
    """Point d'entrée principal : génère le rapport financier d'un ticker.

    Les erreurs ne sont pas masquées : un ticker invalide lève
    :class:`~finance_report.erreurs.TickerInvalideError`, des données absentes
    :class:`~finance_report.erreurs.DonneesIndisponiblesError` ; un problème
    d'écriture remonte en ``OSError`` (``PermissionError`` si le fichier est
    ouvert dans Excel).
    """
    ticker = normaliser_ticker(ticker)
    logger.info("Génération du rapport pour %s", ticker)
    analyse = analyser(fournisseur(ticker), hypotheses)
    return exporter_excel(analyse, dossier_sortie)
