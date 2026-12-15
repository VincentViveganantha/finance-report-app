"""Récupération des données financières et de marché.

Ce module est le seul à dépendre de yfinance. Il renvoie des objets simples
(:class:`DonneesSociete`) que le reste du code consomme sans accès réseau :
les calculs sont ainsi testables avec des données fictives, et les données
peuvent être mises en cache par l'application.
"""

from __future__ import annotations

import logging
import math
import re
from collections.abc import Callable, Mapping
from dataclasses import dataclass, field
from typing import Any

import pandas as pd

from finance_report.erreurs import DonneesIndisponiblesError, TickerInvalideError

logger = logging.getLogger(__name__)

_FORMAT_TICKER = re.compile(r"^[A-Z0-9^][A-Z0-9.\-=^]{0,19}$")


@dataclass(frozen=True)
class EtatsFinanciers:
    """États financiers annuels au format yfinance (colonnes : récent → ancien)."""

    compte_resultat: pd.DataFrame
    bilan: pd.DataFrame
    flux_tresorerie: pd.DataFrame


@dataclass(frozen=True)
class DonneesMarche:
    """Informations de marché utilisées par la valorisation."""

    ticker: str
    nom: str | None = None
    secteur: str | None = None
    devise: str | None = None
    devise_etats: str | None = None
    taux_change: float = 1.0
    """Nombre d'unités de la devise de cotation pour une unité de la devise des états."""
    beta: float | None = None
    capitalisation: float | None = None
    nb_actions: float | None = None
    prix: float | None = None
    objectif_bas: float | None = None
    objectif_haut: float | None = None
    plus_bas_52s: float | None = None
    plus_haut_52s: float | None = None
    croissance_consensus: float | None = None
    taux_sans_risque_us: float | None = None
    avertissements: tuple[str, ...] = field(default_factory=tuple)


@dataclass(frozen=True)
class DonneesSociete:
    etats: EtatsFinanciers
    marche: DonneesMarche


FournisseurDonnees = Callable[[str], DonneesSociete]


def normaliser_ticker(ticker: str | None) -> str:
    """Nettoie un ticker saisi par l'utilisateur et vérifie son format."""
    ticker_nettoye = (ticker or "").strip().upper()
    if not ticker_nettoye:
        raise TickerInvalideError("Veuillez sélectionner ou saisir un ticker Yahoo Finance.")
    if not _FORMAT_TICKER.match(ticker_nettoye):
        raise TickerInvalideError(
            f"« {ticker_nettoye} » n'est pas un ticker Yahoo Finance valide (exemples : MC.PA, AAPL, SIE.DE)."
        )
    return ticker_nettoye


def nombre_ou_none(valeur: Any) -> float | None:
    """Convertit une valeur yfinance en float fini, ou ``None``."""
    try:
        nombre = float(valeur)
    except (TypeError, ValueError):
        return None
    return nombre if math.isfinite(nombre) else None


def nombre_positif_ou_none(valeur: Any) -> float | None:
    nombre = nombre_ou_none(valeur)
    return nombre if nombre is not None and nombre > 0 else None


def extraire_croissance_consensus(growth_estimates: pd.DataFrame | None) -> float | None:
    """Croissance long terme du consensus à partir de ``Ticker.growth_estimates``.

    Gère le format actuel de yfinance (ligne ``LTG``, colonne ``stockTrend``)
    et l'ancien format (ligne ``Stock``, colonne ``Next 5 Years (per annum)``).
    """
    if growth_estimates is None or growth_estimates.empty:
        return None

    candidats = [("LTG", "stockTrend"), ("Stock", "Next 5 Years (per annum)")]
    for ligne, colonne in candidats:
        if ligne in growth_estimates.index and colonne in growth_estimates.columns:
            valeur = growth_estimates.loc[ligne, colonne]
            if isinstance(valeur, str):
                valeur = valeur.strip().rstrip("%")
                nombre = nombre_ou_none(valeur.replace(",", "."))
                return nombre / 100 if nombre is not None else None
            return nombre_ou_none(valeur)
    return None


def facteur_devise(devise_etats: str | None, devise: str | None) -> tuple[float, str | None]:
    """Facteur entre devise des états et devise de cotation hors taux de change.

    Gère le cas des cotations en pence (« GBp ») ou en cents (« ZAc », « ILA »).
    Retourne ``(facteur, devise_de_base_de_cotation)``.
    """
    sous_unites = {"GBp": ("GBP", 100.0), "GBX": ("GBP", 100.0), "ZAc": ("ZAR", 100.0), "ILA": ("ILS", 100.0)}
    if devise in sous_unites:
        base, facteur = sous_unites[devise]
        return facteur, base
    return 1.0, devise


def construire_donnees_marche(
    ticker: str,
    info: Mapping[str, Any],
    croissance_consensus: float | None = None,
    taux_sans_risque_us: float | None = None,
    taux_change_brut: Callable[[str, str], float | None] | None = None,
) -> DonneesMarche:
    """Assemble les données de marché à partir du dictionnaire ``Ticker.info``."""
    avertissements: list[str] = []
    devise = info.get("currency")
    devise_etats = info.get("financialCurrency") or devise

    facteur, devise_base = facteur_devise(devise_etats, devise)
    taux_change = facteur
    if devise_etats and devise_base and devise_etats != devise_base:
        taux = taux_change_brut(devise_etats, devise_base) if taux_change_brut else None
        if taux:
            taux_change = facteur * taux
        else:
            avertissements.append(
                f"Les états financiers sont en {devise_etats} et le titre cote en {devise} : "
                "taux de change indisponible, le prix cible n'est pas converti."
            )

    prix = nombre_positif_ou_none(info.get("currentPrice")) or nombre_positif_ou_none(info.get("regularMarketPrice"))

    return DonneesMarche(
        ticker=ticker,
        nom=info.get("longName") or info.get("shortName"),
        secteur=info.get("sector"),
        devise=devise,
        devise_etats=devise_etats,
        taux_change=taux_change,
        beta=nombre_ou_none(info.get("beta")),
        capitalisation=nombre_positif_ou_none(info.get("marketCap")),
        nb_actions=nombre_positif_ou_none(info.get("sharesOutstanding"))
        or nombre_positif_ou_none(info.get("impliedSharesOutstanding")),
        prix=prix,
        objectif_bas=nombre_positif_ou_none(info.get("targetLowPrice")),
        objectif_haut=nombre_positif_ou_none(info.get("targetHighPrice")),
        plus_bas_52s=nombre_positif_ou_none(info.get("fiftyTwoWeekLow")),
        plus_haut_52s=nombre_positif_ou_none(info.get("fiftyTwoWeekHigh")),
        croissance_consensus=croissance_consensus,
        taux_sans_risque_us=taux_sans_risque_us,
        avertissements=tuple(avertissements),
    )


def _dernier_cours(symbole: str) -> float | None:
    import yfinance as yf

    try:
        historique = yf.Ticker(symbole).history(period="5d")
        return nombre_positif_ou_none(historique["Close"].dropna().iloc[-1])
    except Exception:
        logger.warning("Cours indisponible pour %s", symbole, exc_info=True)
        return None


def _taux_change_yfinance(devise_source: str, devise_cible: str) -> float | None:
    return _dernier_cours(f"{devise_source}{devise_cible}=X")


def charger_donnees_yfinance(ticker: str) -> DonneesSociete:
    """Récupère états financiers et données de marché depuis Yahoo Finance.

    Lève :class:`DonneesIndisponiblesError` si les trois états financiers ne
    sont pas disponibles (ticker inconnu, société non couverte, Yahoo Finance
    inaccessible…).
    """
    import yfinance as yf

    ticker = normaliser_ticker(ticker)
    action = yf.Ticker(ticker)

    try:
        etats = EtatsFinanciers(
            compte_resultat=action.financials,
            bilan=action.balance_sheet,
            flux_tresorerie=action.cashflow,
        )
    except Exception as exc:
        raise DonneesIndisponiblesError(
            f"Impossible de récupérer les états financiers de {ticker} sur Yahoo Finance "
            f"({type(exc).__name__}). Vérifiez votre connexion et réessayez."
        ) from exc

    vides = [
        nom
        for nom, df in (
            ("compte de résultat", etats.compte_resultat),
            ("bilan", etats.bilan),
            ("tableau de flux", etats.flux_tresorerie),
        )
        if df is None or df.empty
    ]
    if vides:
        raise DonneesIndisponiblesError(
            f"Données financières indisponibles pour {ticker} ({', '.join(vides)}). "
            "Vérifiez le ticker (format Yahoo Finance, ex. MC.PA pour LVMH) "
            "ou réessayez plus tard si Yahoo Finance ne répond pas."
        )

    try:
        info: Mapping[str, Any] = action.info or {}
    except Exception:
        logger.warning("Ticker.info indisponible pour %s", ticker, exc_info=True)
        info = {}

    try:
        croissance = extraire_croissance_consensus(action.growth_estimates)
    except Exception:
        logger.info("Estimations de croissance indisponibles pour %s", ticker, exc_info=True)
        croissance = None

    tnx = _dernier_cours("^TNX")
    taux_us = tnx / 100 if tnx is not None else None

    marche = construire_donnees_marche(
        ticker,
        info,
        croissance_consensus=croissance,
        taux_sans_risque_us=taux_us,
        taux_change_brut=_taux_change_yfinance,
    )
    return DonneesSociete(etats=etats, marche=marche)
