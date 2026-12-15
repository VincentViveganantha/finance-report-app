"""Mise en forme des résultats pour l'interface (format français)."""

from __future__ import annotations

import math
import numbers
from collections.abc import Iterable

import pandas as pd

from finance_report.rapport import Analyse

ESPACE_FINE = " "


def _nombre(valeur: object) -> float | None:
    """Valeur numérique finie, ou ``None`` (NaN, infini, texte, ``None``)."""
    if isinstance(valeur, bool) or not isinstance(valeur, numbers.Real):
        return None
    nombre = float(valeur)
    return nombre if math.isfinite(nombre) else None


def formater_nombre(valeur: object, decimales: int = 2) -> str:
    """``1234567.891`` → ``1 234 567,89`` ; ``None``/NaN → ``n.d.``."""
    nombre = _nombre(valeur)
    if nombre is None:
        return "n.d."
    texte = f"{nombre:,.{decimales}f}"
    return texte.replace(",", ESPACE_FINE).replace(".", ",")


def formater_prix(valeur: object, devise: str | None = None) -> str:
    texte = formater_nombre(valeur, 2)
    return f"{texte} {devise}" if devise and texte != "n.d." else texte


def formater_pourcentage(valeur: object, decimales: int = 1, signe: bool = False) -> str:
    """``0.0784`` → ``7,8 %``."""
    nombre = _nombre(valeur)
    if nombre is None:
        return "n.d."
    texte = f"{nombre * 100:{'+' if signe else ''}.{decimales}f}".replace(".", ",")
    return f"{texte}{ESPACE_FINE}%"


def formater_montant(valeur: object, devise: str | None = None) -> str:
    """Montant abrégé : ``1 990 247 852`` → ``1,99 Md``."""
    nombre = _nombre(valeur)
    if nombre is None:
        return "n.d."
    for seuil, suffixe in ((1e9, "Md"), (1e6, "M")):
        if abs(nombre) >= seuil:
            texte = f"{formater_nombre(nombre / seuil, 2)} {suffixe}"
            break
    else:
        texte = formater_nombre(nombre, 0)
    return f"{texte} {devise}" if devise else texte


def colonnes_en_dates(df: pd.DataFrame) -> pd.DataFrame:
    """Colonnes ``Timestamp`` → ``"2024"`` (exercices) pour l'affichage."""
    copie = df.copy()
    copie.columns = [c.strftime("%Y") if hasattr(c, "strftime") else str(c) for c in copie.columns]
    return copie


def lecture_marge(marge: object) -> str:
    """Même lecture que la conclusion automatique du dashboard Excel."""
    marge = _nombre(marge)
    if marge is None:
        return "Non calculable"
    if marge > 0.2:
        return "Sous-valorisation significative selon le DCF"
    if marge > 0:
        return "Sous-valorisation modérée selon le DCF"
    if marge > -0.1:
        return "Valorisation proche du marché"
    return "Survalorisation selon le DCF"


def _dernier_ratio(analyse: Analyse, onglet: str, prefixe: str) -> float:
    df = analyse.ratios.get(onglet)
    if df is None:
        return math.nan
    for libelle in df.index:
        if str(libelle).startswith(prefixe):
            serie = df.loc[libelle].dropna()
            return float(serie.iloc[0]) if len(serie) else math.nan
    return math.nan


def tableau_comparaison(analyses: Iterable[Analyse]) -> pd.DataFrame:
    """Indicateurs clés de plusieurs sociétés, une ligne par ticker (valeurs brutes)."""
    lignes = []
    for a in analyses:
        p, m = a.dcf.parametres, a.donnees.marche
        lignes.append(
            {
                "Ticker": a.ticker,
                "Société": m.nom or a.ticker,
                "Devise": m.devise or "",
                "Prix": m.prix,
                "Prix cible DCF": p.prix_cible,
                "Marge de sécurité": p.marge_securite,
                "WACC": p.wacc,
                "g retenu": p.g_final,
                "Fiabilité DCF": p.score_fiabilite,
                "Marge nette (%)": _dernier_ratio(a, "Analyse Ratios", "Marge Nette"),
                "ROE moyen (%)": _dernier_ratio(a, "Analyse Ratios", "ROE"),
                "Dette LT / CAF (années)": _dernier_ratio(a, "Structure Financière", "RS16"),
                "Couverture intérêts (x)": _dernier_ratio(a, "Structure Financière", "RS19"),
                "Liquidité générale (%)": _dernier_ratio(a, "Ratios Equilibre", "RE3"),
            }
        )
    return pd.DataFrame(lignes).set_index("Ticker") if lignes else pd.DataFrame()
