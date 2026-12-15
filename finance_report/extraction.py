"""Lecture robuste des postes d'un état financier yfinance.

Les libellés yfinance varient d'une société à l'autre : ces fonctions
retrouvent un poste parmi plusieurs libellés possibles, conservent les NaN au
lieu de les masquer par des zéros, et signalent chaque approximation dans le
journal de contrôle.
"""

from __future__ import annotations

from collections.abc import Sequence
from typing import cast

import numpy as np
import pandas as pd

from finance_report.controles import Journal, ajouter_controle


def _ligne(df: pd.DataFrame, nom_ligne: str) -> pd.Series:
    return cast(pd.Series, df.loc[nom_ligne]).astype(float)


def serie_vide(df: pd.DataFrame, valeur: float = np.nan) -> pd.Series:
    """Série alignée sur les périodes de ``df`` et remplie avec ``valeur``."""
    return pd.Series(valeur, index=df.columns, dtype=float)


def obtenir_ligne(df: pd.DataFrame, nom_ligne: str, valeur_defaut: float = 0) -> pd.Series:
    """Renvoie la ligne demandée, ou une série remplie avec ``valeur_defaut``."""
    if nom_ligne in df.index:
        return _ligne(df, nom_ligne)
    return serie_vide(df, valeur_defaut)


def valeur_recente(df: pd.DataFrame, nom_ligne: str) -> float:
    """Valeur la plus récente (non manquante) d'un poste, NaN si indisponible."""
    if nom_ligne not in df.index:
        return np.nan
    serie = _ligne(df, nom_ligne).dropna()
    return float(serie.iloc[0]) if len(serie) else np.nan


def obtenir_ligne_controlee(
    df: pd.DataFrame,
    nom_ligne: str,
    journal: Journal | None = None,
    categorie: str = "Donnée financière",
    valeur_defaut: float = np.nan,
) -> pd.Series:
    """Renvoie la ligne demandée ; signale son absence dans le journal."""
    if nom_ligne in df.index:
        return _ligne(df, nom_ligne)

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie=categorie,
            element=nom_ligne,
            statut="Manquant",
            message=f"La ligne '{nom_ligne}' est absente des données yfinance.",
            impact="Le calcul associé peut être incomplet ou approximatif.",
        )

    return serie_vide(df, valeur_defaut)


def obtenir_premiere_ligne_disponible(
    df: pd.DataFrame,
    noms_lignes: Sequence[str],
    journal: Journal | None = None,
    categorie: str = "Donnée financière",
    element: str = "",
    valeur_defaut: float = np.nan,
) -> tuple[pd.Series, str | None]:
    """Renvoie la première ligne disponible parmi plusieurs libellés possibles.

    Retourne la série trouvée et le libellé effectivement utilisé (``None`` si
    aucun n'est disponible).
    """
    for nom_ligne in noms_lignes:
        if nom_ligne in df.index:
            if journal is not None and nom_ligne != noms_lignes[0]:
                ajouter_controle(
                    journal=journal,
                    categorie=categorie,
                    element=element or nom_ligne,
                    statut="Attention",
                    message=(f"La ligne principale '{noms_lignes[0]}' est absente ; utilisation de '{nom_ligne}'."),
                    impact="Le calcul reste possible mais repose sur un libellé alternatif.",
                )
            return _ligne(df, nom_ligne), nom_ligne

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie=categorie,
            element=element or " / ".join(noms_lignes),
            statut="Manquant",
            message=f"Aucune des lignes suivantes n'est disponible : {', '.join(noms_lignes)}.",
            impact="Le calcul associé peut être incomplet ou non calculable.",
        )

    return serie_vide(df, valeur_defaut), None


def division_controlee(
    numerateur: pd.Series,
    denominateur: pd.Series,
    journal: Journal | None = None,
    categorie: str = "Ratio",
    element: str = "",
    multiplicateur: float = 1,
) -> pd.Series:
    """Division robuste : les divisions par zéro donnent NaN et sont signalées."""
    resultat = (numerateur / denominateur) * multiplicateur
    resultat = resultat.replace([np.inf, -np.inf], np.nan)

    if journal is not None and resultat.isna().any():
        ajouter_controle(
            journal=journal,
            categorie=categorie,
            element=element,
            statut="Attention",
            message="Le ratio contient au moins une valeur non calculable.",
            impact="Présence possible de données manquantes, nulles ou incohérentes.",
        )

    return resultat


def calculer_moyenne_bilancielle(serie: pd.Series, journal: Journal | None = None, element: str = "") -> pd.Series:
    """Moyenne entre la clôture d'un exercice et celle de l'exercice précédent.

    yfinance présente les colonnes de la plus récente à la plus ancienne, d'où
    ``shift(-1)`` : la période la plus ancienne n'a donc pas de moyenne (NaN).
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
                impact="Le ratio utilise la valeur de clôture au lieu d'une moyenne.",
            )
        return serie

    return (serie + serie.shift(-1)) / 2
