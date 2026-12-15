"""Journal de contrôle qualité des données.

Le journal est une simple liste de dictionnaires : chaque calcul y consigne les
postes manquants, les approximations et les points d'attention. Il est exporté
dans l'onglet « Contrôle Données » du rapport et affiché dans l'application.
"""

from __future__ import annotations

from typing import Literal

import pandas as pd

Statut = Literal["OK", "Attention", "Manquant", "Erreur"]
Controle = dict[str, str]
Journal = list[Controle]

COLONNES_JOURNAL = ["Catégorie", "Élément", "Statut", "Message", "Impact potentiel"]


def initialiser_journal_controles() -> Journal:
    """Crée un journal de contrôle vide."""
    return []


def ajouter_controle(
    journal: Journal,
    categorie: str,
    element: str,
    statut: Statut,
    message: str,
    impact: str = "",
) -> None:
    """Ajoute une ligne au journal de contrôle."""
    journal.append(
        {
            "Catégorie": categorie,
            "Élément": element,
            "Statut": statut,
            "Message": message,
            "Impact potentiel": impact,
        }
    )


def convertir_journal_en_dataframe(journal: Journal) -> pd.DataFrame:
    """Convertit le journal de contrôle en DataFrame pour l'export Excel."""
    if not journal:
        return pd.DataFrame(
            [
                {
                    "Catégorie": "Contrôle général",
                    "Élément": "Données",
                    "Statut": "OK",
                    "Message": "Aucune anomalie détectée lors des contrôles de base.",
                    "Impact potentiel": "",
                }
            ]
        )

    return pd.DataFrame(journal, columns=COLONNES_JOURNAL)


def compter_statuts(journal: Journal) -> dict[str, int]:
    """Nombre de contrôles par statut (utile pour un résumé dans l'interface)."""
    compte = {"OK": 0, "Attention": 0, "Manquant": 0, "Erreur": 0}
    for controle in journal:
        compte[controle["Statut"]] = compte.get(controle["Statut"], 0) + 1
    return compte


LIGNES_ESSENTIELLES: dict[str, list[str]] = {
    "Compte de Résultat": ["Total Revenue", "Net Income", "Pretax Income"],
    "Bilan": ["Total Assets", "Stockholders Equity", "Total Debt", "Cash And Cash Equivalents"],
    "Cash Flow": ["Operating Cash Flow", "Free Cash Flow"],
}


def verifier_qualite_donnees(
    is_stmt: pd.DataFrame,
    bs_stmt: pd.DataFrame,
    cf_stmt: pd.DataFrame,
    journal: Journal,
) -> None:
    """Vérifie la présence des lignes essentielles dans les états financiers."""
    etats = {"Compte de Résultat": is_stmt, "Bilan": bs_stmt, "Cash Flow": cf_stmt}

    for categorie, df in etats.items():
        if df.empty:
            ajouter_controle(
                journal,
                categorie,
                "État financier",
                "Erreur",
                f"L'état financier '{categorie}' est vide.",
                "Le rapport ne devrait pas être considéré comme exploitable.",
            )
            continue

        if len(df.columns) < 2:
            ajouter_controle(
                journal,
                categorie,
                "Historique disponible",
                "Attention",
                f"L'état financier '{categorie}' contient moins de deux périodes.",
                "Les moyennes bilancielles, CAGR et tendances seront peu fiables.",
            )

        for ligne in LIGNES_ESSENTIELLES[categorie]:
            if ligne not in df.index:
                ajouter_controle(
                    journal,
                    categorie,
                    ligne,
                    "Manquant",
                    f"La ligne essentielle '{ligne}' est absente.",
                    "Certains ratios ou calculs DCF peuvent être incomplets.",
                )
            else:
                ajouter_controle(
                    journal,
                    categorie,
                    ligne,
                    "OK",
                    f"La ligne '{ligne}' est disponible.",
                )
