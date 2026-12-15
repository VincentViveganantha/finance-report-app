import numpy as np
import pandas as pd
import pytest

from finance_report.extraction import (
    calculer_moyenne_bilancielle,
    division_controlee,
    obtenir_ligne_controlee,
    obtenir_premiere_ligne_disponible,
    valeur_recente,
)

COLONNES = pd.to_datetime(["2024-12-31", "2023-12-31", "2022-12-31"])


@pytest.fixture
def etat() -> pd.DataFrame:
    return pd.DataFrame({"Revenue": [300.0, 200.0, 100.0], "Inventories": [30.0, 20.0, np.nan]}, index=COLONNES).T


def test_ligne_absente_signalee_et_nan(etat, journal):
    serie = obtenir_ligne_controlee(etat, "Net Income", journal, categorie="CR")
    assert serie.isna().all()
    assert list(serie.index) == list(COLONNES)
    assert journal[0]["Statut"] == "Manquant"
    assert journal[0]["Catégorie"] == "CR"


def test_libelle_alternatif_utilise_et_signale(etat, journal):
    serie, libelle = obtenir_premiere_ligne_disponible(etat, ["Inventory", "Inventories"], journal)
    assert libelle == "Inventories"
    assert serie.iloc[0] == 30
    assert journal[0]["Statut"] == "Attention"


def test_libelle_principal_sans_controle(etat, journal):
    _, libelle = obtenir_premiere_ligne_disponible(etat, ["Revenue"], journal)
    assert libelle == "Revenue"
    assert journal == []


def test_aucun_libelle_disponible(etat, journal):
    serie, libelle = obtenir_premiere_ligne_disponible(etat, ["A", "B"], journal, element="X")
    assert libelle is None
    assert serie.isna().all()
    assert journal[0]["Élément"] == "X"


def test_division_par_zero_donne_nan(journal):
    resultat = division_controlee(pd.Series([10.0, 5.0]), pd.Series([2.0, 0.0]), journal, multiplicateur=100)
    assert resultat.iloc[0] == 500
    assert np.isnan(resultat.iloc[1])
    assert journal[0]["Statut"] == "Attention"


def test_division_sans_anomalie_ne_journalise_rien(journal):
    division_controlee(pd.Series([1.0]), pd.Series([4.0]), journal)
    assert journal == []


def test_moyenne_bilancielle_periode_precedente():
    moyenne = calculer_moyenne_bilancielle(pd.Series([300.0, 200.0, 100.0]))
    assert moyenne.tolist()[:2] == [250.0, 150.0]
    assert np.isnan(moyenne.iloc[2])


def test_moyenne_bilancielle_une_seule_periode(journal):
    serie = pd.Series([300.0, np.nan])
    assert calculer_moyenne_bilancielle(serie, journal).iloc[0] == 300.0
    assert journal[0]["Catégorie"] == "Méthodologie"


def test_valeur_recente_ignore_les_nan(etat):
    etat.loc["Revenue", COLONNES[0]] = np.nan
    assert valeur_recente(etat, "Revenue") == 200.0
    assert np.isnan(valeur_recente(etat, "Absent"))
