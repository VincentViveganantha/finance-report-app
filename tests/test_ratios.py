import numpy as np
import pytest

from finance_report.ratios import calculer_tous_les_ratios


@pytest.fixture
def ratios(donnees, journal):
    e = donnees.etats
    return calculer_tous_les_ratios(e.compte_resultat, e.bilan, e.flux_tresorerie, journal)


def dernier(ratios, onglet, prefixe):
    df = ratios[onglet]
    ligne = next(i for i in df.index if i.startswith(prefixe))
    return df.loc[ligne].iloc[0]


def test_onglets_produits(ratios):
    assert list(ratios) == [
        "Analyse Ratios",
        "Ratios de Patrimoine",
        "Structure Financière",
        "Ratios de Rotation",
        "Ratios Equilibre",
    ]


@pytest.mark.parametrize(
    ("onglet", "prefixe", "attendu"),
    [
        ("Analyse Ratios", "Marge Nette", 142.5 / 1000 * 100),
        ("Analyse Ratios", "ROE moyen", 142.5 / ((900 + 850) / 2) * 100),
        ("Analyse Ratios", "ROA moyen", 142.5 / ((2000 + 1900) / 2) * 100),
        ("Analyse Ratios", "Conversion Cash", 150 / 142.5 * 100),
        ("Ratios de Patrimoine", "RS1", 700 / 2000 * 100),
        ("Structure Financière", "RS8", 900 / 2000 * 100),
        ("Structure Financière", "RS14", 500 / (900 - 300) * 100),
        ("Structure Financière", "RS16", 400 / 230),
        ("Structure Financière", "RS19", 200 / 10),
        ("Ratios de Rotation", "RAA1", 600 / ((120 + 110) / 2)),
        ("Ratios de Rotation", "RAA3", (120 + 110) / 2 / 600 * 365),
        ("Ratios de Rotation", "RAA5", (150 + 140) / 2 / 1000 * 365),
        ("Ratios Equilibre", "RE3", 700 / 400 * 100),
        ("Ratios Equilibre", "RE4", (700 - 120) / 400 * 100),
    ],
)
def test_valeurs_du_dernier_exercice(ratios, onglet, prefixe, attendu):
    assert dernier(ratios, onglet, prefixe) == pytest.approx(attendu)


def test_moyennes_indisponibles_sur_le_premier_exercice(ratios):
    assert np.isnan(ratios["Ratios de Rotation"].iloc[0, -1])


def test_poste_manquant_ne_bloque_pas_le_calcul(donnees, journal):
    e = donnees.etats
    bilan = e.bilan.drop(index=["Inventory"])
    ratios = calculer_tous_les_ratios(e.compte_resultat, bilan, e.flux_tresorerie, journal)
    assert np.isnan(dernier(ratios, "Ratios de Rotation", "RAA1"))
    assert dernier(ratios, "Analyse Ratios", "Marge Nette") == pytest.approx(14.25)
    assert any(c["Statut"] == "Manquant" and "Inventory" in c["Élément"] for c in journal)
