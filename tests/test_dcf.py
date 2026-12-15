import math
from dataclasses import replace

import pytest

from finance_report.dcf import (
    calculer_croissance_historique,
    calculer_dcf,
    calculer_fcff_historique,
    evaluer_fiabilite_dcf,
    fourchettes_football_field,
    matrice_sensibilite,
    ponderer_croissances,
    valoriser_dcf,
)
from finance_report.donnees import EtatsFinanciers
from finance_report.hypotheses import normaliser_hypotheses

M = 1_000_000


def test_fcff_analytique(donnees, journal):
    e = donnees.etats
    df, _, retenu, methode = calculer_fcff_historique(e.compte_resultat, e.bilan, e.flux_tresorerie, journal=journal)
    fcff = df.loc["FCFF analytique"]
    # 2024 : 200 × 0,75 + 60 − 80 − (170 − 155) = 115
    assert fcff.iloc[0] == pytest.approx(115 * M)
    assert fcff.iloc[1] == pytest.approx(100 * M)
    assert fcff.iloc[2] == pytest.approx(90 * M)
    assert math.isnan(fcff.iloc[3])  # pas de ΔBFR sur le premier exercice
    assert retenu == pytest.approx(100 * M)  # médiane des FCFF positifs
    assert methode == "FCFF analytique médian positif"


def test_fcff_repli_sur_free_cash_flow(donnees, journal):
    e = donnees.etats
    cr = e.compte_resultat.drop(index=["EBIT", "Operating Income"])
    _, _, retenu, methode = calculer_fcff_historique(cr, e.bilan, e.flux_tresorerie, journal=journal)
    assert methode == "Free Cash Flow yfinance médian positif"
    assert retenu == pytest.approx(127.5 * M)


@pytest.mark.parametrize("horizon", [1, 5, 12])
def test_valorisation_croissance_constante_egale_rente_perpetuelle(horizon):
    # Si g explicite = g perpétuel, VE = FCF × (1 + g) / (WACC − g) quel que soit l'horizon.
    v = valoriser_dcf(100.0, 0.02, 0.08, 0.02, horizon, dette_nette=200.0, nb_actions=10.0)
    assert v.valeur_entreprise == pytest.approx(100 * 1.02 / 0.06)
    assert v.prix_par_action == pytest.approx((100 * 1.02 / 0.06 - 200) / 10)


def test_valorisation_conversion_devise():
    base = valoriser_dcf(100.0, 0.03, 0.09, 0.02, 5, 0.0, 10.0)
    converti = valoriser_dcf(100.0, 0.03, 0.09, 0.02, 5, 0.0, 10.0, taux_change=1.5)
    assert converti.prix_par_action == pytest.approx(base.prix_par_action * 1.5)


def test_valorisation_refuse_wacc_inferieur_a_g():
    with pytest.raises(ValueError, match="WACC"):
        valoriser_dcf(100.0, 0.03, 0.02, 0.02, 5, 0.0, 1.0)


def test_valorisation_sans_nombre_d_actions():
    assert math.isnan(valoriser_dcf(100.0, 0.03, 0.09, 0.02, 5, 0.0, None).prix_par_action)


def test_wacc_demo(donnees):
    p = calculer_dcf(donnees.etats, donnees.marche).parametres
    cout_fp = 0.042 + 1.1 * 0.055
    cout_dette = max(10 / 500, 0.042 + 0.01)
    attendu = 1500 / 2000 * cout_fp + 500 / 2000 * cout_dette * (1 - 0.25)
    assert p.cout_fonds_propres == pytest.approx(cout_fp)
    assert p.cout_dette == pytest.approx(cout_dette)
    assert p.wacc == pytest.approx(attendu)


def test_taux_sans_risque_zone_euro(donnees):
    marche = replace(donnees.marche, ticker="MC.PA")
    p = calculer_dcf(donnees.etats, marche, {"rf_europe": 0.025}).parametres
    assert p.taux_sans_risque == pytest.approx(0.025)


def test_taux_sans_risque_us_par_defaut(donnees, journal):
    marche = replace(donnees.marche, taux_sans_risque_us=None)
    p = calculer_dcf(donnees.etats, marche, journal=journal).parametres
    assert p.taux_sans_risque == pytest.approx(0.042)
    assert any(c["Élément"] == "Taux sans risque" for c in journal)


def test_prix_cible_coherent_avec_la_valorisation(donnees):
    resultat = calculer_dcf(donnees.etats, donnees.marche)
    p = resultat.parametres
    v = valoriser_dcf(p.fcf_actuel, p.g_final, p.wacc, p.g_perp, p.horizon, p.dette_nette, p.nb_actions)
    assert p.prix_cible == pytest.approx(v.prix_par_action)
    assert p.marge_securite == pytest.approx(p.prix_cible / 15.0 - 1)
    assert resultat.df_detail["FCF actualisé"].sum() == pytest.approx(v.somme_flux_actualises)


def test_wacc_corrige_avant_projection(donnees, journal):
    # Bêta manuel très faible : WACC < g perpétuel → WACC relevé à g + 1 pt,
    # et c'est ce WACC corrigé qui actualise aussi les flux explicites.
    h = {"utiliser_beta_manuel": True, "beta_manuel": 0.05, "croissance_perpetuelle": 0.05, "rf_us_defaut": 0.0}
    marche = replace(donnees.marche, taux_sans_risque_us=None)
    resultat = calculer_dcf(donnees.etats, marche, h, journal)
    p = resultat.parametres
    assert p.wacc_corrige
    assert p.wacc == pytest.approx(0.06)
    assert resultat.df_detail["Facteur d'actualisation"].iloc[0] == pytest.approx(1 / 1.06)
    assert any(c["Statut"] == "Erreur" and "WACC" in c["Élément"] for c in journal)


def test_croissance_ponderee_et_plafond(donnees):
    p = calculer_dcf(donnees.etats, donnees.marche, {"plafond_croissance": 0.5}).parametres
    attendu = 0.1 * p.g_historique + 0.45 * 0.06 + 0.45 * p.g_fondamentale
    assert p.g_final == pytest.approx(attendu)
    assert p.g_fondamentale == pytest.approx((1 - 50 / 142.5) * 142.5 / 900)

    plafonne = calculer_dcf(donnees.etats, donnees.marche, {"plafond_croissance": 0.04}).parametres
    assert plafonne.g_final == pytest.approx(0.04)


def test_composante_manquante_renormalisee(journal):
    g = ponderer_croissances({"a": (0.10, 0.1), "b": (None, 0.45), "c": (0.04, 0.45)}, repli=0.02, journal=journal)
    assert g == pytest.approx((0.1 * 0.10 + 0.45 * 0.04) / 0.55)
    assert "b" in journal[0]["Message"]


def test_aucune_composante_croissance(journal):
    assert ponderer_croissances({"a": (None, 1.0)}, repli=0.02, journal=journal) == 0.02
    assert journal[-1]["Statut"] == "Erreur"


def test_cagr_historique():
    import pandas as pd

    assert calculer_croissance_historique(pd.Series([121.0, 110.0, 100.0])) == pytest.approx(0.10)
    assert calculer_croissance_historique(pd.Series([100.0, -5.0])) is None
    assert calculer_croissance_historique(pd.Series([100.0])) is None


def test_dette_nette_reconstituee(donnees, journal):
    etats = EtatsFinanciers(
        donnees.etats.compte_resultat, donnees.etats.bilan.drop(index=["Net Debt"]), donnees.etats.flux_tresorerie
    )
    p = calculer_dcf(etats, donnees.marche, journal=journal).parametres
    assert p.dette_nette == pytest.approx((500 - 150) * M)
    assert any(c["Élément"] == "Dette nette" for c in journal)


def test_conversion_devise_du_prix_cible(donnees):
    base = calculer_dcf(donnees.etats, donnees.marche).parametres
    marche = replace(donnees.marche, devise="EUR", devise_etats="USD", taux_change=0.5, capitalisation=750 * M)
    converti = calculer_dcf(donnees.etats, marche).parametres
    # Même WACC (capitalisation identique une fois convertie), prix cible divisé par 2.
    assert converti.wacc == pytest.approx(base.wacc)
    assert converti.prix_cible == pytest.approx(base.prix_cible * 0.5)


def test_nombre_d_actions_indisponible(donnees, journal):
    marche = replace(donnees.marche, nb_actions=None)
    p = calculer_dcf(donnees.etats, marche, journal=journal).parametres
    assert math.isnan(p.prix_cible)
    assert any(c["Élément"] == "Nombre d'actions" for c in journal)


def test_matrice_sensibilite_centree_sur_le_prix_cible(donnees):
    p = calculer_dcf(donnees.etats, donnees.marche).parametres
    matrice = matrice_sensibilite(p)
    assert matrice.shape == (5, 5)
    assert matrice.iloc[2, 2] == pytest.approx(p.prix_cible)
    assert (matrice.diff(axis=0).iloc[1:] < 0).all().all()  # WACC ↑ → prix ↓
    assert (matrice.diff(axis=1).iloc[:, 1:] > 0).all().all()  # g∞ ↑ → prix ↑


@pytest.mark.parametrize("horizon", [3, 5, 10])
def test_football_field_encadre_le_dcf_central(donnees, horizon):
    # Régression : le scénario prudent utilisait un horizon fixe de 5 ans.
    p = calculer_dcf(donnees.etats, donnees.marche, {"horizon_dcf": horizon}).parametres
    bas, haut = fourchettes_football_field(p, donnees.marche)["DCF (sensibilité)"]
    attendu_bas = valoriser_dcf(
        p.fcf_actuel, p.g_final - 0.005, p.wacc + 0.01, p.g_perp, horizon, p.dette_nette, p.nb_actions
    ).prix_par_action
    assert bas == pytest.approx(attendu_bas)
    assert bas < p.prix_cible < haut


def test_football_field_fourchettes_marche(donnees):
    p = calculer_dcf(donnees.etats, donnees.marche).parametres
    fourchettes = fourchettes_football_field(p, donnees.marche)
    assert fourchettes["Objectifs analystes"] == (12.0, 21.0)
    assert fourchettes["Plus bas / haut 52 semaines"] == (13.0, 19.0)


def test_score_fiabilite():
    diagnostic = {"nb_observations": 2, "nb_positifs": 2, "part_non_positifs": 0.0, "coefficient_variation": 0.6}
    h = normaliser_hypotheses()
    resultat = evaluer_fiabilite_dcf(diagnostic, 0.03, 0.02, 0.03, h, "Free Cash Flow yfinance médian positif")
    # 100 − 20 (historique court) − 15 (CV ≥ 0,5) − 15 (proxy yfinance) − 25 (spread < 1,5 pt)
    assert resultat["score"] == 25
    assert resultat["niveau"] == "Très faible"
