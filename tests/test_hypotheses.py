from io import BytesIO

import pytest
from openpyxl import Workbook

from finance_report.hypotheses import (
    HYPOTHESES_DCF_DEFAUT,
    HYPOTHESES_DCF_META,
    FichierHypothesesInvalide,
    charger_hypotheses,
    convertir_booleen,
    convertir_hypothese,
    convertir_nombre,
    lire_hypotheses_excel,
    normaliser_hypotheses,
)


@pytest.mark.parametrize(
    ("saisie", "attendu"),
    [(0.03, 0.03), ("3%", 0.03), ("3 %", 0.03), ("0,03", 0.03), (3, 0.03), ("3", 0.03), ("-1,5%", -0.015)],
)
def test_conversion_taux(saisie, attendu):
    assert convertir_nombre(saisie, 0.05, est_taux=True) == pytest.approx(attendu)


@pytest.mark.parametrize("saisie", [None, "", "abc", True, float("nan")])
def test_conversion_illisible_renvoie_defaut(saisie):
    assert convertir_nombre(saisie, 0.05, est_taux=True) == 0.05


def test_beta_manuel_superieur_a_un_n_est_pas_divise_par_cent():
    # Régression : l'ancienne conversion interprétait un bêta de 1,2 comme 1,2 %.
    assert convertir_hypothese("beta_manuel", 1.2) == pytest.approx(1.2)
    assert convertir_hypothese("beta_manuel", "1,35") == pytest.approx(1.35)


def test_horizon_converti_en_entier():
    assert convertir_hypothese("horizon_dcf", "7") == 7
    assert convertir_hypothese("horizon_dcf", 6.6) == 7


@pytest.mark.parametrize(
    ("saisie", "attendu"), [("Oui", True), ("non", False), (1, True), ("vrai", True), ("?", False)]
)
def test_conversion_booleen(saisie, attendu):
    assert convertir_booleen(saisie) is attendu


def test_normalisation_complete_les_valeurs_par_defaut():
    assert normaliser_hypotheses() == normaliser_hypotheses(HYPOTHESES_DCF_DEFAUT)
    assert normaliser_hypotheses({"inconnue": 1})["horizon_dcf"] == 5


def test_normalisation_des_poids():
    h = normaliser_hypotheses({"poids_g_historique": 0.2, "poids_g_consensus": 0.2, "poids_g_fondamental": 0.4})
    assert h["poids_g_historique"] == pytest.approx(0.25)
    assert h["poids_g_fondamental"] == pytest.approx(0.5)


def test_poids_saisis_en_pourcentage():
    h = normaliser_hypotheses({"poids_g_historique": 20, "poids_g_consensus": "30%", "poids_g_fondamental": 50})
    assert (h["poids_g_historique"], h["poids_g_consensus"]) == pytest.approx((0.2, 0.3))


def test_poids_nuls_remplaces_par_les_defauts():
    h = normaliser_hypotheses({"poids_g_historique": 0, "poids_g_consensus": 0, "poids_g_fondamental": 0})
    assert h["poids_g_consensus"] == HYPOTHESES_DCF_DEFAUT["poids_g_consensus"]


@pytest.mark.parametrize(("horizon", "attendu"), [(0, 1), (40, 15), (8, 8)])
def test_horizon_borne(horizon, attendu):
    assert normaliser_hypotheses({"horizon_dcf": horizon})["horizon_dcf"] == attendu


@pytest.mark.parametrize("beta", [0, -1, 5])
def test_beta_manuel_hors_bornes(beta):
    assert normaliser_hypotheses({"beta_manuel": beta})["beta_manuel"] == 1.0


def _classeur(lignes):
    wb = Workbook()
    ws = wb.active
    ws.title = "Hypothèses"
    ws.append(["Paramètre", "Valeur", "Description", "Clé Python"])
    for ligne in lignes:
        ws.append(ligne)
    tampon = BytesIO()
    wb.save(tampon)
    return tampon.getvalue()


def test_lecture_excel():
    contenu = _classeur(
        [
            ["Croissance perpétuelle", "2,5%", "", "croissance_perpetuelle"],
            ["Bêta manuel", 1.4, "", "beta_manuel"],
            ["Utiliser bêta manuel ?", "Oui", "", "utiliser_beta_manuel"],
            ["Horizon", 8, "", "horizon_dcf"],
            ["Ligne libre", 99, "", None],
        ]
    )
    h = lire_hypotheses_excel(contenu)
    assert h["croissance_perpetuelle"] == pytest.approx(0.025)
    assert h["beta_manuel"] == pytest.approx(1.4)
    assert h["utiliser_beta_manuel"] is True
    assert h["horizon_dcf"] == 8
    assert h["prime_risque_marche"] == HYPOTHESES_DCF_DEFAUT["prime_risque_marche"]


def test_lecture_excel_sans_onglet():
    wb = Workbook()
    tampon = BytesIO()
    wb.save(tampon)
    with pytest.raises(FichierHypothesesInvalide, match="onglet"):
        lire_hypotheses_excel(tampon.getvalue())


def test_lecture_fichier_corrompu():
    with pytest.raises(FichierHypothesesInvalide):
        lire_hypotheses_excel(b"pas un classeur")


def test_charger_hypotheses_tolerant(tmp_path):
    assert charger_hypotheses(tmp_path / "absent.xlsx") == normaliser_hypotheses()
    corrompu = tmp_path / "corrompu.xlsx"
    corrompu.write_bytes(b"xx")
    assert charger_hypotheses(corrompu) == normaliser_hypotheses()


def test_metadonnees_coherentes():
    for meta in HYPOTHESES_DCF_META:
        assert meta.minimum <= meta.defaut <= meta.maximum or meta.type == "booleen", meta.cle
