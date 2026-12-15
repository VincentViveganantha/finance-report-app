"""Vérifie que les formules Excel recalculées donnent les mêmes valeurs que Python.

Nécessite LibreOffice (``soffice``) pour recalculer le classeur ; le test est
ignoré s'il n'est pas installé.
"""

import shutil
import subprocess

import pytest
from openpyxl import load_workbook

from finance_report.dcf import matrice_sensibilite
from finance_report.demo import charger_donnees_demo
from finance_report.excel.onglets import lignes_resultats_detail
from finance_report.rapport import generer_rapport

SOFFICE = shutil.which("soffice") or shutil.which("libreoffice")

pytestmark = pytest.mark.skipif(SOFFICE is None, reason="LibreOffice non installé")


def recalculer(chemin, dossier):
    subprocess.run(
        [SOFFICE, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(dossier), str(chemin)],
        check=True,
        capture_output=True,
        timeout=180,
    )
    return load_workbook(dossier / chemin.name, data_only=True)


@pytest.mark.parametrize("hypotheses", [None, {"horizon_dcf": 8, "croissance_perpetuelle": 0.03}])
def test_formules_coherentes_avec_python(tmp_path, hypotheses):
    rapport = generer_rapport("DEMO", hypotheses, dossier_sortie=tmp_path, fournisseur=charger_donnees_demo)
    wb = recalculer(rapport.chemin, tmp_path / "recalcul")
    p = rapport.analyse.dcf.parametres
    v = rapport.analyse.dcf.valorisation

    lignes = lignes_resultats_detail(p.horizon)
    detail = wb["DCF Détaillé"]
    assert detail[f"D{lignes['valeur_entreprise']}"].value == pytest.approx(v.valeur_entreprise)
    assert detail[f"D{lignes['prix_cible']}"].value == pytest.approx(p.prix_cible)
    assert detail[f"D{lignes['marge_securite']}"].value == pytest.approx(p.marge_securite)

    assert wb["Synthèse DCF"]["B10"].value == pytest.approx(p.prix_cible)
    assert wb["Dashboard"]["B7"].value == pytest.approx(p.prix_cible)
    assert wb["Dashboard"]["B8"].value == pytest.approx(p.marge_securite)

    matrice = matrice_sensibilite(p)
    sensibilite = wb["Sensibilité DCF"]
    for i in range(5):
        for j in range(5):
            attendu = matrice.iloc[i, j]
            assert sensibilite.cell(row=3 + i, column=2 + j).value == pytest.approx(attendu)
