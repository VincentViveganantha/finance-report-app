import pytest
from openpyxl import load_workbook

from finance_report.demo import charger_donnees_demo
from finance_report.erreurs import DonneesIndisponiblesError, TickerInvalideError
from finance_report.hypotheses import lire_hypotheses_excel, normaliser_hypotheses
from finance_report.rapport import generer_rapport, nom_fichier_rapport

ONGLETS = [
    "Dashboard",
    "Compte de Résultat",
    "Bilan",
    "Cash Flow",
    "Valorisation DCF",
    "DCF Détaillé",
    "Synthèse DCF",
    "Sensibilité DCF",
    "Contrôle Données",
    "FCFF Historique",
    "Analyse Ratios",
    "Ratios de Patrimoine",
    "Structure Financière",
    "Ratios de Rotation",
    "Ratios Equilibre",
    "Hypothèses",
]


def fournisseur_demo(ticker):
    return charger_donnees_demo(ticker)


def test_rapport_complet(tmp_path):
    rapport = generer_rapport("demo", dossier_sortie=tmp_path, fournisseur=fournisseur_demo)

    assert rapport.chemin is not None and rapport.chemin.exists()
    assert rapport.chemin.read_bytes() == rapport.contenu
    wb = load_workbook(rapport.chemin)
    assert wb.sheetnames == ONGLETS
    assert wb.active.title == "Dashboard"
    assert [ws.title for ws in wb.worksheets if ws.sheet_view.tabSelected] == ["Dashboard"]
    assert len(wb["Valorisation DCF"]._images) == 1
    assert wb["DCF Détaillé"]["G2"].value == pytest.approx(rapport.analyse.dcf.parametres.fcf_actuel)
    assert str(wb["DCF Détaillé"]["B2"].value).startswith("=")
    assert wb["Bilan"]["B1"].value == "2024-12-31"


def test_rapport_en_memoire_seulement(tmp_path):
    rapport = generer_rapport("DEMO", dossier_sortie=None, fournisseur=fournisseur_demo)
    assert rapport.chemin is None
    assert rapport.contenu[:2] == b"PK"


def test_hypotheses_aller_retour(tmp_path):
    hypotheses = normaliser_hypotheses(
        {"croissance_perpetuelle": 0.015, "horizon_dcf": 8, "utiliser_beta_manuel": True, "beta_manuel": 1.3}
    )
    rapport = generer_rapport("DEMO", hypotheses, dossier_sortie=tmp_path, fournisseur=fournisseur_demo)
    relues = lire_hypotheses_excel(rapport.chemin)
    assert relues == pytest.approx(hypotheses)
    assert rapport.analyse.dcf.parametres.horizon == 8
    assert rapport.analyse.dcf.parametres.beta == pytest.approx(1.3)


def test_les_erreurs_remontent_sans_creer_de_fichier(tmp_path):
    # Régression : l'ancienne version avalait l'exception et renvoyait un chemin inexistant.
    def fournisseur_en_echec(ticker):
        raise DonneesIndisponiblesError(f"Données financières indisponibles pour {ticker}")

    with pytest.raises(DonneesIndisponiblesError, match="ZZZ"):
        generer_rapport("ZZZ", dossier_sortie=tmp_path, fournisseur=fournisseur_en_echec)
    assert list(tmp_path.iterdir()) == []


def test_ticker_invalide(tmp_path):
    with pytest.raises(TickerInvalideError):
        generer_rapport("  ", dossier_sortie=tmp_path, fournisseur=fournisseur_demo)


def test_donnees_lacunaires_produisent_un_classeur_valide(tmp_path):
    from dataclasses import replace

    def fournisseur_lacunaire(ticker):
        d = charger_donnees_demo(ticker)
        return replace(d, marche=replace(d.marche, nb_actions=None, prix=None, beta=None, capitalisation=None))

    rapport = generer_rapport("DEMO", dossier_sortie=tmp_path, fournisseur=fournisseur_lacunaire)
    wb = load_workbook(rapport.chemin)
    assert wb["DCF Détaillé"]["G7"].value is None  # pas de « nan » écrit dans le fichier
    statuts = {c["Statut"] for c in rapport.analyse.journal}
    assert "Erreur" in statuts


def test_nom_de_fichier_sans_caracteres_speciaux():
    assert nom_fichier_rapport("^fchi").startswith("Rapport_Financier__FCHI_")


def test_point_d_entree_historique(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    from rapport_financier import generer_rapport_financier

    chemin = generer_rapport_financier("DEMO")
    assert (tmp_path / chemin).exists()
