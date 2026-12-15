import pandas as pd
import pytest

from finance_report import donnees as module_donnees
from finance_report.demo import INFO, bilan, compte_de_resultat, flux_de_tresorerie
from finance_report.donnees import (
    charger_donnees_yfinance,
    construire_donnees_marche,
    extraire_croissance_consensus,
    normaliser_ticker,
)
from finance_report.erreurs import DonneesIndisponiblesError, TickerInvalideError


@pytest.mark.parametrize(("saisie", "attendu"), [(" mc.pa ", "MC.PA"), ("brk-b", "BRK-B"), ("^fchi", "^FCHI")])
def test_normaliser_ticker(saisie, attendu):
    assert normaliser_ticker(saisie) == attendu


@pytest.mark.parametrize("saisie", ["", "   ", None, "MC PA", "A" * 30, "<script>"])
def test_ticker_invalide(saisie):
    with pytest.raises(TickerInvalideError):
        normaliser_ticker(saisie)


def test_consensus_format_actuel():
    df = pd.DataFrame({"stockTrend": [0.12, 0.08], "indexTrend": [0.1, 0.1]}, index=["+1y", "LTG"])
    assert extraire_croissance_consensus(df) == pytest.approx(0.08)


def test_consensus_ancien_format():
    df = pd.DataFrame({"Next 5 Years (per annum)": ["12.5%"]}, index=["Stock"])
    assert extraire_croissance_consensus(df) == pytest.approx(0.125)


@pytest.mark.parametrize("df", [None, pd.DataFrame(), pd.DataFrame({"x": [1]}, index=["0q"])])
def test_consensus_indisponible(df):
    assert extraire_croissance_consensus(df) is None


def test_donnees_marche_valeurs_invalides_ignorees():
    m = construire_donnees_marche("X", {"beta": "n/a", "marketCap": 0, "currentPrice": None, "regularMarketPrice": 12})
    assert m.beta is None
    assert m.capitalisation is None
    assert m.prix == 12


def test_cotation_en_pence():
    m = construire_donnees_marche("SHEL.L", {"currency": "GBp", "financialCurrency": "GBP"})
    assert m.taux_change == 100
    assert m.avertissements == ()


def test_conversion_de_devise():
    m = construire_donnees_marche(
        "NVO", {"currency": "USD", "financialCurrency": "DKK"}, taux_change_brut=lambda s, c: 0.15
    )
    assert m.taux_change == pytest.approx(0.15)


def test_taux_de_change_indisponible_signale():
    m = construire_donnees_marche(
        "NVO", {"currency": "USD", "financialCurrency": "DKK"}, taux_change_brut=lambda s, c: None
    )
    assert m.taux_change == 1.0
    assert "DKK" in m.avertissements[0]


class FauxTicker:
    vide = False

    def __init__(self, symbole):
        self.symbole = symbole
        vide = pd.DataFrame()
        self.financials = vide if self.vide else compte_de_resultat()
        self.balance_sheet = vide if self.vide else bilan()
        self.cashflow = vide if self.vide else flux_de_tresorerie()
        self.info = dict(INFO)
        self.growth_estimates = pd.DataFrame({"stockTrend": [0.07]}, index=["LTG"])

    def history(self, period):
        return pd.DataFrame({"Close": [41.5]})


@pytest.fixture
def faux_yfinance(monkeypatch):
    import yfinance

    monkeypatch.setattr(yfinance, "Ticker", FauxTicker)
    return FauxTicker


def test_chargement_yfinance(faux_yfinance):
    donnees = charger_donnees_yfinance("aapl")
    assert donnees.marche.ticker == "AAPL"
    assert donnees.marche.croissance_consensus == pytest.approx(0.07)
    assert donnees.marche.taux_sans_risque_us == pytest.approx(0.415)
    assert not donnees.etats.bilan.empty


def test_donnees_vides_levent_une_erreur_explicite(faux_yfinance, monkeypatch):
    monkeypatch.setattr(FauxTicker, "vide", True)
    with pytest.raises(DonneesIndisponiblesError, match="INCONNU"):
        charger_donnees_yfinance("INCONNU")


def test_erreur_reseau_convertie(monkeypatch):
    import yfinance

    class TickerEnPanne:
        def __init__(self, symbole):
            pass

        @property
        def financials(self):
            raise ConnectionError("réseau")

    monkeypatch.setattr(yfinance, "Ticker", TickerEnPanne)
    with pytest.raises(DonneesIndisponiblesError, match="connexion"):
        module_donnees.charger_donnees_yfinance("AAPL")
