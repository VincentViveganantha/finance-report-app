"""Tests de fumée de l'interface Streamlit, en mode démonstration (hors ligne)."""

from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

APP = str(Path(__file__).resolve().parents[1] / "app.py")


@pytest.fixture
def app():
    at = AppTest.from_file(APP, default_timeout=60).run()
    assert not at.exception
    return at


def analyser_demo(at):
    at.sidebar.radio[0].set_value("Saisie libre").run()
    at.sidebar.text_input[0].input("demo").run()
    next(b for b in at.button if b.label == "Analyser").click().run()
    assert not at.exception
    return at


def test_page_d_accueil(app):
    assert any("Analyser" in i.value for i in app.info)


def test_analyse_demo(app):
    at = analyser_demo(app)
    metriques = {m.label: m.value for m in at.metric}
    assert metriques["Prix de marché"] == "15,00 USD"
    assert metriques["Fiabilité DCF"].endswith("/100")
    assert not at.error


def test_modifier_une_hypothese_recalcule(app):
    at = analyser_demo(app)
    avant = {m.label: m.value for m in at.metric}["Valeur DCF / action"]
    at.sidebar.number_input(key="hyp_croissance_perpetuelle").set_value(3.0).run()
    apres = {m.label: m.value for m in at.metric}["Valeur DCF / action"]
    assert avant != apres


def test_ticker_inconnu_affiche_une_erreur(app, monkeypatch):
    from finance_report import rapport
    from finance_report.erreurs import DonneesIndisponiblesError

    def indisponible(ticker):
        raise DonneesIndisponiblesError(f"Données financières indisponibles pour {ticker}.")

    monkeypatch.setattr(rapport, "charger_donnees_yfinance", indisponible)
    app.sidebar.radio[0].set_value("Saisie libre").run()
    app.sidebar.text_input[0].input("ZZZZ").run()
    next(b for b in app.button if b.label == "Analyser").click().run()
    assert any("ZZZZ" in e.value for e in app.error)


def test_comparaison(app):
    app.text_input(key=None) if False else None
    champ = next(t for t in app.text_input if t.label.startswith("Autres tickers"))
    champ.input("DEMO").run()
    next(b for b in app.button if b.label == "Comparer").click().run()
    assert not app.exception
    assert len(app.dataframe) >= 1
