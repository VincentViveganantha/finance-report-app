"""Sélection de sociétés proposée dans l'application, par secteur."""

from __future__ import annotations

TICKERS_PAR_SECTEUR: dict[str, dict[str, str]] = {
    "Luxe & consommation discrétionnaire": {
        "LVMH — MC.PA": "MC.PA",
        "L'Oréal — OR.PA": "OR.PA",
        "Hermès — RMS.PA": "RMS.PA",
        "Kering — KER.PA": "KER.PA",
        "Tesla — TSLA": "TSLA",
    },
    "Technologie": {
        "Apple — AAPL": "AAPL",
        "Microsoft — MSFT": "MSFT",
        "Nvidia — NVDA": "NVDA",
        "Alphabet — GOOGL": "GOOGL",
        "Amazon — AMZN": "AMZN",
    },
    "Industrie": {
        "Airbus — AIR.PA": "AIR.PA",
        "Schneider Electric — SU.PA": "SU.PA",
        "Siemens — SIE.DE": "SIE.DE",
        "General Electric — GE": "GE",
    },
    "Énergie": {
        "TotalEnergies — TTE.PA": "TTE.PA",
        "Shell — SHEL": "SHEL",
        "Exxon Mobil — XOM": "XOM",
        "Chevron — CVX": "CVX",
    },
    "Santé": {
        "Sanofi — SAN.PA": "SAN.PA",
        "Novo Nordisk — NVO": "NVO",
        "Pfizer — PFE": "PFE",
        "Johnson & Johnson — JNJ": "JNJ",
    },
    "Banques & assurance": {
        "BNP Paribas — BNP.PA": "BNP.PA",
        "Société Générale — GLE.PA": "GLE.PA",
        "AXA — CS.PA": "CS.PA",
        "JPMorgan Chase — JPM": "JPM",
        "Bank of America — BAC": "BAC",
    },
    "Grande consommation": {
        "Danone — BN.PA": "BN.PA",
        "Nestlé — NESN.SW": "NESN.SW",
        "Coca-Cola — KO": "KO",
        "Procter & Gamble — PG": "PG",
        "Unilever — UL": "UL",
    },
    "Télécommunications": {
        "Orange — ORA.PA": "ORA.PA",
        "Deutsche Telekom — DTE.DE": "DTE.DE",
        "Verizon — VZ": "VZ",
        "AT&T — T": "T",
    },
    "Services financiers & paiements": {
        "Visa — V": "V",
        "Mastercard — MA": "MA",
        "PayPal — PYPL": "PYPL",
        "American Express — AXP": "AXP",
    },
}
