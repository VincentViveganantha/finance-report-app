import streamlit as st
from pathlib import Path

from rapport_financier import generer_rapport_financier


# --------------------------------------------------
# Configuration générale
# --------------------------------------------------
st.set_page_config(
    page_title="Générateur de rapport financier",
    page_icon="📊",
    layout="wide"
)


# --------------------------------------------------
# Style léger
# --------------------------------------------------
st.markdown(
    """
    <style>
    .stApp {
        background-color: #ffffff;
    }

    .main-title {
        font-size: 42px;
        font-weight: 800;
        color: #102030;
        margin-bottom: 0px;
    }

    .subtitle {
        font-size: 18px;
        color: #4f5b67;
        margin-bottom: 25px;
    }

    .info-card {
        background-color: #f8fafc;
        padding: 22px;
        border-radius: 14px;
        border: 1px solid #e5e7eb;
        margin-bottom: 16px;
        min-height: 145px;
    }

    .small-muted {
        color: #6b7280;
        font-size: 14px;
        line-height: 1.5;
    }

    .disclaimer {
        color: #6b7280;
        font-size: 13px;
        line-height: 1.5;
    }

    div.stButton > button:first-child {
        border-radius: 10px;
        height: 3em;
        font-weight: 600;
    }

    div.stDownloadButton > button:first-child {
        border-radius: 10px;
        height: 3em;
        font-weight: 600;
    }
    </style>
    """,
    unsafe_allow_html=True
)


# --------------------------------------------------
# Sidebar : sélection du ticker
# --------------------------------------------------
st.sidebar.title("Paramètres")

st.sidebar.markdown(
    """
    Sélectionne une entreprise par secteur ou saisis directement
    un ticker Yahoo Finance.
    """
)

tickers_par_secteur = {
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

mode_selection = st.sidebar.radio(
    "Mode de sélection",
    ["Choisir dans la liste", "Saisie manuelle"]
)

if mode_selection == "Choisir dans la liste":
    secteur_choisi = st.sidebar.selectbox(
        "Secteur",
        options=list(tickers_par_secteur.keys())
    )

    entreprises_disponibles = tickers_par_secteur[secteur_choisi]

    choix_ticker = st.sidebar.selectbox(
        "Entreprise / ticker",
        options=list(entreprises_disponibles.keys())
    )

    ticker = entreprises_disponibles[choix_ticker]

else:
    ticker = st.sidebar.text_input(
        "Ticker Yahoo Finance",
        placeholder="Exemple : MC.PA, AAPL, MSFT"
    )

ticker = ticker.strip().upper()

st.sidebar.divider()

st.sidebar.caption(
    "Le ticker doit respecter le format Yahoo Finance. "
    "Exemple : MC.PA pour LVMH coté à Paris, AAPL pour Apple coté aux États-Unis."
)


# --------------------------------------------------
# En-tête principal
# --------------------------------------------------
st.markdown(
    """
    <div class="main-title">
        Générateur automatisé de rapport financier
    </div>
    <div class="subtitle">
        Application Python permettant de générer un rapport Excel structuré
        à partir d’un ticker Yahoo Finance.
    </div>
    """,
    unsafe_allow_html=True
)


# --------------------------------------------------
# Onglets principaux
# --------------------------------------------------
tab_presentation, tab_methodologie, tab_generation, tab_limites = st.tabs(
    ["Présentation", "Méthodologie", "Génération du rapport", "Limites"]
)


# --------------------------------------------------
# Onglet Présentation
# --------------------------------------------------
with tab_presentation:
    st.subheader("Objectif du projet")

    st.markdown(
        """
        Cette application automatise une partie du processus d’analyse financière
        en générant un rapport Excel à partir de données financières publiques.

        Elle a été conçue comme un projet de portfolio combinant finance d’entreprise,
        analyse financière, automatisation Python et interface web.
        """
    )

    col1, col2, col3 = st.columns(3)

    with col1:
        st.markdown(
            """
            <div class="info-card">
                <b>Analyse financière</b><br><br>
                <span class="small-muted">
                Récupération des états financiers, calcul de ratios de rentabilité,
                structure financière, patrimoine, rotation et équilibre financier.
                </span>
            </div>
            """,
            unsafe_allow_html=True
        )

    with col2:
        st.markdown(
            """
            <div class="info-card">
                <b>Valorisation DCF</b><br><br>
                <span class="small-muted">
                Reconstruction du FCFF, calcul du WACC, valeur terminale,
                valeur intrinsèque et analyse de sensibilité.
                </span>
            </div>
            """,
            unsafe_allow_html=True
        )

    with col3:
        st.markdown(
            """
            <div class="info-card">
                <b>Livrable Excel</b><br><br>
                <span class="small-muted">
                Génération d’un fichier Excel multi-onglets avec synthèse,
                dashboard, contrôles qualité et graphiques.
                </span>
            </div>
            """,
            unsafe_allow_html=True
        )

    st.markdown(
        """
        L’objectif n’est pas de remplacer une analyse financière complète, mais de
        démontrer comment Python peut automatiser un processus d’analyse structuré
        et produire un livrable exploitable.
        """
    )


# --------------------------------------------------
# Onglet Méthodologie
# --------------------------------------------------
with tab_methodologie:
    st.subheader("Méthodologie intégrée")

    st.markdown(
        """
        L’application conserve une logique financière structurée :

        - récupération des données financières via `yfinance` ;
        - calcul de ratios financiers par familles ;
        - utilisation de moyennes bilancielles pour certains ratios ;
        - reconstruction analytique du FCFF ;
        - fallback sur le Free Cash Flow yfinance si le FCFF analytique est insuffisant ;
        - contrôle de la volatilité du FCFF ;
        - calcul du WACC ;
        - contrôle de cohérence entre WACC et croissance perpétuelle ;
        - génération d’une synthèse DCF ;
        - génération d’une sensibilité WACC / croissance perpétuelle ;
        - création d’un onglet de contrôle qualité des données.
        """
    )

    st.info(
        "La méthodologie DCF n’est pas simplifiée dans l’interface : "
        "Streamlit sert uniquement de couche web autour du moteur Python existant."
    )


# --------------------------------------------------
# Onglet Génération du rapport
# --------------------------------------------------
with tab_generation:
    st.subheader("Génération du rapport Excel")

    st.markdown(
        """
        Sélectionne ou saisis un ticker Yahoo Finance, puis lance la génération.
        Le fichier Excel pourra ensuite être téléchargé directement depuis l’application.
        """
    )

    st.info(
        "La génération peut prendre quelques secondes selon la disponibilité des données Yahoo Finance."
    )

    col_ticker, col_button = st.columns([3, 1])

    with col_ticker:
        st.text_input(
            "Ticker utilisé",
            value=ticker,
            disabled=True
        )

    with col_button:
        st.markdown("<div style='height: 25px;'></div>", unsafe_allow_html=True)

        generer = st.button(
            "Générer le rapport",
            type="primary",
            use_container_width=True
        )

    if generer:
        if not ticker:
            st.warning("Veuillez sélectionner ou saisir un ticker Yahoo Finance.")
        else:
            try:
                with st.spinner("Génération du rapport en cours..."):
                    chemin_fichier = generer_rapport_financier(ticker)

                chemin_fichier = Path(chemin_fichier)

                if not chemin_fichier.exists():
                    st.error(
                        "Le rapport semble avoir été généré, mais le fichier est introuvable."
                    )
                else:
                    st.success(f"Rapport généré avec succès pour {ticker}.")

                    with open(chemin_fichier, "rb") as fichier:
                        contenu_excel = fichier.read()

                    st.download_button(
                        label="Télécharger le rapport Excel",
                        data=contenu_excel,
                        file_name=chemin_fichier.name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )

            except ValueError as e:
                st.error(str(e))

            except PermissionError:
                st.error(
                    "Impossible de créer ou modifier le fichier Excel. "
                    "Vérifie qu’aucun fichier du dossier rapports n’est ouvert dans Excel."
                )

            except Exception as e:
                st.error(
                    "Une erreur inattendue est survenue pendant la génération du rapport."
                )

                with st.expander("Afficher le détail technique de l’erreur"):
                    st.exception(e)


# --------------------------------------------------
# Onglet Limites
# --------------------------------------------------
with tab_limites:
    st.subheader("Limites et précautions")

    st.markdown(
        """
        L’outil repose sur des données financières publiques accessibles via Yahoo Finance.
        Ces données peuvent être incomplètes, indisponibles ou présenter des différences
        de libellés selon les sociétés.

        Les résultats doivent donc être interprétés avec prudence, notamment pour :

        - les sociétés financières ;
        - les entreprises avec données historiques limitées ;
        - les sociétés déficitaires ;
        - les entreprises avec FCFF très volatil ;
        - les tickers pour lesquels les états financiers sont incomplets ;
        - les sociétés dont la structure comptable ne se prête pas directement à un DCF classique.
        """
    )

    st.warning(
        "Ce projet est pédagogique. Les résultats générés ne constituent pas "
        "une recommandation d’investissement."
    )


# --------------------------------------------------
# Bas de page
# --------------------------------------------------
st.divider()

st.markdown(
    """
    <div class="disclaimer">
    Projet pédagogique développé en Python avec Streamlit, pandas, yfinance,
    openpyxl et matplotlib. Les résultats générés ne constituent pas une
    recommandation d’investissement.
    </div>
    """,
    unsafe_allow_html=True
)