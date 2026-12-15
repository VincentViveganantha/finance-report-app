"""Interface Streamlit du générateur de rapport financier.

Lancement : ``streamlit run app.py``
"""

from __future__ import annotations

import math
from collections.abc import Hashable
from typing import Any

import pandas as pd
import streamlit as st

from finance_report import rapport as moteur
from finance_report.affichage import (
    colonnes_en_dates,
    formater_montant,
    formater_nombre,
    formater_pourcentage,
    formater_prix,
    lecture_marge,
    tableau_comparaison,
)
from finance_report.catalogue import TICKERS_PAR_SECTEUR
from finance_report.controles import compter_statuts, convertir_journal_en_dataframe
from finance_report.dcf import matrice_sensibilite
from finance_report.demo import TICKER_DEMO
from finance_report.donnees import DonneesSociete, normaliser_ticker
from finance_report.erreurs import RapportFinancierError
from finance_report.graphiques import creer_football_field
from finance_report.hypotheses import (
    CLES_POIDS,
    HYPOTHESES_DCF_DEFAUT,
    HYPOTHESES_DCF_META,
    FichierHypothesesInvalide,
    Hypotheses,
    lire_hypotheses_excel,
    normaliser_hypotheses,
)

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DUREE_CACHE_SECONDES = 3600

st.set_page_config(page_title="Rapport financier", page_icon="📊", layout="wide")

st.markdown(
    """
    <style>
    .block-container { padding-top: 2rem; }
    .titre { font-size: 2.1rem; font-weight: 800; color: #102030; margin-bottom: 0; }
    .sous-titre { color: #4f5b67; margin-bottom: 1.2rem; }
    .societe { font-size: 1.5rem; font-weight: 700; margin-bottom: 0; }
    .meta { color: #6b7280; font-size: 0.9rem; }
    div[data-testid="stMetricValue"] { font-size: 1.6rem; }
    </style>
    """,
    unsafe_allow_html=True,
)


# --------------------------------------------------------------------------
# Données (mises en cache : changer une hypothèse ne relance pas Yahoo Finance)
# --------------------------------------------------------------------------


@st.cache_data(ttl=DUREE_CACHE_SECONDES, show_spinner=False)
def charger_donnees(ticker: str) -> DonneesSociete:
    return moteur.charger_donnees(ticker)


def cle_hypotheses(hypotheses: Hypotheses) -> tuple[tuple[str, Any], ...]:
    return tuple(sorted(hypotheses.items()))


@st.cache_data(ttl=DUREE_CACHE_SECONDES, show_spinner=False, max_entries=32)
def construire_excel(ticker: str, hypotheses: tuple[tuple[str, Any], ...]) -> tuple[str, bytes]:
    analyse = moteur.analyser(charger_donnees(ticker), dict(hypotheses))
    rapport = moteur.exporter_excel(analyse)
    return rapport.nom_fichier, rapport.contenu


# --------------------------------------------------------------------------
# Hypothèses DCF (barre latérale)
# --------------------------------------------------------------------------


def _cle_widget(cle: str) -> str:
    return f"hyp_{cle}"


def _valeur_widget(cle: str, valeur: Any) -> Any:
    meta = next(m for m in HYPOTHESES_DCF_META if m.cle == cle)
    if meta.type == "taux":
        return round(float(valeur) * 100, 4)
    if meta.type == "entier":
        return int(valeur)
    if meta.type == "booleen":
        return bool(valeur)
    return float(valeur)


def appliquer_hypotheses(hypotheses: Hypotheses) -> None:
    for cle, valeur in hypotheses.items():
        st.session_state[_cle_widget(cle)] = _valeur_widget(cle, valeur)


def reinitialiser_hypotheses() -> None:
    appliquer_hypotheses(HYPOTHESES_DCF_DEFAUT)
    st.session_state.pop("message_import", None)


def importer_hypotheses() -> None:
    fichier = st.session_state.get("fichier_hypotheses")
    if fichier is None:
        return
    try:
        hypotheses = lire_hypotheses_excel(fichier.getvalue())
    except FichierHypothesesInvalide as exc:
        st.session_state["message_import"] = ("error", str(exc))
        return
    appliquer_hypotheses(hypotheses)
    st.session_state["message_import"] = ("success", f"Hypothèses importées depuis {fichier.name}.")


def saisir_hypotheses() -> Hypotheses:
    for meta in HYPOTHESES_DCF_META:
        st.session_state.setdefault(_cle_widget(meta.cle), _valeur_widget(meta.cle, meta.defaut))

    saisies: Hypotheses = {}
    with st.sidebar.expander("Hypothèses DCF", expanded=False):
        st.caption("Les taux sont en %. Toute modification recalcule l'analyse instantanément.")
        for meta in HYPOTHESES_DCF_META:
            cle = _cle_widget(meta.cle)
            if meta.type == "booleen":
                saisies[meta.cle] = st.toggle(meta.libelle, key=cle, help=meta.description)
            elif meta.type == "entier":
                saisies[meta.cle] = st.number_input(
                    meta.libelle, min_value=int(meta.minimum), max_value=int(meta.maximum),
                    step=1, key=cle, help=meta.description,
                )  # fmt: skip
            elif meta.type == "decimal":
                saisies[meta.cle] = st.number_input(
                    meta.libelle, min_value=meta.minimum, max_value=meta.maximum, step=meta.pas,
                    format="%.2f", key=cle, help=meta.description,
                    disabled=meta.cle == "beta_manuel" and not st.session_state[_cle_widget("utiliser_beta_manuel")],
                )  # fmt: skip
            else:
                saisies[meta.cle] = (
                    st.number_input(
                        f"{meta.libelle} (%)",
                        min_value=meta.minimum * 100,
                        max_value=meta.maximum * 100,
                        step=meta.pas * 100,
                        format="%.2f",
                        key=cle,
                        help=meta.description,
                    )
                    / 100
                )

        somme_poids = sum(saisies[c] for c in CLES_POIDS)
        if somme_poids > 0 and abs(somme_poids - 1) > 1e-6:
            st.caption(f"Somme des poids de croissance : {somme_poids:.0%} → ramenée à 100 %.")

        st.button("Réinitialiser", on_click=reinitialiser_hypotheses, width="stretch")
        st.file_uploader(
            "Importer les hypothèses d'un rapport",
            type=["xlsx"],
            key="fichier_hypotheses",
            on_change=importer_hypotheses,
            help="Réutilise l'onglet « Hypothèses » d'un rapport généré (éventuellement modifié dans Excel).",
        )
        message = st.session_state.get("message_import")
        if message:
            (st.success if message[0] == "success" else st.error)(message[1])

    return normaliser_hypotheses(saisies)


# --------------------------------------------------------------------------
# Barre latérale : choix du ticker
# --------------------------------------------------------------------------


def choisir_ticker() -> str:
    st.sidebar.title("Paramètres")
    mode = st.sidebar.radio("Sélection", ["Liste par secteur", "Saisie libre"], horizontal=True)
    if mode == "Liste par secteur":
        secteur = st.sidebar.selectbox("Secteur", list(TICKERS_PAR_SECTEUR))
        societes = TICKERS_PAR_SECTEUR[secteur]
        return societes[st.sidebar.selectbox("Société", list(societes))]

    saisie = st.sidebar.text_input(
        "Ticker Yahoo Finance",
        placeholder="MC.PA, AAPL, SIE.DE…",
        help=f"Format Yahoo Finance. « {TICKER_DEMO} » charge une société fictive (hors ligne).",
    )
    return saisie.strip().upper()


# --------------------------------------------------------------------------
# Affichage d'une analyse
# --------------------------------------------------------------------------


def afficher_erreur(exc: Exception) -> None:
    if isinstance(exc, RapportFinancierError):
        st.error(str(exc))
    else:
        st.error("Une erreur inattendue est survenue pendant l'analyse.")
        with st.expander("Détail technique"):
            st.exception(exc)


def tableau_sensibilite(analyse: moteur.Analyse) -> pd.io.formats.style.Styler:
    matrice = matrice_sensibilite(analyse.dcf.parametres)
    matrice.index = [f"WACC {formater_pourcentage(w, 2)}" for w in matrice.index]
    matrice.columns = [f"g∞ {formater_pourcentage(g, 2)}" for g in matrice.columns]
    prix = analyse.dcf.parametres.prix_actuel
    style = matrice.style.format(lambda v: formater_nombre(v), na_rep="n.d.")
    if prix:
        style = style.background_gradient(cmap="RdYlGn", axis=None, vmin=prix * 0.6, vmax=prix * 1.4)
    return style


def afficher_analyse(analyse: moteur.Analyse, hypotheses: Hypotheses) -> None:
    p, m = analyse.dcf.parametres, analyse.donnees.marche
    devise = m.devise

    dernier_exercice = analyse.donnees.etats.compte_resultat.columns[0]
    exercice = dernier_exercice.strftime("%Y") if hasattr(dernier_exercice, "strftime") else str(dernier_exercice)
    st.markdown(f"<div class='societe'>{m.nom or m.ticker}</div>", unsafe_allow_html=True)
    details = [m.ticker, m.secteur, f"cotation en {devise}" if devise else None, f"dernier exercice {exercice}"]
    st.markdown(f"<div class='meta'>{' · '.join(d for d in details if d)}</div>", unsafe_allow_html=True)
    st.write("")

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Prix de marché", formater_prix(p.prix_actuel, devise))
    c2.metric(
        "Valeur DCF / action",
        formater_prix(p.prix_cible, devise),
        delta=formater_pourcentage(p.marge_securite, signe=True) if math.isfinite(p.marge_securite) else None,
        help="Marge de sécurité = valeur DCF / prix de marché − 1",
    )
    c3.metric(
        "WACC",
        formater_pourcentage(p.wacc, 2),
        help=f"Coût des fonds propres {formater_pourcentage(p.cout_fonds_propres, 2)}, bêta {p.beta:.2f}",
    )
    c4.metric(
        "Croissance retenue",
        formater_pourcentage(p.g_final, 2),
        help=f"Croissance perpétuelle {formater_pourcentage(p.g_perp, 2)}",
    )
    c5.metric("Fiabilité DCF", f"{p.score_fiabilite}/100", help=p.niveau_fiabilite)

    statuts = compter_statuts(analyse.journal)
    lecture = lecture_marge(p.marge_securite)
    if p.score_fiabilite < 60:
        st.warning(f"**{lecture}** — fiabilité {p.niveau_fiabilite.lower()} : interpréter avec prudence.")
    else:
        st.info(f"**{lecture}** (fiabilité {p.niveau_fiabilite.lower()}).")
    if statuts["Erreur"] or statuts["Manquant"]:
        st.caption(
            f"Contrôle qualité : {statuts['Erreur']} erreur(s), {statuts['Manquant']} donnée(s) manquante(s), "
            f"{statuts['Attention']} point(s) d'attention — voir l'onglet Contrôles."
        )

    try:
        nom_fichier, contenu = construire_excel(analyse.ticker, cle_hypotheses(hypotheses))
        st.download_button(
            "Télécharger le rapport Excel", data=contenu, file_name=nom_fichier, mime=MIME_XLSX,
            type="primary", icon=":material/download:",
        )  # fmt: skip
    except PermissionError:
        st.error("Impossible d'écrire le rapport Excel : vérifiez les droits d'écriture.")
    except Exception as exc:  # noqa: BLE001 - affiché à l'utilisateur
        afficher_erreur(exc)

    onglets = st.tabs(["Valorisation", "Ratios", "FCFF", "Contrôles", "États financiers"])

    with onglets[0]:
        gauche, droite = st.columns([3, 2])
        with gauche:
            figure = creer_football_field(
                analyse.fourchettes, f"Football field - {m.ticker}", p.prix_actuel, p.prix_cible, devise
            )
            if figure is not None:
                st.pyplot(figure, clear_figure=True)
            st.markdown("**Sensibilité du prix cible** (WACC × croissance perpétuelle)")
            st.dataframe(tableau_sensibilite(analyse), width="stretch")
        with droite:
            synthese = pd.DataFrame(
                {
                    "Indicateur": [
                        "FCFF retenu", "Méthode FCF", "Valeur d'entreprise", "Dette nette",
                        "Valeur des fonds propres", "Taux sans risque", "Coût des fonds propres",
                        "Coût de la dette (avant impôt)", "Taux d'impôt", "g historique",
                        "g consensus", "g fondamental", "g pondéré (avant plafond)",
                    ],
                    "Valeur": [
                        formater_montant(p.fcf_actuel, m.devise_etats), p.methode_fcf,
                        formater_montant(p.valeur_entreprise, m.devise_etats),
                        formater_montant(p.dette_nette, m.devise_etats),
                        formater_montant(p.valeur_fonds_propres, m.devise_etats),
                        f"{formater_pourcentage(p.taux_sans_risque, 2)} ({p.source_taux_sans_risque})",
                        formater_pourcentage(p.cout_fonds_propres, 2),
                        formater_pourcentage(p.cout_dette, 2), formater_pourcentage(p.taux_impot, 1),
                        formater_pourcentage(p.g_historique, 1), formater_pourcentage(p.g_consensus, 1),
                        formater_pourcentage(p.g_fondamentale, 1), formater_pourcentage(p.g_brut, 1),
                    ],
                }
            )  # fmt: skip
            st.dataframe(synthese, hide_index=True, width="stretch")
            if p.wacc_corrige:
                st.warning("Le WACC calculé était inférieur à la croissance perpétuelle : il a été relevé.")

    with onglets[1]:
        for nom, df in analyse.ratios.items():
            st.markdown(f"**{nom}**")
            st.dataframe(colonnes_en_dates(df).style.format(formater_nombre, na_rep="n.d."), width="stretch")

    with onglets[2]:
        df_fcff = colonnes_en_dates(analyse.dcf.df_fcff)
        taux = pd.IndexSlice[[i for i in df_fcff.index if "impôt" in str(i)], :]
        st.dataframe(
            df_fcff.style.format(lambda v: formater_montant(v)).format(
                lambda v: formater_pourcentage(v, 1), subset=taux
            ),
            width="stretch",
        )
        st.caption("FCFF = EBIT × (1 − taux d'impôt) + D&A − Capex − variation du BFR")

    with onglets[3]:
        journal = convertir_journal_en_dataframe(analyse.journal)
        filtre = st.multiselect(
            "Statuts", ["Erreur", "Manquant", "Attention", "OK"], default=["Erreur", "Manquant", "Attention"]
        )
        st.dataframe(journal[journal["Statut"].isin(filtre)], hide_index=True, width="stretch")

    with onglets[4]:
        etats = analyse.donnees.etats
        for titre, df in (
            ("Compte de résultat", etats.compte_resultat),
            ("Bilan", etats.bilan),
            ("Flux de trésorerie", etats.flux_tresorerie),
        ):
            with st.expander(titre):
                st.dataframe(colonnes_en_dates(df).style.format(lambda v: formater_montant(v)), width="stretch")


def onglet_analyse(ticker: str, hypotheses: Hypotheses) -> None:
    gauche, droite = st.columns([4, 1])
    gauche.text_input("Ticker sélectionné", value=ticker, disabled=True, label_visibility="collapsed")
    if droite.button("Analyser", type="primary", width="stretch"):
        try:
            st.session_state["ticker_actif"] = normaliser_ticker(ticker)
        except RapportFinancierError as exc:
            st.warning(str(exc))

    ticker_actif = st.session_state.get("ticker_actif")
    if not ticker_actif:
        st.info(
            "Choisissez une société dans la barre latérale puis cliquez sur **Analyser**. "
            f"Saisissez « {TICKER_DEMO} » pour essayer l'application sans connexion."
        )
        return

    try:
        with st.spinner(f"Récupération des données de {ticker_actif}…"):
            donnees = charger_donnees(ticker_actif)
        analyse = moteur.analyser(donnees, hypotheses)
    except Exception as exc:  # noqa: BLE001 - affiché à l'utilisateur
        afficher_erreur(exc)
        return

    afficher_analyse(analyse, hypotheses)


def onglet_comparaison(hypotheses: Hypotheses) -> None:
    st.caption("Compare les indicateurs clés de plusieurs sociétés avec les hypothèses DCF courantes.")
    catalogue = {libelle: t for societes in TICKERS_PAR_SECTEUR.values() for libelle, t in societes.items()}
    choix = st.multiselect("Sociétés", list(catalogue), max_selections=8, placeholder="Choisir dans la liste")
    autres = st.text_input("Autres tickers (séparés par des virgules)", placeholder="ASML.AS, SAP.DE")
    tickers = list(
        dict.fromkeys([catalogue[c] for c in choix] + [t.strip().upper() for t in autres.split(",") if t.strip()])
    )

    if st.button("Comparer", type="primary", disabled=len(tickers) < 1):
        st.session_state["tickers_compares"] = tickers
    tickers = st.session_state.get("tickers_compares", [])
    if not tickers:
        return

    analyses, erreurs = [], []
    progression = st.progress(0.0)
    for i, ticker in enumerate(tickers, start=1):
        try:
            analyses.append(moteur.analyser(charger_donnees(ticker), hypotheses))
        except Exception as exc:  # noqa: BLE001 - affiché à l'utilisateur
            erreurs.append(f"{ticker} : {exc}")
        progression.progress(i / len(tickers))
    progression.empty()

    for erreur in erreurs:
        st.warning(erreur)
    if not analyses:
        return

    tableau = tableau_comparaison(analyses)
    pourcentages: list[Hashable] = ["Marge de sécurité", "WACC", "g retenu"]
    nombres: list[Hashable] = [c for c in tableau.columns if tableau[c].dtype.kind == "f"]
    style = (
        tableau.style.format(formater_nombre, subset=nombres)
        .format(lambda v: formater_pourcentage(v, 1), subset=pourcentages)
        .background_gradient(cmap="RdYlGn", subset=["Marge de sécurité"], vmin=-0.5, vmax=0.5)
    )
    st.dataframe(style, width="stretch")
    marges = tableau["Marge de sécurité"].dropna() * 100
    if not marges.empty:
        st.markdown("**Marge de sécurité DCF (%)**")
        st.bar_chart(marges, horizontal=True)
    st.caption("Les montants ne sont comparables qu'entre sociétés cotant dans la même devise.")


def onglet_methodologie() -> None:
    st.markdown(
        """
        **Ratios** — rentabilité (ROE et ROA sur moyennes bilancielles), patrimoine,
        structure financière, rotation (stocks et créances moyens, délais en jours) et
        équilibre financier. Les libellés yfinance alternatifs sont gérés et chaque
        approximation est tracée dans l'onglet *Contrôle Données*.

        **FCFF** — `EBIT × (1 − t) + D&A − Capex − ΔBFR`. Le flux normatif est la médiane des
        FCFF positifs ; à défaut, le Free Cash Flow publié par Yahoo Finance.

        **WACC** — CAPM (taux sans risque + bêta × prime de risque) et coût de la dette après
        impôt, pondérés par la capitalisation boursière et la dette financière. Le WACC est
        toujours maintenu au-dessus de la croissance perpétuelle.

        **Croissance** — moyenne pondérée du CAGR historique, du consensus long terme et de la
        croissance fondamentale (ROE × rétention), plafonnée. Une composante indisponible est
        exclue et les poids restants renormalisés.

        **Valeur** — projection explicite + valeur terminale de Gordon-Shapiro, moins la dette
        nette, divisée par le nombre d'actions (convertie dans la devise de cotation si besoin).
        Un score de fiabilité sur 100 synthétise la qualité des flux et des hypothèses.
        """
    )
    st.warning(
        "Limites : données publiques Yahoo Finance parfois incomplètes ; DCF peu adapté aux "
        "banques et assurances, aux sociétés déficitaires ou à FCFF très volatil. "
        "Les résultats ne constituent pas une recommandation d'investissement."
    )


# --------------------------------------------------------------------------
# Page
# --------------------------------------------------------------------------

ticker = choisir_ticker()
hypotheses = saisir_hypotheses()

st.markdown("<div class='titre'>Analyse financière & valorisation DCF</div>", unsafe_allow_html=True)
st.markdown(
    "<div class='sous-titre'>Ratios, FCFF et DCF à partir des données Yahoo Finance, "
    "avec export Excel auditable (formules, sensibilité, dashboard).</div>",
    unsafe_allow_html=True,
)

tab_analyse, tab_comparaison, tab_methodo = st.tabs(["Analyse", "Comparaison", "Méthodologie & limites"])
with tab_analyse:
    onglet_analyse(ticker, hypotheses)
with tab_comparaison:
    onglet_comparaison(hypotheses)
with tab_methodo:
    onglet_methodologie()
