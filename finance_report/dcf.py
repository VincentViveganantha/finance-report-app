"""Valorisation par actualisation des flux de trésorerie disponibles (DCF).

Étapes :

1. reconstruction du FCFF historique (EBIT × (1 − t) + D&A − Capex − ΔBFR) ;
2. choix d'un flux normatif et diagnostic de sa fiabilité ;
3. coût du capital (CAPM + coût de la dette après impôt → WACC) ;
4. croissance explicite pondérée (historique, consensus, fondamentale), plafonnée ;
5. projection, valeur terminale de Gordon-Shapiro, passage à la valeur par action.

Toutes les fonctions sont pures (aucun accès réseau) : elles consomment des
:class:`~finance_report.donnees.EtatsFinanciers` et
:class:`~finance_report.donnees.DonneesMarche`.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Any

import numpy as np
import pandas as pd

from finance_report.controles import Journal, Statut, ajouter_controle
from finance_report.donnees import DonneesMarche, EtatsFinanciers
from finance_report.extraction import obtenir_premiere_ligne_disponible, valeur_recente
from finance_report.hypotheses import Hypotheses, normaliser_hypotheses

SUFFIXES_ZONE_EURO = (
    ".PA", ".DE", ".F", ".AS", ".BR", ".MI", ".MC", ".LS", ".VI", ".HE", ".IR", ".AT",
)  # fmt: skip

ECART_MINIMAL_WACC_G = 0.01
"""Écart imposé entre WACC et croissance perpétuelle si WACC ≤ g."""


# ---------------------------------------------------------------------------
# Briques de calcul
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class ValorisationDCF:
    """Résultat d'une actualisation pour un jeu (FCF, g, WACC, g∞) donné."""

    flux_projetes: list[float]
    facteurs_actualisation: list[float]
    flux_actualises: list[float]
    somme_flux_actualises: float
    valeur_terminale: float
    valeur_terminale_actualisee: float
    valeur_entreprise: float
    valeur_fonds_propres: float
    prix_par_action: float
    """Valeur par action, exprimée dans la devise de cotation."""


def valoriser_dcf(
    fcf: float,
    g: float,
    wacc: float,
    g_perp: float,
    horizon: int,
    dette_nette: float,
    nb_actions: float | None,
    taux_change: float = 1.0,
) -> ValorisationDCF:
    """Actualise ``horizon`` années de flux croissant à ``g`` puis une valeur terminale.

    Lève ``ValueError`` si ``wacc <= g_perp`` (modèle de Gordon-Shapiro invalide).
    """
    if not wacc > g_perp:
        raise ValueError(f"Le WACC ({wacc:.2%}) doit être supérieur à g perpétuel ({g_perp:.2%}).")

    flux = [fcf * (1 + g) ** annee for annee in range(1, horizon + 1)]
    facteurs = [1 / (1 + wacc) ** annee for annee in range(1, horizon + 1)]
    actualises = [f * a for f, a in zip(flux, facteurs, strict=True)]

    valeur_terminale = fcf * (1 + g) ** horizon * (1 + g_perp) / (wacc - g_perp)
    valeur_terminale_actualisee = valeur_terminale / (1 + wacc) ** horizon

    valeur_entreprise = sum(actualises) + valeur_terminale_actualisee
    valeur_fonds_propres = valeur_entreprise - dette_nette

    prix = valeur_fonds_propres / nb_actions * taux_change if nb_actions and nb_actions > 0 else math.nan

    return ValorisationDCF(
        flux_projetes=flux,
        facteurs_actualisation=facteurs,
        flux_actualises=actualises,
        somme_flux_actualises=sum(actualises),
        valeur_terminale=valeur_terminale,
        valeur_terminale_actualisee=valeur_terminale_actualisee,
        valeur_entreprise=valeur_entreprise,
        valeur_fonds_propres=valeur_fonds_propres,
        prix_par_action=prix,
    )


def grille_sensibilite(
    centre: float, pas: float = 0.005, nb_pas: int = 2, plancher: float | None = None
) -> list[float]:
    """Valeurs centrées sur ``centre`` : ``centre ± k × pas`` pour k = 0..nb_pas."""
    valeurs = [centre + k * pas for k in range(-nb_pas, nb_pas + 1)]
    if plancher is not None:
        valeurs = [max(plancher, v) for v in valeurs]
    return valeurs


def taux_actualisation_sensibilite(wacc: float) -> list[float]:
    """Grille de WACC utilisée par la table de sensibilité (Excel et application)."""
    return grille_sensibilite(wacc, plancher=0.001)


def croissances_sensibilite(g_perp: float) -> list[float]:
    """Grille de croissance perpétuelle utilisée par la table de sensibilité."""
    return grille_sensibilite(g_perp)


# ---------------------------------------------------------------------------
# FCFF et diagnostics (logique historique du modèle, inchangée)
# ---------------------------------------------------------------------------


def calculer_fcff_historique(
    is_stmt: pd.DataFrame,
    bs_stmt: pd.DataFrame,
    cf_stmt: pd.DataFrame,
    hypotheses: Hypotheses | None = None,
    journal: Journal | None = None,
) -> tuple[pd.DataFrame, pd.Series, float, str]:
    """
    Calcule un FCFF analytique historique :

        FCFF = EBIT * (1 - T) + D&A - Capex - Variation BFR

    Retourne :
        - df_fcff : tableau détaillé des composantes du FCFF
        - fcff_reference : série utilisée pour le calcul du g historique
        - fcf_retenu : flux retenu comme base de projection DCF
        - methode_fcf : description de la méthode retenue
    """

    hypotheses = normaliser_hypotheses(hypotheses)

    # EBIT
    ebit = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=["EBIT", "Operating Income", "Operating Income or Loss"],
        journal=journal,
        categorie="Compte de Résultat",
        element="EBIT",
    )[0]

    # Impôt effectif
    tax_provision = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=["Tax Provision", "Income Tax Expense"],
        journal=journal,
        categorie="Compte de Résultat",
        element="Impôt",
    )[0]

    pretax_income = obtenir_premiere_ligne_disponible(
        df=is_stmt,
        noms_lignes=["Pretax Income", "Income Before Tax"],
        journal=journal,
        categorie="Compte de Résultat",
        element="Résultat avant impôt",
    )[0]

    taux_impot_effectif = tax_provision / pretax_income
    taux_impot_effectif = taux_impot_effectif.replace([np.inf, -np.inf], np.nan)

    taux_impot_retenu = taux_impot_effectif.copy()
    taux_impot_retenu = taux_impot_retenu.where(
        (taux_impot_retenu >= 0) & (taux_impot_retenu <= 0.35), hypotheses["taux_impot_normalise"]
    )

    nopat = ebit * (1 - taux_impot_retenu)

    # D&A
    amortissements = obtenir_premiere_ligne_disponible(
        df=cf_stmt,
        noms_lignes=[
            "Depreciation And Amortization",
            "Depreciation Amortization Depletion",
            "Reconciled Depreciation",
            "Depreciation",
        ],
        journal=journal,
        categorie="Cash Flow",
        element="Amortissements",
    )[0].abs()

    # Capex
    capex = obtenir_premiere_ligne_disponible(
        df=cf_stmt,
        noms_lignes=["Capital Expenditure", "Capital Expenditures", "Purchase Of PPE"],
        journal=journal,
        categorie="Cash Flow",
        element="Capex",
    )[0].abs()

    # BFR opérationnel = stocks + créances clients - dettes fournisseurs
    stocks = obtenir_premiere_ligne_disponible(
        df=bs_stmt, noms_lignes=["Inventory", "Inventories"], journal=journal, categorie="Bilan", element="Stocks"
    )[0]

    creances = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=["Accounts Receivable", "Receivables", "Accounts Receivable Net", "Net Receivables"],
        journal=journal,
        categorie="Bilan",
        element="Créances clients",
    )[0]

    fournisseurs = obtenir_premiere_ligne_disponible(
        df=bs_stmt,
        noms_lignes=["Accounts Payable", "Payables", "Accounts Payable And Accrued Expense"],
        journal=journal,
        categorie="Bilan",
        element="Dettes fournisseurs",
    )[0]

    bfr_operationnel = stocks + creances - fournisseurs

    # yfinance présente généralement les colonnes de la plus récente à la plus ancienne.
    # ΔBFR = BFR année N - BFR année N-1
    variation_bfr = bfr_operationnel - bfr_operationnel.shift(-1)

    fcff_analytique = nopat + amortissements - capex - variation_bfr

    # FCF yfinance en comparaison / fallback
    fcf_yfinance = obtenir_premiere_ligne_disponible(
        df=cf_stmt,
        noms_lignes=["Free Cash Flow"],
        journal=journal,
        categorie="Cash Flow",
        element="Free Cash Flow yfinance",
    )[0]

    fcff_valides = fcff_analytique.dropna()
    fcff_positifs = fcff_valides[fcff_valides > 0]

    if len(fcff_positifs) >= 2:
        fcf_retenu = float(fcff_positifs.median())
        fcff_reference = fcff_analytique
        methode_fcf = "FCFF analytique médian positif"

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="FCFF retenu",
                statut="OK",
                message="Le FCFF retenu est la médiane des FCFF analytiques positifs.",
                impact="",
            )

    else:
        fcf_yfinance_valides = fcf_yfinance.dropna()
        fcf_yfinance_positifs = fcf_yfinance_valides[fcf_yfinance_valides > 0]

        if len(fcf_yfinance_positifs) >= 2:
            fcf_retenu = float(fcf_yfinance_positifs.median())
            fcff_reference = fcf_yfinance
            methode_fcf = "Free Cash Flow yfinance médian positif"

            if journal is not None:
                ajouter_controle(
                    journal=journal,
                    categorie="DCF",
                    element="FCFF retenu",
                    statut="Attention",
                    message="FCFF analytique insuffisant ; utilisation de la médiane des Free Cash Flow yfinance positifs.",
                    impact="Le DCF repose sur un proxy de FCF, pas sur un FCFF reconstruit.",
                )

        elif len(fcf_yfinance_valides) >= 1:
            fcf_retenu = float(fcf_yfinance_valides.iloc[0])
            fcff_reference = fcf_yfinance
            methode_fcf = "Dernier Free Cash Flow yfinance disponible"

            if journal is not None:
                ajouter_controle(
                    journal=journal,
                    categorie="DCF",
                    element="FCFF retenu",
                    statut="Attention",
                    message="FCFF analytique insuffisant ; utilisation du dernier Free Cash Flow yfinance disponible.",
                    impact="Le flux retenu peut être sensible à une année exceptionnelle.",
                )

        else:
            fcf_retenu = np.nan
            fcff_reference = fcff_analytique
            methode_fcf = "Aucun FCF exploitable"

            if journal is not None:
                ajouter_controle(
                    journal=journal,
                    categorie="DCF",
                    element="FCFF retenu",
                    statut="Erreur",
                    message="Aucun FCFF ou Free Cash Flow exploitable n'a été trouvé.",
                    impact="Le DCF n'est pas fiable.",
                )

    df_fcff = pd.DataFrame(
        {
            "EBIT": ebit,
            "Taux d'impôt retenu": taux_impot_retenu,
            "NOPAT": nopat,
            "Amortissements": amortissements,
            "Capex": capex,
            "Stocks": stocks,
            "Créances clients": creances,
            "Dettes fournisseurs": fournisseurs,
            "BFR opérationnel": bfr_operationnel,
            "Variation BFR": variation_bfr,
            "FCFF analytique": fcff_analytique,
            "Free Cash Flow yfinance": fcf_yfinance,
        }
    ).T

    return df_fcff, fcff_reference, fcf_retenu, methode_fcf


def analyser_fiabilite_flux_fcf(
    fcf_series: pd.Series,
    fcf_retenu: float,
    methode_fcf: str,
    journal: Journal | None = None,
) -> dict[str, Any]:
    """
    Analyse la qualité de la série de FCFF/FCF utilisée pour le DCF.

    Contrôles :
    - nombre de périodes exploitables ;
    - nombre de flux positifs ;
    - présence de flux négatifs ou nuls ;
    - volatilité du flux ;
    - méthode utilisée pour retenir le flux de départ.
    """
    serie = pd.Series(fcf_series).dropna().astype(float)

    diagnostic = {
        "nb_observations": len(serie),
        "nb_positifs": 0,
        "nb_non_positifs": 0,
        "part_non_positifs": np.nan,
        "moyenne": np.nan,
        "mediane": np.nan,
        "ecart_type": np.nan,
        "coefficient_variation": np.nan,
        "fcf_retenu": fcf_retenu,
        "methode_fcf": methode_fcf,
    }

    if len(serie) == 0:
        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Série FCFF",
                statut="Erreur",
                message="Aucune série de FCFF/FCF exploitable n'est disponible.",
                impact="Le DCF n'est pas fiable.",
            )
        return diagnostic

    nb_positifs = int((serie > 0).sum())
    nb_non_positifs = int((serie <= 0).sum())

    moyenne = serie.mean()
    mediane = serie.median()
    ecart_type = serie.std()

    coefficient_variation = ecart_type / abs(mediane) if pd.notna(mediane) and abs(mediane) > 0 else np.nan

    diagnostic.update(
        {
            "nb_positifs": nb_positifs,
            "nb_non_positifs": nb_non_positifs,
            "part_non_positifs": nb_non_positifs / len(serie),
            "moyenne": moyenne,
            "mediane": mediane,
            "ecart_type": ecart_type,
            "coefficient_variation": coefficient_variation,
        }
    )

    if journal is not None:
        if len(serie) < 3:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Historique FCFF",
                statut="Attention",
                message=f"Seulement {len(serie)} période(s) de FCFF/FCF exploitable(s).",
                impact="La normalisation du flux est moins robuste.",
            )

        if nb_non_positifs > 0:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="FCFF négatifs ou nuls",
                statut="Attention",
                message=f"{nb_non_positifs} période(s) présentent un FCFF/FCF négatif ou nul.",
                impact="Le profil de génération de cash-flow est moins stable.",
            )

        if pd.notna(coefficient_variation):
            statut: Statut
            if coefficient_variation >= 1:
                statut = "Attention"
                message = f"Volatilité très élevée du FCFF : coefficient de variation de {coefficient_variation:.2f}."
                impact = "Le FCFF retenu peut être très sensible au choix de normalisation."
            elif coefficient_variation >= 0.5:
                statut = "Attention"
                message = f"Volatilité élevée du FCFF : coefficient de variation de {coefficient_variation:.2f}."
                impact = "Le DCF doit être interprété avec prudence."
            else:
                statut = "OK"
                message = f"Volatilité du FCFF contenue : coefficient de variation de {coefficient_variation:.2f}."
                impact = ""

            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Volatilité FCFF",
                statut=statut,
                message=message,
                impact=impact,
            )

        if "yfinance" in str(methode_fcf).lower() or "dernier" in str(methode_fcf).lower():
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Méthode FCF retenu",
                statut="Attention",
                message=f"Méthode utilisée : {methode_fcf}.",
                impact="Le flux retenu repose sur un proxy ou sur une année isolée.",
            )

    return diagnostic


def securiser_wacc_g_perpetuel(
    wacc: float, g_perp: float, journal: Journal | None = None
) -> tuple[float, float, float, bool]:
    """
    Vérifie que WACC > croissance perpétuelle.

    Si WACC <= g perpétuel, le modèle de Gordon-Shapiro devient invalide.
    Dans ce cas, on corrige le WACC utilisé en le positionnant à g_perp + 1%.
    """
    wacc_initial = wacc
    g_perp_initial = g_perp

    if pd.isna(wacc) or pd.isna(g_perp):
        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="WACC / croissance perpétuelle",
                statut="Erreur",
                message="WACC ou croissance perpétuelle indisponible.",
                impact="La valeur terminale n'est pas fiable.",
            )

        return wacc, g_perp, np.nan, False

    if wacc <= g_perp:
        wacc_corrige = g_perp + ECART_MINIMAL_WACC_G
        spread = wacc_corrige - g_perp

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="WACC / croissance perpétuelle",
                statut="Erreur",
                message=(
                    f"WACC initial ({wacc_initial:.2%}) inférieur ou égal à la croissance perpétuelle "
                    f"({g_perp_initial:.2%}). WACC corrigé à {wacc_corrige:.2%}."
                ),
                impact="Le DCF initial était mathématiquement invalide ; la correction évite une valeur terminale incohérente.",
            )

        return wacc_corrige, g_perp, spread, True

    spread = wacc - g_perp

    if journal is not None:
        if spread < 0.015:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Spread WACC - g perpétuel",
                statut="Attention",
                message=f"Spread faible entre WACC et croissance perpétuelle : {spread:.2%}.",
                impact="La valeur terminale peut être très sensible aux hypothèses.",
            )
        else:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Spread WACC - g perpétuel",
                statut="OK",
                message=f"Spread WACC - croissance perpétuelle satisfaisant : {spread:.2%}.",
                impact="",
            )

    return wacc, g_perp, spread, False


def evaluer_fiabilite_dcf(
    diagnostic_flux: dict[str, Any],
    wacc: float,
    g_perp: float,
    g_final: float,
    hypotheses: Hypotheses,
    methode_fcf: str,
    journal: Journal | None = None,
) -> dict[str, Any]:
    """
    Produit un score de fiabilité DCF sur 100.

    Le score tient compte :
    - du nombre de périodes de FCFF/FCF ;
    - de la présence de flux négatifs ;
    - de la volatilité des flux ;
    - de la méthode de FCF retenue ;
    - du spread WACC - croissance perpétuelle ;
    - du plafonnement éventuel de la croissance explicite.
    """
    score = 100

    nb_obs = diagnostic_flux.get("nb_observations", 0)
    nb_positifs = diagnostic_flux.get("nb_positifs", 0)
    part_non_positifs = diagnostic_flux.get("part_non_positifs", np.nan)
    cv = diagnostic_flux.get("coefficient_variation", np.nan)

    if nb_obs < 3:
        score -= 20

    if nb_positifs < 2:
        score -= 25

    if pd.notna(part_non_positifs) and part_non_positifs > 0:
        score -= min(25, part_non_positifs * 40)

    if pd.notna(cv):
        if cv >= 1:
            score -= 25
        elif cv >= 0.5:
            score -= 15
        elif cv >= 0.3:
            score -= 5

    methode_minuscule = str(methode_fcf).lower()

    if "dernier" in methode_minuscule:
        score -= 25
    elif "yfinance" in methode_minuscule:
        score -= 15

    spread = wacc - g_perp

    if spread <= 0:
        score -= 40
    elif spread < 0.015:
        score -= 25
    elif spread < 0.025:
        score -= 10

    plafond_croissance = hypotheses.get("plafond_croissance", 0.05)

    if abs(g_final - plafond_croissance) < 0.0001:
        score -= 5

        if journal is not None:
            ajouter_controle(
                journal=journal,
                categorie="DCF",
                element="Croissance explicite",
                statut="Attention",
                message="Le taux de croissance retenu atteint le plafond défini dans les hypothèses.",
                impact="La valorisation dépend d'une hypothèse de croissance déjà plafonnée.",
            )

    score = max(0, min(100, round(score, 0)))

    statut: Statut
    if score >= 80:
        niveau = "Élevée"
        statut = "OK"
    elif score >= 60:
        niveau = "Moyenne"
        statut = "Attention"
    elif score >= 40:
        niveau = "Faible"
        statut = "Attention"
    else:
        niveau = "Très faible"
        statut = "Erreur"

    if journal is not None:
        ajouter_controle(
            journal=journal,
            categorie="DCF",
            element="Fiabilité DCF",
            statut=statut,
            message=f"Niveau de fiabilité DCF : {niveau} — score {score}/100.",
            impact="Ce score synthétise la robustesse des flux, des hypothèses terminales et de la méthode de FCF retenue.",
        )

    return {"score": score, "niveau": niveau, "spread_wacc_gperp": spread}


# ---------------------------------------------------------------------------
# Coût du capital et croissance
# ---------------------------------------------------------------------------


def determiner_taux_sans_risque(
    marche: DonneesMarche, hypotheses: Hypotheses, journal: Journal | None = None
) -> tuple[float, str]:
    """Taux sans risque : proxy européen pour la zone euro, ^TNX sinon."""
    if marche.ticker.upper().endswith(SUFFIXES_ZONE_EURO):
        return float(hypotheses["rf_europe"]), "Hypothèse zone euro"

    if marche.taux_sans_risque_us is not None:
        return marche.taux_sans_risque_us, "Taux US 10 ans (^TNX)"

    if journal is not None:
        ajouter_controle(
            journal,
            "DCF",
            "Taux sans risque",
            "Attention",
            "Taux US 10 ans (^TNX) indisponible ; utilisation de l'hypothèse par défaut.",
            "Le coût des fonds propres repose sur une valeur par défaut.",
        )
    return float(hypotheses["rf_us_defaut"]), "Hypothèse US par défaut"


def calculer_croissance_historique(serie_fcf: pd.Series) -> float | None:
    """CAGR entre le plus ancien et le plus récent flux disponibles (tous deux > 0)."""
    serie = serie_fcf.dropna().astype(float)
    if len(serie) < 2:
        return None
    recent, ancien = float(serie.iloc[0]), float(serie.iloc[-1])
    if recent <= 0 or ancien <= 0:
        return None
    return float((recent / ancien) ** (1 / (len(serie) - 1)) - 1)


def calculer_croissance_fondamentale(etats: EtatsFinanciers) -> float | None:
    """g = taux de rétention × ROE (dernier exercice), borné à 0 au minimum."""
    resultat_net = valeur_recente(etats.compte_resultat, "Net Income")
    fonds_propres = valeur_recente(etats.bilan, "Stockholders Equity")
    if math.isnan(resultat_net) or math.isnan(fonds_propres):
        return None

    dividendes = valeur_recente(etats.flux_tresorerie, "Cash Dividends Paid")
    dividendes = 0.0 if math.isnan(dividendes) else abs(dividendes)

    taux_distribution = dividendes / resultat_net if resultat_net > 0 else 0.0
    roe = resultat_net / fonds_propres if fonds_propres > 0 else 0.0
    return max(0.0, (1 - taux_distribution) * roe)


def ponderer_croissances(
    composantes: dict[str, tuple[float | None, float]],
    repli: float,
    journal: Journal | None = None,
) -> float:
    """Moyenne pondérée des composantes disponibles.

    ``composantes`` associe un libellé à ``(valeur, poids)``. Les composantes
    indisponibles sont exclues et les poids restants renormalisés, plutôt que
    de remplacer la donnée manquante par une valeur arbitraire.
    """
    disponibles = {k: (v, p) for k, (v, p) in composantes.items() if v is not None and p > 0}
    manquantes = [k for k, (v, p) in composantes.items() if v is None and p > 0]

    if journal is not None and manquantes:
        ajouter_controle(
            journal,
            "DCF",
            "Croissance explicite",
            "Attention",
            f"Composante(s) indisponible(s) : {', '.join(manquantes)}. "
            "Les poids des composantes restantes sont renormalisés.",
            "Le g pondéré repose sur moins de sources que prévu.",
        )

    somme_poids = sum(p for _, p in disponibles.values())
    if somme_poids <= 0:
        if journal is not None:
            ajouter_controle(
                journal,
                "DCF",
                "Croissance explicite",
                "Erreur",
                "Aucune estimation de croissance disponible ; "
                "la croissance perpétuelle est utilisée sur l'horizon explicite.",
                "La projection explicite est purement conventionnelle.",
            )
        return repli

    return sum(v * p for v, p in disponibles.values() if v is not None) / somme_poids


def calculer_dette_nette(bilan: pd.DataFrame, journal: Journal | None = None) -> float:
    """Dette nette du dernier exercice : « Net Debt », sinon dette totale − trésorerie."""
    dette_nette = valeur_recente(bilan, "Net Debt")
    if not math.isnan(dette_nette):
        return dette_nette

    dette = valeur_recente(bilan, "Total Debt")
    tresorerie = valeur_recente(bilan, "Cash And Cash Equivalents")
    if math.isnan(tresorerie):
        tresorerie = valeur_recente(bilan, "Cash Cash Equivalents And Short Term Investments")

    if math.isnan(dette) and math.isnan(tresorerie):
        if journal is not None:
            ajouter_controle(
                journal,
                "DCF",
                "Dette nette",
                "Manquant",
                "Ni la dette nette, ni la dette totale, ni la trésorerie ne sont disponibles.",
                "La dette nette est supposée nulle : le prix cible peut être surestimé.",
            )
        return 0.0

    dette_nette = (0.0 if math.isnan(dette) else dette) - (0.0 if math.isnan(tresorerie) else tresorerie)
    if journal is not None:
        ajouter_controle(
            journal,
            "DCF",
            "Dette nette",
            "Attention",
            "Ligne « Net Debt » absente : dette nette calculée comme dette totale − trésorerie.",
            "Une trésorerie nette positive (dette nette négative) augmente la valeur des fonds propres.",
        )
    return dette_nette


# ---------------------------------------------------------------------------
# Modèle complet
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class ParametresDCF:
    """Hypothèses retenues et résultats principaux du DCF."""

    horizon: int
    fcf_actuel: float
    methode_fcf: str
    g_historique: float | None
    g_consensus: float | None
    g_fondamentale: float | None
    g_brut: float
    g_final: float
    g_perp: float
    taux_sans_risque: float
    source_taux_sans_risque: str
    beta: float
    methode_beta: str
    cout_fonds_propres: float
    cout_dette: float
    taux_impot: float
    wacc: float
    wacc_corrige: bool
    dette_nette: float
    nb_actions: float | None
    prix_actuel: float | None
    taux_change: float
    valeur_entreprise: float
    valeur_fonds_propres: float
    prix_cible: float
    marge_securite: float
    score_fiabilite: int
    niveau_fiabilite: str
    spread_wacc_gperp: float
    volatilite_fcff: float
    part_fcff_non_positifs: float


@dataclass(frozen=True)
class ResultatDCF:
    parametres: ParametresDCF
    valorisation: ValorisationDCF
    df_dcf: pd.DataFrame
    df_detail: pd.DataFrame
    df_synthese: pd.DataFrame
    df_fcff: pd.DataFrame
    hypotheses: Hypotheses = field(default_factory=dict)


def calculer_dcf(
    etats: EtatsFinanciers,
    marche: DonneesMarche,
    hypotheses: Hypotheses | None = None,
    journal: Journal | None = None,
) -> ResultatDCF:
    """Calcule la valorisation DCF complète d'une société."""
    hypotheses = normaliser_hypotheses(hypotheses)
    is_stmt, bs_stmt, cf_stmt = etats.compte_resultat, etats.bilan, etats.flux_tresorerie

    df_fcff, serie_reference, fcf_retenu, methode_fcf = calculer_fcff_historique(
        is_stmt, bs_stmt, cf_stmt, hypotheses=hypotheses, journal=journal
    )
    diagnostic_flux = analyser_fiabilite_flux_fcf(serie_reference, fcf_retenu, methode_fcf, journal)

    # --- Croissance explicite ---
    g_historique = calculer_croissance_historique(serie_reference)
    g_consensus = marche.croissance_consensus
    g_fondamentale = calculer_croissance_fondamentale(etats)
    g_perp = float(hypotheses["croissance_perpetuelle"])

    g_brut = ponderer_croissances(
        {
            "CAGR historique": (g_historique, hypotheses["poids_g_historique"]),
            "consensus analystes": (g_consensus, hypotheses["poids_g_consensus"]),
            "croissance fondamentale": (g_fondamentale, hypotheses["poids_g_fondamental"]),
        },
        repli=g_perp,
        journal=journal,
    )
    g_final = min(g_brut, float(hypotheses["plafond_croissance"]))

    # --- Coût des fonds propres ---
    rf, source_rf = determiner_taux_sans_risque(marche, hypotheses, journal)

    beta_auto = marche.beta
    if beta_auto is None or beta_auto <= 0:
        beta_auto = 1.0
        if journal is not None:
            ajouter_controle(
                journal,
                "DCF",
                "Bêta automatique",
                "Attention",
                "Bêta yfinance indisponible ou invalide ; utilisation d'un bêta par défaut de 1.00.",
                "Le coût des capitaux propres peut être moins précis.",
            )

    if hypotheses["utiliser_beta_manuel"]:
        beta, methode_beta = float(hypotheses["beta_manuel"]), "Bêta manuel"
        if journal is not None:
            ajouter_controle(
                journal,
                "DCF",
                "Bêta utilisé",
                "Attention",
                f"Bêta manuel utilisé : {beta:.2f}.",
                "Le WACC repose sur une hypothèse utilisateur et non sur le bêta de marché.",
            )
    else:
        beta, methode_beta = beta_auto, "Bêta yfinance"
        if journal is not None:
            ajouter_controle(journal, "DCF", "Bêta utilisé", "OK", f"Bêta yfinance utilisé : {beta:.2f}.")

    cout_fonds_propres = rf + beta * float(hypotheses["prime_risque_marche"])

    # --- Coût de la dette et fiscalité ---
    dette_totale = valeur_recente(bs_stmt, "Total Debt")
    dette_totale = 0.0 if math.isnan(dette_totale) else dette_totale
    interets = abs(valeur_recente(is_stmt, "Interest Expense"))

    if dette_totale > 0 and not math.isnan(interets):
        cout_dette = max(interets / dette_totale, rf + float(hypotheses["spread_min_dette"]))
    else:
        cout_dette = rf + float(hypotheses["spread_dette_defaut"])

    impot = valeur_recente(is_stmt, "Tax Provision")
    resultat_avant_impot = valeur_recente(is_stmt, "Pretax Income")
    taux_impot = float(hypotheses["taux_impot_normalise"])
    if resultat_avant_impot > 0 and not math.isnan(impot):
        taux_effectif = impot / resultat_avant_impot
        if 0 <= taux_effectif <= 0.35:
            taux_impot = taux_effectif

    # --- WACC ---
    # La capitalisation est exprimée dans la devise de cotation : elle est
    # convertie dans la devise des états pour être additionnée à la dette.
    capitalisation = marche.capitalisation
    if capitalisation is None and marche.prix and marche.nb_actions:
        capitalisation = marche.prix * marche.nb_actions

    if capitalisation:
        capitalisation = capitalisation / marche.taux_change
        valeur_totale = capitalisation + dette_totale
        wacc = capitalisation / valeur_totale * cout_fonds_propres + dette_totale / valeur_totale * cout_dette * (
            1 - taux_impot
        )
    else:
        wacc = cout_fonds_propres
        if journal is not None:
            ajouter_controle(
                journal,
                "DCF",
                "WACC",
                "Attention",
                "Capitalisation boursière indisponible : WACC = coût des fonds propres.",
                "Le WACC ignore l'effet de levier de la dette.",
            )

    # La cohérence WACC > g∞ est vérifiée AVANT la projection pour que flux
    # explicites, valeur terminale et formules Excel utilisent le même taux.
    wacc, g_perp, _, wacc_corrige = securiser_wacc_g_perpetuel(wacc, g_perp, journal)

    diagnostic_dcf = evaluer_fiabilite_dcf(diagnostic_flux, wacc, g_perp, g_final, hypotheses, methode_fcf, journal)

    # --- Valorisation ---
    horizon = int(hypotheses["horizon_dcf"])
    dette_nette = calculer_dette_nette(bs_stmt, journal)
    nb_actions = marche.nb_actions
    prix_actuel = marche.prix

    if nb_actions is None and journal is not None:
        ajouter_controle(
            journal,
            "DCF",
            "Nombre d'actions",
            "Erreur",
            "Nombre d'actions indisponible : la valeur par action ne peut pas être calculée.",
            "Le prix cible et la marge de sécurité sont non calculables.",
        )

    if marche.devise and marche.devise_etats and marche.devise_etats != marche.devise:
        statut_devise: Statut = "OK" if marche.taux_change != 1.0 else "Attention"
        if journal is not None:
            ajouter_controle(
                journal,
                "DCF",
                "Devise",
                statut_devise,
                f"États financiers en {marche.devise_etats}, cotation en {marche.devise} : "
                f"facteur de conversion appliqué au prix cible = {marche.taux_change:.4f}.",
                "" if statut_devise == "OK" else "Le prix cible et le prix de marché ne sont pas comparables.",
            )

    if math.isnan(fcf_retenu):
        valorisation = ValorisationDCF([], [], [], math.nan, math.nan, math.nan, math.nan, math.nan, math.nan)
    else:
        valorisation = valoriser_dcf(
            fcf_retenu, g_final, wacc, g_perp, horizon, dette_nette, nb_actions, marche.taux_change
        )

    prix_cible = valorisation.prix_par_action
    marge_securite = prix_cible / prix_actuel - 1 if prix_actuel else math.nan

    parametres = ParametresDCF(
        horizon=horizon,
        fcf_actuel=fcf_retenu,
        methode_fcf=methode_fcf,
        g_historique=g_historique,
        g_consensus=g_consensus,
        g_fondamentale=g_fondamentale,
        g_brut=g_brut,
        g_final=g_final,
        g_perp=g_perp,
        taux_sans_risque=rf,
        source_taux_sans_risque=source_rf,
        beta=beta,
        methode_beta=methode_beta,
        cout_fonds_propres=cout_fonds_propres,
        cout_dette=cout_dette,
        taux_impot=taux_impot,
        wacc=wacc,
        wacc_corrige=wacc_corrige,
        dette_nette=dette_nette,
        nb_actions=nb_actions,
        prix_actuel=prix_actuel,
        taux_change=marche.taux_change,
        valeur_entreprise=valorisation.valeur_entreprise,
        valeur_fonds_propres=valorisation.valeur_fonds_propres,
        prix_cible=prix_cible,
        marge_securite=marge_securite,
        score_fiabilite=int(diagnostic_dcf["score"]),
        niveau_fiabilite=str(diagnostic_dcf["niveau"]),
        spread_wacc_gperp=float(diagnostic_dcf["spread_wacc_gperp"]),
        volatilite_fcff=float(diagnostic_flux["coefficient_variation"]),
        part_fcff_non_positifs=float(diagnostic_flux["part_non_positifs"]),
    )

    return ResultatDCF(
        parametres=parametres,
        valorisation=valorisation,
        df_dcf=_tableau_valorisation(parametres),
        df_detail=_tableau_detail(valorisation),
        df_synthese=_tableau_synthese(parametres, valorisation),
        df_fcff=df_fcff,
        hypotheses=hypotheses,
    )


def _nan_si_none(valeur: float | None) -> float:
    return math.nan if valeur is None else valeur


def _tableau_valorisation(p: ParametresDCF) -> pd.DataFrame:
    lignes: list[tuple[str, Any, str]] = [
        ("g historique (CAGR FCFF)", _nan_si_none(p.g_historique), "pourcentage"),
        ("g consensus (analystes, long terme)", _nan_si_none(p.g_consensus), "pourcentage"),
        ("g approche fondamentale", _nan_si_none(p.g_fondamentale), "pourcentage"),
        ("g pondéré (avant plafond)", p.g_brut, "pourcentage"),
        ("g retenu", p.g_final, "pourcentage"),
        ("Croissance perpétuelle", p.g_perp, "pourcentage"),
        ("Taux sans risque", p.taux_sans_risque, "pourcentage"),
        ("Source taux sans risque", p.source_taux_sans_risque, "texte"),
        ("Bêta utilisé", p.beta, "multiple"),
        ("Méthode bêta", p.methode_beta, "texte"),
        ("Coût des fonds propres", p.cout_fonds_propres, "pourcentage"),
        ("Coût de la dette avant impôt", p.cout_dette, "pourcentage"),
        ("Taux d'impôt retenu", p.taux_impot, "pourcentage"),
        ("WACC (Taux actualisation)", p.wacc, "pourcentage"),
        ("FCFF retenu", p.fcf_actuel, "montant"),
        ("Méthode FCF retenu", p.methode_fcf, "texte"),
        ("Volatilité FCFF (CV)", p.volatilite_fcff, "multiple"),
        ("Part FCFF non positifs", p.part_fcff_non_positifs, "pourcentage"),
        ("Spread WACC - g perpétuel", p.spread_wacc_gperp, "pourcentage"),
        ("Score fiabilité DCF", p.score_fiabilite, "nombre"),
        ("Niveau fiabilité DCF", p.niveau_fiabilite, "texte"),
        ("Valeur d'Entreprise", p.valeur_entreprise, "montant"),
        ("Dette Nette", p.dette_nette, "montant"),
        ("VALEUR INTRINSÈQUE / ACTION", p.prix_cible, "prix"),
        ("PRIX DU MARCHÉ", _nan_si_none(p.prix_actuel), "prix"),
        ("MARGE DE SÉCURITÉ", p.marge_securite, "pourcentage"),
    ]
    return pd.DataFrame(lignes, columns=["Paramètre", "Valeur", "Format"])


def _tableau_detail(v: ValorisationDCF) -> pd.DataFrame:
    return pd.DataFrame(
        {
            "Année": list(range(1, len(v.flux_projetes) + 1)),
            "FCF projeté": v.flux_projetes,
            "Facteur d'actualisation": v.facteurs_actualisation,
            "FCF actualisé": v.flux_actualises,
        }
    )


def _tableau_synthese(p: ParametresDCF, v: ValorisationDCF) -> pd.DataFrame:
    lignes: list[tuple[str, Any, str]] = [
        ("FCF actuel", p.fcf_actuel, "montant"),
        ("Somme des FCF actualisés", v.somme_flux_actualises, "montant"),
        ("Valeur terminale", v.valeur_terminale, "montant"),
        ("Valeur terminale actualisée", v.valeur_terminale_actualisee, "montant"),
        ("Valeur d'entreprise", v.valeur_entreprise, "montant"),
        ("Dette nette", p.dette_nette, "montant"),
        ("Valeur des capitaux propres", v.valeur_fonds_propres, "montant"),
        ("Nombre d'actions", _nan_si_none(p.nb_actions), "nombre"),
        ("Prix cible", p.prix_cible, "prix"),
        ("Prix du marché", _nan_si_none(p.prix_actuel), "prix"),
        ("Marge de sécurité", p.marge_securite, "pourcentage"),
    ]
    return pd.DataFrame(lignes, columns=["Élément", "Valeur", "Format"])


# ---------------------------------------------------------------------------
# Analyses dérivées : sensibilité et football field
# ---------------------------------------------------------------------------


def matrice_sensibilite(p: ParametresDCF) -> pd.DataFrame:
    """Prix cible selon le WACC (lignes) et la croissance perpétuelle (colonnes).

    Même grille que l'onglet « Sensibilité DCF » du rapport Excel. Les
    combinaisons où WACC ≤ g∞ valent NaN.
    """
    waccs = taux_actualisation_sensibilite(p.wacc)
    croissances = croissances_sensibilite(p.g_perp)
    donnees = [
        [
            valoriser_dcf(
                p.fcf_actuel, p.g_final, w, g, p.horizon, p.dette_nette, p.nb_actions, p.taux_change
            ).prix_par_action
            if w > g and not math.isnan(p.fcf_actuel)
            else math.nan
            for g in croissances
        ]
        for w in waccs
    ]
    return pd.DataFrame(
        donnees,
        index=pd.Index(waccs, name="WACC"),
        columns=pd.Index(croissances, name="Croissance perpétuelle"),
    )


def fourchettes_football_field(p: ParametresDCF, marche: DonneesMarche) -> dict[str, tuple[float, float]]:
    """Fourchettes de valorisation par action pour le football field.

    - DCF : scénario prudent (WACC + 1 pt, g − 0,5 pt) et optimiste (WACC − 1 pt, g + 0,5 pt) ;
    - objectifs de cours des analystes ;
    - plus bas / plus haut sur 52 semaines.
    """
    fourchettes: dict[str, tuple[float, float]] = {}

    if not math.isnan(p.fcf_actuel) and p.nb_actions:
        scenarios = []
        for delta_wacc, delta_g in ((0.01, -0.005), (-0.01, 0.005)):
            wacc = p.wacc + delta_wacc
            if wacc <= p.g_perp:
                wacc = p.g_perp + ECART_MINIMAL_WACC_G
            scenarios.append(
                valoriser_dcf(
                    p.fcf_actuel,
                    p.g_final + delta_g,
                    wacc,
                    p.g_perp,
                    p.horizon,
                    p.dette_nette,
                    p.nb_actions,
                    p.taux_change,
                ).prix_par_action
            )
        if all(np.isfinite(scenarios)):
            fourchettes["DCF (sensibilité)"] = (min(scenarios), max(scenarios))

    if marche.objectif_bas and marche.objectif_haut:
        fourchettes["Objectifs analystes"] = (marche.objectif_bas, marche.objectif_haut)

    if marche.plus_bas_52s and marche.plus_haut_52s:
        fourchettes["Plus bas / haut 52 semaines"] = (marche.plus_bas_52s, marche.plus_haut_52s)

    return fourchettes
