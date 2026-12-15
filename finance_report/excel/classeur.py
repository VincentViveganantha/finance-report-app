"""Assemblage du classeur Excel complet, en mémoire et en une seule passe."""

from __future__ import annotations

from io import BytesIO

import pandas as pd
from openpyxl.drawing.image import Image

from finance_report.controles import Journal, convertir_journal_en_dataframe
from finance_report.dcf import ResultatDCF
from finance_report.donnees import DonneesSociete
from finance_report.excel.formats import (
    FORMAT_MONTANT_ETATS,
    FORMAT_RATIO,
    formater_feuille_controle_donnees,
    formater_feuille_fcff_historique,
    formater_feuille_tableau,
    formater_feuille_valeurs,
)
from finance_report.excel.onglets import (
    ONGLET_DASHBOARD,
    ONGLET_DETAIL,
    ONGLET_SENSIBILITE,
    ONGLET_SYNTHESE,
    ecrire_onglet_dashboard,
    ecrire_onglet_dcf_detaille,
    ecrire_onglet_hypotheses,
    ecrire_onglet_sensibilite,
    ecrire_onglet_synthese_dcf,
    forcer_recalcul,
)
from finance_report.hypotheses import NOM_ONGLET_HYPOTHESES

ONGLETS_ETATS = {
    "Compte de Résultat": "compte_resultat",
    "Bilan": "bilan",
    "Cash Flow": "flux_tresorerie",
}


def _dates_en_texte(df: pd.DataFrame) -> pd.DataFrame:
    """En-têtes de colonnes « 2024-12-31 » plutôt que « 2024-12-31 00:00:00 »."""
    copie = df.copy()
    copie.columns = [c.strftime("%Y-%m-%d") if hasattr(c, "strftime") else str(c) for c in copie.columns]
    return copie


def construire_classeur(
    donnees: DonneesSociete,
    ratios: dict[str, pd.DataFrame],
    dcf: ResultatDCF,
    journal: Journal,
    football_field_png: bytes | None = None,
) -> bytes:
    """Construit le rapport Excel et renvoie son contenu binaire (.xlsx)."""
    marche = donnees.marche
    tampon = BytesIO()

    with pd.ExcelWriter(tampon, engine="openpyxl") as writer:
        for onglet, attribut in ONGLETS_ETATS.items():
            _dates_en_texte(getattr(donnees.etats, attribut)).to_excel(writer, sheet_name=onglet)
            formater_feuille_tableau(writer.sheets[onglet], FORMAT_MONTANT_ETATS)

        dcf.df_dcf.to_excel(writer, sheet_name="Valorisation DCF", index=False)
        formater_feuille_valeurs(
            writer.sheets["Valorisation DCF"],
            gras=("VALEUR INTRINSÈQUE / ACTION", "PRIX DU MARCHÉ", "MARGE DE SÉCURITÉ"),
        )

        wb = writer.book
        lignes_detail = ecrire_onglet_dcf_detaille(wb.create_sheet(ONGLET_DETAIL), dcf.parametres)
        ecrire_onglet_synthese_dcf(wb.create_sheet(ONGLET_SYNTHESE), lignes_detail)
        ecrire_onglet_sensibilite(wb.create_sheet(ONGLET_SENSIBILITE), dcf.parametres)

        convertir_journal_en_dataframe(journal).to_excel(writer, sheet_name="Contrôle Données", index=False)
        formater_feuille_controle_donnees(writer.sheets["Contrôle Données"])

        _dates_en_texte(dcf.df_fcff).to_excel(writer, sheet_name="FCFF Historique")
        formater_feuille_fcff_historique(writer.sheets["FCFF Historique"])

        for onglet, df in ratios.items():
            _dates_en_texte(df).to_excel(writer, sheet_name=onglet)
            formater_feuille_tableau(writer.sheets[onglet], FORMAT_RATIO)

        ecrire_onglet_hypotheses(wb.create_sheet(NOM_ONGLET_HYPOTHESES), dcf.hypotheses)

        titre = f"{marche.nom} ({marche.ticker})" if marche.nom else marche.ticker
        ecrire_onglet_dashboard(
            wb.create_sheet(ONGLET_DASHBOARD, 0), dcf.parametres, lignes_detail, titre, marche.devise
        )
        for feuille in wb.worksheets:
            feuille.sheet_view.tabSelected = False
        wb.active = 0
        wb.worksheets[0].sheet_view.tabSelected = True

        if football_field_png:
            image = Image(BytesIO(football_field_png))
            image.width, image.height = int(image.width * 0.55), int(image.height * 0.55)
            writer.sheets["Valorisation DCF"].add_image(image, "E2")

        forcer_recalcul(wb)

    return tampon.getvalue()
