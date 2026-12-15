"""Ligne de commande : ``python -m finance_report MC.PA AAPL [--hypotheses rapport.xlsx]``."""

from __future__ import annotations

import argparse
import logging
import math
import sys
from collections.abc import Sequence
from pathlib import Path

from finance_report.erreurs import RapportFinancierError
from finance_report.hypotheses import FichierHypothesesInvalide, lire_hypotheses_excel
from finance_report.rapport import DOSSIER_RAPPORTS, generer_rapport


def _pourcentage(valeur: float) -> str:
    return "n.d." if math.isnan(valeur) else f"{valeur:+.1%}"


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="python -m finance_report",
        description="Génère un rapport Excel d'analyse financière (ratios, FCFF, DCF) par ticker.",
    )
    parser.add_argument("tickers", nargs="+", help="Tickers Yahoo Finance (ex. MC.PA AAPL)")
    parser.add_argument(
        "--hypotheses",
        type=Path,
        help="Rapport existant dont l'onglet « Hypothèses » doit être réutilisé",
    )
    parser.add_argument("--sortie", type=Path, default=DOSSIER_RAPPORTS, help="Dossier de sortie")
    parser.add_argument("-v", "--verbose", action="store_true", help="Journalisation détaillée")
    args = parser.parse_args(argv)

    logging.basicConfig(level=logging.INFO if args.verbose else logging.WARNING, format="%(levelname)s %(message)s")

    hypotheses = None
    if args.hypotheses:
        try:
            hypotheses = lire_hypotheses_excel(args.hypotheses)
        except FichierHypothesesInvalide as exc:
            parser.error(f"{args.hypotheses} : {exc}")

    code_retour = 0
    for ticker in args.tickers:
        try:
            rapport = generer_rapport(ticker, hypotheses, dossier_sortie=args.sortie)
        except RapportFinancierError as exc:
            print(f"✗ {ticker} : {exc}", file=sys.stderr)
            code_retour = 1
            continue
        except PermissionError:
            print(f"✗ {ticker} : écriture impossible dans {args.sortie} (fichier ouvert dans Excel ?)", file=sys.stderr)
            code_retour = 1
            continue

        p = rapport.analyse.dcf.parametres
        devise = rapport.analyse.donnees.marche.devise or ""
        print(
            f"✓ {rapport.analyse.ticker} : prix cible {p.prix_cible:,.2f} {devise} "
            f"(marge {_pourcentage(p.marge_securite)}, fiabilité {p.score_fiabilite}/100) → {rapport.chemin}"
        )
    return code_retour


if __name__ == "__main__":
    raise SystemExit(main())
