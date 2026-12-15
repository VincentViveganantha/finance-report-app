"""Point d'entrée historique, conservé pour compatibilité.

Le code vit désormais dans le package :mod:`finance_report`. Utiliser de
préférence ``python -m finance_report MC.PA`` ou
:func:`finance_report.generer_rapport`.
"""

from __future__ import annotations

from pathlib import Path

from finance_report.__main__ import main
from finance_report.hypotheses import Hypotheses
from finance_report.rapport import generer_rapport


def generer_rapport_financier(ticker_symbol: str, hypotheses: Hypotheses | None = None) -> Path:
    """Génère le rapport dans ``rapports/`` et renvoie son chemin.

    Contrairement à l'ancienne version, les erreurs sont levées au lieu
    d'être imprimées puis ignorées.
    """
    rapport = generer_rapport(ticker_symbol, hypotheses)
    assert rapport.chemin is not None
    return rapport.chemin


if __name__ == "__main__":
    raise SystemExit(main())
