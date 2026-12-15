"""Graphiques du rapport (football field)."""

from __future__ import annotations

import math
from io import BytesIO

import matplotlib

matplotlib.use("Agg")  # rendu sans interface graphique (serveur, CI)

import matplotlib.pyplot as plt
from matplotlib.figure import Figure

COULEUR_BARRES = "#9DB9D5"
COULEUR_BORDURE = "#1F4E78"
COULEUR_PRIX = "#C0392B"
COULEUR_DCF = "#1E8449"


def creer_football_field(
    fourchettes: dict[str, tuple[float, float]],
    titre: str,
    prix_actuel: float | None = None,
    prix_cible: float | None = None,
    devise: str | None = None,
) -> Figure | None:
    """Football field : une barre horizontale par méthode de valorisation.

    Retourne ``None`` si aucune fourchette n'est disponible.
    """
    if not fourchettes:
        return None

    libelles = list(fourchettes)
    minimums = [fourchettes[k][0] for k in libelles]
    maximums = [fourchettes[k][1] for k in libelles]
    positions = list(range(len(libelles)))

    fig, ax = plt.subplots(figsize=(8, 0.9 * len(libelles) + 1.8), dpi=150)

    reperes = [*minimums, *maximums]
    for valeur in (prix_actuel, prix_cible):
        if valeur is not None and math.isfinite(valeur):
            reperes.append(valeur)
    bas, haut = min(reperes), max(reperes)
    marge = (haut - bas) * 0.15 or max(abs(haut) * 0.10, 1)
    ax.set_xlim(bas - marge, haut + marge)

    ax.barh(
        positions,
        [h - b for b, h in zip(minimums, maximums, strict=True)],
        left=minimums,
        height=0.45,
        color=COULEUR_BARRES,
        edgecolor=COULEUR_BORDURE,
    )

    for i, (bas_i, haut_i) in enumerate(zip(minimums, maximums, strict=True)):
        ax.text(bas_i, i + 0.3, libelles[i], fontsize=9, fontweight="bold", color="#333333", va="bottom")
        ax.text(bas_i, i, f"{bas_i:,.2f} ", va="center", ha="right", fontsize=8)
        ax.text(haut_i, i, f" {haut_i:,.2f}", va="center", ha="left", fontsize=8)

    suffixe = f" {devise}" if devise else ""
    if prix_actuel is not None and prix_actuel > 0:
        ax.axvline(prix_actuel, color=COULEUR_PRIX, linestyle="--", linewidth=1.4,
                   label=f"Prix actuel : {prix_actuel:,.2f}{suffixe}")  # fmt: skip
    if prix_cible is not None and math.isfinite(prix_cible):
        ax.axvline(prix_cible, color=COULEUR_DCF, linewidth=1.4,
                   label=f"DCF central : {prix_cible:,.2f}{suffixe}")  # fmt: skip

    ax.set_yticks([])
    ax.set_ylim(-0.6, len(libelles) - 0.2)
    ax.set_title(titre, pad=12, fontsize=11, fontweight="bold")
    ax.grid(axis="x", linestyle="--", alpha=0.4)
    for cote in ("left", "right", "top"):
        ax.spines[cote].set_visible(False)
    if ax.get_legend_handles_labels()[0]:
        ax.legend(loc="lower right", fontsize=8, frameon=False)
    fig.tight_layout()
    return fig


def figure_en_png(fig: Figure) -> bytes:
    """Rend une figure en PNG (en mémoire) puis libère ses ressources."""
    tampon = BytesIO()
    fig.savefig(tampon, format="png")
    plt.close(fig)
    return tampon.getvalue()
