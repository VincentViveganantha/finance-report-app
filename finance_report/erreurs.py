"""Exceptions métier remontées à l'interface et à la ligne de commande."""

from __future__ import annotations


class RapportFinancierError(Exception):
    """Erreur de base : le message est destiné à l'utilisateur final."""


class TickerInvalideError(RapportFinancierError):
    """Le ticker saisi est vide ou mal formé."""


class DonneesIndisponiblesError(RapportFinancierError):
    """Yahoo Finance n'a pas renvoyé les états financiers nécessaires."""
