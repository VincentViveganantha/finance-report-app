from __future__ import annotations

import pytest

from finance_report.controles import Journal
from finance_report.demo import charger_donnees_demo
from finance_report.donnees import DonneesSociete


@pytest.fixture
def donnees() -> DonneesSociete:
    return charger_donnees_demo()


@pytest.fixture
def journal() -> Journal:
    return []
