"""Premissas do painel: conversão, detecção de mudanças e registro em LogPremissas."""

from datetime import date
from io import BytesIO

import openpyxl
import pytest
from openpyxl.workbook import Workbook

from src.config import MODEL_PATH
from src.entrada.example_company import build_inputs
from src.valuation.assumptions import find_changes, from_display, log_entries, to_display
from src.valuation.results import apply_inputs

TODAY = date(2026, 12, 16)


@pytest.fixture
def workbook() -> Workbook:
    return openpyxl.load_workbook(BytesIO(apply_inputs(MODEL_PATH.read_bytes(), build_inputs())))


def test_percent_conversion_is_reversible() -> None:
    assert to_display(0.08, percent=True) == 8.0
    assert from_display(8.0, percent=True) == 0.08
    assert from_display(to_display(0.07, percent=True), percent=True) == 0.07
    assert to_display(54, percent=False) == 54.0
    assert to_display(None, percent=True) is None
    assert from_display(float("nan"), percent=True) is None


def test_only_real_changes_are_kept(workbook: Workbook) -> None:
    wanted = {"Premissas": {"E8": 0.10, "F8": 0.12}, "WACC": {"C6": 0.10}, "DCF": {"C5": None}}
    assert find_changes(workbook, wanted) == {"Premissas": {"F8": 0.12}, "DCF": {"C5": None}}


def test_log_records_each_decision(workbook: Workbook) -> None:
    changes = {"Premissas": {"E8": 0.125, "F8": 0.125, "E15": 0.33}, "WACC": {"C6": 0.12}}
    log = log_entries(workbook, changes, "Guidance", "Release 3T26", TODAY)["LogPremissas"]
    rows = [[log[f"{column}{row}"] for column in "BCDEFGH"] for row in (7, 8, 9)]
    common = ["Guidance", "Release 3T26"]
    assert rows == [
        ["16/12/2026", "Crescimento da receita", "Base", "2026, 2027", "12,5%", *common],
        ["16/12/2026", "Margem EBITDA ajustada", "Otimista", "2026", "33%", *common],
        ["16/12/2026", "Taxa livre de risco", "Todos", "—", "12%", *common],
    ]


def test_missing_reason_is_pending_and_text_never_becomes_formula(workbook: Workbook) -> None:
    changes = {"DCF": {"C6": 6.0}}
    log = log_entries(workbook, changes, "", "=HYPERLINK(1)", TODAY)["LogPremissas"]
    assert log["G7"] == "PENDENTE"
    assert log["H7"] == "HYPERLINK(1)"


def test_criteria_change_alone_does_not_fill_the_log(workbook: Workbook) -> None:
    assert log_entries(workbook, {"Empresa": {"C14": 0}}, "", "", TODAY) == {}
