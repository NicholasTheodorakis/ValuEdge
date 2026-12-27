"""O preenchimento do modelo nunca sobrescreve fórmulas nem o próprio modelo."""

import subprocess
from pathlib import Path

import openpyxl
import pytest

from src.config import MODEL_PATH
from src.excel.recalculate import recalculate
from src.excel.writer import write_inputs
from src.entrada.example_company import build_inputs


def test_refuses_to_overwrite_formula(tmp_path: Path) -> None:
    destination = tmp_path / "saida.xlsx"
    with pytest.raises(ValueError, match="DRE!C10 tem fórmula"):
        write_inputs(MODEL_PATH, destination, {"DRE": {"C8": 1, "C10": 1}})
    assert not destination.exists()


def test_refuses_to_write_formula_as_input(tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="não pode ser uma fórmula"):
        write_inputs(MODEL_PATH, tmp_path / "saida.xlsx", {"DRE": {"C8": "=1+1"}})


def test_refuses_to_write_on_the_model_itself() -> None:
    with pytest.raises(ValueError, match="próprio modelo"):
        write_inputs(MODEL_PATH, MODEL_PATH, {})


def test_all_formulas_survive(tmp_path: Path) -> None:
    filled = write_inputs(MODEL_PATH, tmp_path / "saida.xlsx", build_inputs())
    before, after = openpyxl.load_workbook(MODEL_PATH), openpyxl.load_workbook(filled)
    formulas = {
        (sheet.title, cell.coordinate): cell.value
        for sheet in before
        for row in sheet.iter_rows()
        for cell in row
        if cell.data_type == "f"
    }
    assert len(formulas) > 1_500
    assert all(after[sheet][cell].value == text for (sheet, cell), text in formulas.items())


def test_blocked_libreoffice_gets_a_clear_message(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    def denied(*args: object, **kwargs: object) -> None:
        raise PermissionError(5, "Acesso negado")

    monkeypatch.setattr("src.excel.recalculate.subprocess.run", denied)
    monkeypatch.setattr("src.excel.recalculate.RETRY_WAITS", (0, 0))
    with pytest.raises(RuntimeError, match="espere alguns segundos"):
        recalculate(MODEL_PATH, tmp_path)


def test_brief_refusal_is_tried_again(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    real, calls = subprocess.run, []

    def denied_once(*args: object, **kwargs: object) -> object:
        calls.append(args)
        if len(calls) == 1:
            raise PermissionError(5, "Acesso negado")
        return real(*args, **kwargs)

    monkeypatch.setattr("src.excel.recalculate.subprocess.run", denied_once)
    monkeypatch.setattr("src.excel.recalculate.RETRY_WAITS", (0,))
    assert recalculate(MODEL_PATH, tmp_path).is_file()
    assert len(calls) == 2
