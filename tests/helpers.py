"""Apoio aos testes que recalculam o modelo."""

from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook import Workbook

from src.checagens.checks import read_checks
from src.config import MODEL_PATH
from src.entrada.example_company import build_inputs
from src.excel.recalculate import recalculate, recalculate_many
from src.excel.writer import Inputs, write_inputs


def example_inputs(**changes: dict) -> Inputs:
    """Empresa fictícia com as células pedidas trocadas: example_inputs(Empresa={"C14": 0})."""
    inputs = build_inputs()
    for sheet, cells in changes.items():
        inputs.setdefault(sheet, {}).update(cells)
    return inputs


def recalculated(inputs: Inputs, folder: Path, model: Path = MODEL_PATH) -> Workbook:
    """Preenche `model`, recalcula pelo LibreOffice e devolve a cópia só com valores."""
    filled = write_inputs(model, folder / "ficticia.xlsx", inputs)
    return openpyxl.load_workbook(recalculate(filled, folder / "leitura"), data_only=True)


def recalculate_all(
    cases: dict[str, Inputs], tmp_path_factory: pytest.TempPathFactory
) -> dict[str, Workbook]:
    """Recalcula todos os casos de uma vez, cada um no seu arquivo."""
    folder = tmp_path_factory.mktemp("casos")
    filled = [write_inputs(MODEL_PATH, folder / f"{name}.xlsx", cases[name]) for name in cases]
    copies = recalculate_many(filled, folder / "leitura")
    return {name: openpyxl.load_workbook(copy, data_only=True) for name, copy in zip(cases, copies)}


def status(book: Workbook) -> dict[int, str]:
    """Status de cada checagem: {número: status}."""
    return {check.number: check.status for check in read_checks(book)}


def formula_errors(book: Workbook) -> list[str]:
    """Células com erro de fórmula."""
    return [
        f"{sheet.title}!{cell.coordinate}"
        for sheet in book
        for row in sheet.iter_rows()
        for cell in row
        if cell.data_type == "e"
    ]


def version_changes(old: Path, new: Path, folder: Path) -> set[str]:
    """Células que mudam de uma versão do modelo para a outra, com a mesma empresa fictícia."""
    inputs = build_inputs()
    # A versão antiga fica sem os campos da ficha (linha 44 em diante), que só existem desde a v1.10.
    # Preenchê-los nela faria as linhas novas parecerem diferenças.
    form = {cell for cell in inputs["Empresa"] if int(cell[1:]) >= 44}
    old_inputs = inputs | {"Empresa": {c: v for c, v in inputs["Empresa"].items() if c not in form}}
    filled = [
        write_inputs(old, folder / "antes.xlsx", old_inputs),
        write_inputs(new, folder / "depois.xlsx", inputs),
    ]
    before, after = (
        openpyxl.load_workbook(copy, data_only=True) for copy in recalculate_many(filled, folder / "leitura")
    )
    return differences(before, after)


def differences(before: Workbook, after: Workbook) -> set[str]:
    """Células de `before` com outro valor em `after`."""
    changed = set()
    for sheet in before:
        for row in sheet.iter_rows():
            for cell in row:
                old, new = cell.value, after[sheet.title][cell.coordinate].value
                same = (
                    new == pytest.approx(old, rel=1e-9, abs=1e-9)
                    if isinstance(old, (int, float)) and isinstance(new, (int, float))
                    else old == new
                )
                if not same:
                    changed.add(f"{sheet.title}!{cell.coordinate}")
    return changed
