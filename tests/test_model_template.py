"""Defeitos já corrigidos no modelo que não podem voltar em versões futuras."""

import re
from pathlib import Path

import openpyxl

from src.config import MODEL_PATH, MODEL_VERSION
from src.excel.writer import write_inputs
from src.entrada.example_company import build_inputs


def test_dates_do_not_depend_on_excel_language() -> None:
    # "dd/mm/yyyy" dentro de TEXT só funciona no Excel em inglês.
    date_format = re.compile(r'TEXT\([^"]*"[^"]*[dmya][^"]*"\)', re.IGNORECASE)
    found = [
        f"{sheet.title}!{cell.coordinate}"
        for sheet in openpyxl.load_workbook(MODEL_PATH)
        for row in sheet.iter_rows()
        for cell in row
        if cell.data_type == "f" and date_format.search(str(cell.value))
    ]
    assert found == []


def test_account_code_list_survives_filling(tmp_path: Path) -> None:
    filled = write_inputs(MODEL_PATH, tmp_path / "saida.xlsx", build_inputs())
    workbook = openpyxl.load_workbook(filled)
    lists = {
        str(item.sqref): item.formula1
        for item in workbook["Mapeamento"].data_validations.dataValidation
    }
    assert lists["H7:H506"] == "CodigosCatalogo"

    # O intervalo nomeado precisa cobrir todos os códigos do Catalogo.
    assert workbook.defined_names["CodigosCatalogo"].attr_text == "Catalogo!$B$6:$B$91"
    catalog = workbook["Catalogo"]
    assert all(catalog[f"B{row}"].value for row in range(6, 92))
    assert catalog.max_row == 91


def test_discount_rows_show_decimals() -> None:
    sheet = openpyxl.load_workbook(MODEL_PATH)["Projecao"]
    assert sheet["D29"].number_format == "0.0%"
    assert sheet["D30"].number_format == "0.00"


def test_version_in_readme_sheet_matches_the_file_name() -> None:
    version = openpyxl.load_workbook(MODEL_PATH)["LEIAME"]["C30"].value
    assert version.startswith(f"{MODEL_VERSION} ")
