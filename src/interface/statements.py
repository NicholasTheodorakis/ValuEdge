"""Tabelas das demonstrações, lidas da cópia recalculada."""

import pandas as pd
from openpyxl.workbook import Workbook

from src.interface.formatting import like_excel, number, percent, shown_value

SHEETS = {
    "DRE": "DRE",
    "Balanço": "BP",
    "Fluxo de caixa": "DFC",
    "Dívida líquida": "DivLiquida",
    "Capital de giro": "CapGiro",
    "Indicadores": "Indicadores",
    "Projeção": "Projecao",
}
COLUMNS = "CDEFGH"
EXTRA_COLUMNS = {"Projecao": "I"}  # ano terminal


def statement(values: Workbook, formulas: Workbook, sheet_name: str, hide_empty: bool) -> pd.DataFrame:
    """Monta a tabela de uma aba; `formulas` fornece o formato de cada célula."""
    sheet, formats = values[sheet_name], formulas[sheet_name]
    columns = COLUMNS + EXTRA_COLUMNS.get(sheet_name, "")
    headers = [str(sheet[f"{column}5"].value or column) for column in columns]
    rows = []
    for row in range(7, sheet.max_row + 1):
        label = sheet[f"B{row}"].value
        if not label or (sheet_name == "DivLiquida" and row >= 33):
            continue
        cells = [sheet[f"{column}{row}"].value for column in columns]
        is_title = formats[f"H{row}"].value is None and all(cell in (None, "") for cell in cells)
        if hide_empty and not is_title and all(cell in (None, "", 0) for cell in cells):
            continue
        shown = [
            like_excel(cell, formats[f"{column}{row}"].number_format)
            for column, cell in zip(columns, cells)
        ]
        rows.append([label.rstrip(), *shown])
    return pd.DataFrame(rows, columns=["R$ mil", *headers])


def sensitivity(values: Workbook, closed: bool) -> pd.DataFrame:
    """Valor por ação (ou equity value total, na empresa fechada): WACC nas linhas, crescimento na perpetuidade nas colunas."""
    sheet = values["Sensibilidade"]
    columns = [f"g {number(sheet[f'{column}8'].value * 100, 1)}%" for column in "CDEFG"]
    data = {"WACC": [percent(sheet[f"B{row}"].value, 2) for row in range(9, 14)]}
    for column, name in zip("CDEFG", columns):
        cells = [sheet[f"{column}{row}"].value for row in range(9, 14)]
        data[name] = [
            shown_value(c, closed) if isinstance(c, (int, float)) else "n.s." for c in cells
        ]
    return pd.DataFrame(data)
