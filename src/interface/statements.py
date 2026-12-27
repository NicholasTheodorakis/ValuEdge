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
INDIRECT = {"Fluxo de caixa": "DFCIndireta"}  # empresa com balanço e sem DFC
CASH_BOOK = {"Reconstrução do giro": "FluxoCaixa"}  # só na empresa sem balanço
FIRST_ROW = {"FluxoCaixa": 11}  # antes disso são parâmetros
LAST_ROW = {"DivLiquida": 32, "FluxoCaixa": 60, "DFCIndireta": 53}
TITLE_COLOR = "FFDCE6F2"  # fundo das linhas de título do modelo
COLUMNS = "CDEFGH"
EXTRA_COLUMNS = {"Projecao": "I", "FluxoCaixa": "I", "DFCIndireta": "I"}  # ano terminal; acumulado do ano corrente


def available(values: Workbook) -> dict[str, str]:
    """Demonstrações que fazem sentido para a empresa: {nome na tela: aba}."""
    company = values["Empresa"]
    rebuilt = company["C63"].value == "Fluxo de caixa"
    built = company["C65"].value == "Método indireto"
    return SHEETS | (INDIRECT if built else {}) | (CASH_BOOK if rebuilt else {})


def statement(values: Workbook, formulas: Workbook, sheet_name: str, hide_empty: bool) -> pd.DataFrame:
    """Monta a tabela de uma aba; `formulas` fornece o formato de cada célula."""
    sheet, formats = values[sheet_name], formulas[sheet_name]
    columns = COLUMNS + EXTRA_COLUMNS.get(sheet_name, "")
    headers = [str(sheet[f"{column}5"].value or column) for column in columns]
    rows = []
    for row in range(FIRST_ROW.get(sheet_name, 7), LAST_ROW.get(sheet_name, sheet.max_row) + 1):
        label = sheet[f"B{row}"].value
        if not label:
            continue
        cells = [sheet[f"{column}{row}"].value for column in columns]
        is_title = formats[f"B{row}"].fill.fgColor.rgb == TITLE_COLOR
        is_proof = sheet_name in ("FluxoCaixa", "DFCIndireta") and label.startswith("Checagem")  # zero é a resposta certa
        if hide_empty and not (is_title or is_proof) and all(cell in (None, "", 0) for cell in cells):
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
