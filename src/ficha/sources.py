"""Marca na aba Fontes o que o programa montou no lugar de um documento que a empresa não tem."""

from datetime import date

from openpyxl.workbook import Workbook

from src.excel.writer import Inputs
from src.ficha.fields import Values, builds_cash_flow

SHEET, COLUMNS = "Fontes", "BCDEFGHI"
ROWS = range(7, 207)
BUILT_SHEET = "DFCIndireta"


def cash_flow_source(workbook: Workbook, values: Values, today: date) -> Inputs:
    """Escreve a linha da DFC montada; se a empresa passou a ter DFC, apaga a linha antiga."""
    sheet = workbook[SHEET]
    marked = next((row for row in ROWS if sheet[f"B{row}"].value == BUILT_SHEET), None)
    if not builds_cash_flow(values):
        return {SHEET: {f"{column}{marked}": None for column in COLUMNS}} if marked else {}
    if marked:
        return {}
    row = next((row for row in ROWS if all(sheet[f"{c}{row}"].value is None for c in COLUMNS)), None)
    if row is None:
        raise ValueError("A aba Fontes está cheia: não há linha livre para registrar a DFC montada.")
    line = (
        BUILT_SHEET, "Todas as linhas", "Todos com dois balanços", None,
        "Montada pelo programa (método indireto)", "Abas DRE e BP; D&A e arrendamentos na aba DFC",
        f"{today:%d/%m/%Y}", "A empresa não tem DFC",
    )
    return {SHEET: {f"{column}{row}": value for column, value in zip(COLUMNS, line)}}
