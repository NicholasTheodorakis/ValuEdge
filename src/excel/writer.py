"""Escreve dados nas células de entrada do modelo, sem tocar nas fórmulas."""

from datetime import date
from pathlib import Path

import openpyxl

CellValue = str | int | float | date | None  # None apaga a entrada
Inputs = dict[str, dict[str, CellValue]]


def write_inputs(source: Path, destination: Path, inputs: Inputs) -> Path:
    """Copia o modelo para `destination` com as entradas {aba: {célula: valor}}.

    Se alguma célula pedida tiver fórmula, nada é gravado.
    """
    if source.resolve() == destination.resolve():
        raise ValueError("O destino não pode ser o próprio modelo.")
    workbook = openpyxl.load_workbook(source)
    for sheet_name, cells in inputs.items():
        sheet = workbook[sheet_name]
        for address, value in cells.items():
            if str(sheet[address].value or "").startswith("="):
                raise ValueError(f"{sheet_name}!{address} tem fórmula e não pode ser sobrescrita.")
            if isinstance(value, str) and value.startswith("="):
                raise ValueError(f"{sheet_name}!{address}: entrada não pode ser uma fórmula.")
            sheet[address].value = value
    destination.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(destination)
    return destination
