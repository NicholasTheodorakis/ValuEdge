"""Apoio aos testes que recalculam o modelo."""

from pathlib import Path

import openpyxl
from openpyxl.workbook import Workbook

from src.config import MODEL_PATH
from src.excel.recalculate import recalculate
from src.excel.writer import Inputs, write_inputs


def recalculated(inputs: Inputs, folder: Path, model: Path = MODEL_PATH) -> Workbook:
    """Preenche `model`, recalcula pelo LibreOffice e devolve a cópia só com valores."""
    filled = write_inputs(model, folder / "ficticia.xlsx", inputs)
    return openpyxl.load_workbook(recalculate(filled, folder / "leitura"), data_only=True)
