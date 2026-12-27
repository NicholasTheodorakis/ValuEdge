"""Confere se uma planilha anexada está no formato do modelo padrão."""

from functools import lru_cache
from io import BytesIO
from zipfile import BadZipFile

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException

from src.config import MODEL_PATH, MODEL_VERSION

OTHER_FORMAT = (
    "Esta planilha não está no formato do modelo Valuedge. "
    "Para conferir um arquivo que a empresa enviou, escolha 'Ler o Excel da empresa'. "
    "Para calcular o valuation, baixe o modelo em branco, preencha e anexe aqui."
)


@lru_cache(maxsize=1)
def _model_formulas() -> dict[tuple[str, str], str]:
    """Todas as fórmulas do modelo em uso: {(aba, célula): fórmula}."""
    return {
        (sheet.title, cell.coordinate): str(cell.value)
        for sheet in openpyxl.load_workbook(MODEL_PATH)
        for row in sheet.iter_rows()
        for cell in row
        if cell.data_type == "f"
    }


def find_problem(data: bytes) -> str | None:
    """Devolve o motivo para recusar a planilha, ou None se ela puder ser usada."""
    try:
        workbook = openpyxl.load_workbook(BytesIO(data))
    except (BadZipFile, InvalidFileException, KeyError, ValueError, OSError):
        return "Não consegui abrir este arquivo. Confira se é uma planilha .xlsx sem senha."
    formulas = _model_formulas()
    expected, found = {sheet for sheet, _ in formulas}, set(workbook.sheetnames)
    if not expected <= found:
        if len(expected & found) < len(expected) - 3:
            return OTHER_FORMAT
        return (
            f"Esta planilha é de uma versão antiga do modelo (a atual é a {MODEL_VERSION}). "
            "Copie os dados para um modelo em branco atualizado e anexe de novo."
        )
    changed = [
        f"{sheet}!{cell}"
        for (sheet, cell), formula in formulas.items()
        if str(workbook[sheet][cell].value) != formula
    ]
    if changed:
        listed = ", ".join(changed[:5]) + (" e outras" if len(changed) > 5 else "")
        return (
            f"{len(changed)} fórmula(s) estão diferentes do modelo {MODEL_VERSION}: {listed}. "
            "Copie os dados para um modelo em branco atualizado e anexe de novo."
        )
    return None
