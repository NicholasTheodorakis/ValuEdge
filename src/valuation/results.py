"""Recalcula uma planilha e lê os resultados que o painel mostra."""

import tempfile
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

import openpyxl
from openpyxl.workbook import Workbook

from src.checagens.checks import Check, blocking_reasons, missing_without_balance, read_checks, unexplained_equity
from src.excel.recalculate import recalculate
from src.excel.writer import Inputs, write_inputs


@dataclass(frozen=True)
class FootballBar:
    method: str
    low: float
    high: float


@dataclass(frozen=True)
class Valuation:
    """Resultado do DCF no cenário ativo. Valores em R$ mil, exceto por ação."""

    closed: bool  # empresa fechada: sem valor por ação e sem cotação
    shown_value: float  # R$ por ação na aberta; equity value total em R$ mil na fechada
    price: float | None
    upside: float | None
    enterprise_value: float
    net_debt: float
    minorities: float
    associates: float
    other_adjustments: float
    liquidity_discount: float  # fração do equity value
    equity_before_discount: float
    equity_value: float
    wacc: float
    terminal_share: float | None
    implied_multiple: float | None
    football_field: tuple[FootballBar, ...]


def is_closed(workbook: Workbook) -> bool:
    """Empresa fechada (2) ou companhia aberta (1), conforme a aba Empresa."""
    return workbook["Empresa"]["C39"].value == 2


@dataclass(frozen=True)
class Results:
    checks: list[Check]
    blocked_by: list[str]
    valuation: Valuation | None  # None enquanto houver motivo de bloqueio


def apply_inputs(data: bytes, inputs: Inputs) -> bytes:
    """Devolve a planilha com as entradas gravadas, sem tocar nas fórmulas."""
    with tempfile.TemporaryDirectory() as folder:
        source, target = Path(folder) / "entrada.xlsx", Path(folder) / "saida.xlsx"
        source.write_bytes(data)
        return write_inputs(source, target, inputs).read_bytes()


def recalculated_workbook(data: bytes) -> Workbook:
    """Abre a cópia de leitura recalculada, só com valores."""
    with tempfile.TemporaryDirectory() as folder:
        source = Path(folder) / "modelo.xlsx"
        source.write_bytes(data)
        content = recalculate(source, Path(folder) / "leitura").read_bytes()
    return openpyxl.load_workbook(BytesIO(content), data_only=True)


def _number(value: object) -> float | None:
    return float(value) if isinstance(value, (int, float)) else None


def read_results(workbook: Workbook) -> Results:
    """Lê as checagens e, se nada bloquear, o valuation."""
    checks = read_checks(workbook)
    blocked_by = (
        blocking_reasons(checks) + unexplained_equity(workbook) + missing_without_balance(workbook)
    )
    if not is_closed(workbook) and _number(workbook["Empresa"]["C16"].value) == 0:
        blocked_by.append("O número de ações na aba Empresa (célula C16) não pode ser zero.")
    valuation = None if blocked_by else _read_valuation(workbook)
    return Results(checks, blocked_by, valuation)


def _read_valuation(workbook: Workbook) -> Valuation:
    dcf, field = workbook["DCF"], workbook["FootballField"]

    def amount(cell: str) -> float:
        return _number(dcf[cell].value) or 0.0

    bars = [
        FootballBar(field[f"B{row}"].value, low, high)
        for row in range(6, 12)
        if field[f"B{row}"].value  # na empresa fechada, a linha da cotação fica sem nome
        and (low := _number(field[f"C{row}"].value)) is not None
        and (high := _number(field[f"D{row}"].value)) is not None
        and high > low
    ]
    price = _number(dcf["C36"].value) or None
    return Valuation(
        closed=is_closed(workbook),
        shown_value=amount("C35"),
        price=price,
        upside=_number(dcf["C37"].value) if price else None,
        enterprise_value=amount("C23"),
        net_debt=amount("C25"),
        minorities=amount("C26"),
        associates=amount("C27"),
        other_adjustments=amount("C28"),
        liquidity_discount=_number(workbook["Empresa"]["C41"].value) or 0.0,
        equity_before_discount=amount("C31"),
        equity_value=amount("C32"),
        wacc=amount("C9"),
        terminal_share=_number(dcf["C21"].value),
        implied_multiple=_number(dcf["C42"].value),
        football_field=tuple(bars),
    )
