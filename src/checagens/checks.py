"""Lê a aba Checagens e decide se o valuation pode ser mostrado."""

from dataclasses import dataclass

from openpyxl.workbook import Workbook

CHECK_ROWS = range(8, 22)
ASSUMPTIONS_CHECK = 7
# Confirmações manuais do analista: número da checagem -> célula onde se digita 0.
MANUAL_CHECKS = {13: "D20", 14: "D21"}


@dataclass(frozen=True)
class Check:
    number: int
    name: str
    status: str
    action: str


def read_checks(workbook: Workbook) -> list[Check]:
    """Lê as checagens da cópia recalculada do modelo."""
    sheet = workbook["Checagens"]
    return [
        Check(
            number=sheet[f"B{row}"].value,
            name=sheet[f"C{row}"].value,
            status=sheet[f"F{row}"].value or "ERRO",
            action=sheet[f"G{row}"].value or "",
        )
        for row in CHECK_ROWS
    ]


def blocking_reasons(checks: list[Check]) -> list[str]:
    """Motivos que impedem o valuation: qualquer status desconhecido ou ERRO, ou premissa faltando."""
    reasons = [
        f"{check.name}. {check.action}".strip()
        for check in checks
        if check.status not in ("OK", "ALERTA", "PENDENTE")
    ]
    if any(c.number == ASSUMPTIONS_CHECK and c.status != "OK" for c in checks):
        reasons.append("Faltam premissas no cenário ativo. Preencha na aba Premissas.")
    return reasons
