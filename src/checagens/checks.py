"""Lê a aba Checagens e decide se o valuation pode ser mostrado."""

from dataclasses import dataclass

from openpyxl.workbook import Workbook

CHECK_ROWS = range(8, 25)
# Sem estes dados o valuation não é calculado, mesmo que a planilha mostre um número.
REQUIRED_CHECKS = {
    7: "Faltam premissas no cenário ativo. Preencha na aba Premissas.",
    13: "Falta preencher o WACC, o valor terminal ou o número de ações (abas WACC, DCF e Empresa).",
    14: "Falta a data-base na aba Empresa (célula C11).",
}
# Confirmações manuais do analista: número da checagem -> célula onde se digita 0.
MANUAL_CHECKS = {16: "D23", 17: "D24"}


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
    """Motivos que impedem o valuation: ERRO, status desconhecido ou dado essencial faltando."""
    reasons = [
        f"{check.name}. {check.action}".strip()
        for check in checks
        if check.status not in ("OK", "ALERTA", "PENDENTE")
    ]
    reasons += [
        REQUIRED_CHECKS[check.number]
        for check in checks
        if check.number in REQUIRED_CHECKS and check.status == "PENDENTE"
    ]
    return reasons
