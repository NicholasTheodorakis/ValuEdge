"""Compara os números do programa com os de referência (research, releases, imprensa)."""

import re
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl.workbook import Workbook

TOLERANCE = 0.02
# Métrica -> (aba, linha, sinal). Valores em R$ mil; caixa líquido é a dívida líquida invertida.
METRICS = {
    "receita líquida": ("DRE", 8, 1),
    "EBITDA": ("DRE", 36, 1),
    "lucro líquido (controladores)": ("DRE", 30, 1),
    "lucro líquido": ("DRE", 29, 1),
    "caixa operacional": ("DFC", 21, 1),
    "capex": ("DFC", 51, -1),
    "caixa líquido sem arrendamentos": ("DivLiquida", 22, -1),
}
QUARTER = re.compile(r"4T(\d{2})")


@dataclass(frozen=True)
class Reference:
    metric: str
    period: str
    value: float
    criterion: str
    source: str
    cause: str = ""  # causa já apurada da diferença, em termos de finanças


def read_references(path: Path) -> list[Reference]:
    """Lê referencias/<empresa>.csv (metrica, periodo, valor, criterio, fonte, pagina e, se houver, causa)."""
    table = pd.read_csv(path, dtype={"periodo": str}, keep_default_na=False)
    if "causa" not in table:
        table["causa"] = ""
    return [
        Reference(row.metrica, row.periodo, float(row.valor), row.criterio, row.fonte, row.causa)
        for row in table.itertuples()
    ]


def program_value(
    workbook: Workbook, metric: str, period: str, previous: dict[str, float] | None = None
) -> float | None:
    """Valor do programa no período: ano (2025), LTM, 9M26, 4T25 ou 3T26.

    O 4º trimestre é o ano menos o acumulado de nove meses. O 3º é o acumulado de nove meses
    menos o do semestre, que vem em `previous` porque o modelo não guarda o semestre.
    """
    sheet_name, row, sign = METRICS[metric]
    sheet = workbook[sheet_name]
    last_year = int(workbook["Empresa"]["C10"].value)

    def cell(column: str) -> float | None:
        value = sheet[f"{column}{row}"].value
        return value * sign if isinstance(value, (int, float)) else None

    if period == "LTM":
        return cell("H")
    if period.isdigit() and last_year - 4 <= int(period) <= last_year:
        return cell("CDEFG"[int(period) - last_year + 4])
    if period == f"9M{last_year + 1 - 2000}":
        return cell("I")
    if (found := QUARTER.fullmatch(period)) and int(found[1]) == last_year - 2000:
        year, nine_months = cell("G"), cell("J")
        return None if year is None or nine_months is None else year - nine_months
    if period == f"3T{last_year + 1 - 2000}" and previous and metric in previous:
        nine_months = cell("I")
        return None if nine_months is None else nine_months - previous[metric]
    return None


def compare(
    workbook: Workbook, references: list[Reference], previous: dict[str, float] | None = None
) -> pd.DataFrame:
    """Tabela com o valor do programa, o da referência e a diferença em %."""
    rows = []
    for item in references:
        ours = program_value(workbook, item.metric, item.period, previous)
        gap = None if ours is None or not item.value else ours / item.value - 1
        if gap is None:
            status = "Sem comparação"
        elif abs(gap) <= TOLERANCE:
            status = "Dentro de 2%"
        else:
            status = "Explicada" if item.cause else "Investigar"
        rows.append(
            (item.metric, item.period, ours, item.value, gap, status, item.cause, item.criterion, item.source)
        )
    return pd.DataFrame(
        rows,
        columns=["Métrica", "Período", "Programa", "Referência", "Diferença", "Situação", "Causa", "Critério", "Fonte"],
    )


def half_year_end(nine_months: date) -> date:
    """30/06 do mesmo ano do acumulado de nove meses."""
    return date(nine_months.year, 7, 1) - timedelta(days=1)
