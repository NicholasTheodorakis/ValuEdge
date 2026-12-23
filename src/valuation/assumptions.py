"""Premissas que o analista define no painel e o registro delas em LogPremissas."""

from dataclasses import dataclass
from datetime import date

from openpyxl.workbook import Workbook

from src.excel.writer import CellValue, Inputs

YEAR_COLUMNS = "EFGHI"
SCENARIOS = ("Base", "Otimista", "Pessimista")
LOG_ROWS = range(7, 207)


@dataclass(frozen=True)
class Driver:
    """Linha da aba Premissas; `row` é a linha do cenário base."""

    row: int
    name: str
    percent: bool = True

    @property
    def label(self) -> str:
        return f"{self.name} ({'%' if self.percent else 'dias'})"


@dataclass(frozen=True)
class Single:
    """Premissa de uma célula só."""

    sheet: str
    cell: str
    name: str
    percent: bool = True


DRIVERS = (
    Driver(8, "Crescimento da receita"),
    Driver(14, "Margem EBITDA ajustada"),
    Driver(20, "D&A sobre a receita"),
    Driver(26, "Capex sobre a receita"),
    Driver(32, "CPV sobre a receita"),
    Driver(38, "Prazo de recebimento", percent=False),
    Driver(44, "Prazo de estocagem", percent=False),
    Driver(50, "Prazo de pagamento", percent=False),
    Driver(56, "Outros itens de giro sobre a receita"),
    Driver(62, "Novos arrendamentos sobre a receita"),
)
WACC_ITEMS = (
    Single("WACC", "C6", "Taxa livre de risco (%)"),
    Single("WACC", "C7", "Beta desalavancado", percent=False),
    Single("WACC", "C11", "Prêmio de risco de mercado (%)"),
    Single("WACC", "C12", "Prêmio de risco país (%)"),
    Single("WACC", "C13", "Prêmio adicional (%)"),
    Single("WACC", "C8", "Dívida ÷ equity alvo (%)"),
    Single("WACC", "C15", "Custo da dívida antes do IR (%)"),
)
TAX_ITEMS = (
    Single("Empresa", "C24", "Alíquota no ano 1 (%)"),
)
TERMINAL_ITEMS = (
    Single("DCF", "C5", "Crescimento na perpetuidade (%)"),
    Single("DCF", "C6", "Múltiplo de saída EV/EBITDA (x)", percent=False),
)


def to_display(value: CellValue, percent: bool) -> float | None:
    """0,08 vira 8,0 quando a premissa é percentual; célula vazia continua vazia."""
    if not isinstance(value, (int, float)):
        return None
    return round(float(value) * 100, 8) if percent else float(value)


def from_display(value: float | None, percent: bool) -> float | None:
    """Caminho inverso de `to_display`. NaN (célula apagada na tabela) vira vazio."""
    if value is None or value != value:
        return None
    return round(value / 100, 10) if percent else float(value)


def find_changes(workbook: Workbook, wanted: Inputs) -> Inputs:
    """Mantém só as entradas que são diferentes do que já está na planilha."""
    changes: Inputs = {}
    for sheet, cells in wanted.items():
        for address, value in cells.items():
            current = workbook[sheet][address].value
            both_numbers = isinstance(current, (int, float)) and isinstance(value, (int, float))
            same = abs(current - value) < 1e-9 if both_numbers else current == value
            if not same:
                changes.setdefault(sheet, {})[address] = value
    return changes


def format_value(value: CellValue, percent: bool) -> str:
    """Texto da premissa em português: 0,125 vira 12,5%."""
    shown = to_display(value, percent)
    if shown is None:
        return "(vazio)"
    text = f"{shown:.2f}".rstrip("0").rstrip(".").replace(".", ",")
    return f"{text}%" if percent else text


def _driver_entries(cells: dict[str, CellValue], first_year: int) -> list[tuple[str, ...]]:
    """Uma linha de registro por premissa e cenário, juntando os anos alterados."""
    entries = []
    for driver in DRIVERS:
        for offset, scenario in enumerate(SCENARIOS):
            years, values = [], []
            for index, column in enumerate(YEAR_COLUMNS):
                address = f"{column}{driver.row + offset}"
                if address in cells:
                    years.append(str(first_year + index))
                    values.append(format_value(cells[address], driver.percent))
            if years:
                shown = values[0] if len(set(values)) == 1 else " / ".join(values)
                entries.append((driver.name, scenario, ", ".join(years), shown))
    return entries


def log_entries(
    workbook: Workbook, changes: Inputs, reason: str, reference: str, today: date
) -> Inputs:
    """Monta as linhas de LogPremissas para as premissas alteradas.

    Sem justificativa, o registro fica PENDENTE: o programa não inventa o motivo.
    """
    last_year = workbook["Empresa"]["C10"].value
    entries = _driver_entries(changes.get("Premissas", {}), int(last_year) + 1)
    for item in WACC_ITEMS + TAX_ITEMS + TERMINAL_ITEMS:
        if item.cell in changes.get(item.sheet, {}):
            value = format_value(changes[item.sheet][item.cell], item.percent)
            entries.append((item.name.removesuffix(" (%)"), "Todos", "—", value))
    why, source = _as_text(reason) or "PENDENTE", _as_text(reference) or "PENDENTE"
    return write_log(workbook, [(*entry, why, source) for entry in entries], today)


def write_log(workbook: Workbook, entries: list[tuple[str, ...]], today: date) -> Inputs:
    """Acrescenta linhas (premissa, cenário, anos, valor, justificativa, fonte) à LogPremissas."""
    if not entries:
        return {}
    log = workbook["LogPremissas"]
    last_used = max((r for r in LOG_ROWS if log[f"C{r}"].value is not None), default=6)
    if last_used + len(entries) > LOG_ROWS[-1]:
        raise ValueError("A aba LogPremissas está cheia. Baixe a planilha e arquive os registros.")
    cells: dict[str, CellValue] = {}
    analyst = workbook["Empresa"]["C23"].value or "Analista"
    for row, entry in enumerate(entries, start=last_used + 1):
        content = (today.strftime("%d/%m/%Y"), *map(_as_text, entry), analyst)
        cells |= {f"{column}{row}": item for column, item in zip("BCDEFGHI", content)}
    return {"LogPremissas": cells}


def _as_text(value: str) -> str:
    """Tira o '=' do começo para um texto nunca virar fórmula no Excel."""
    return value.strip().lstrip("=").strip()
