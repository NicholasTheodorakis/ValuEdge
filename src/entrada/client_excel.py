"""Lê o Excel (ou CSV) que uma empresa fechada enviou, em qualquer formato, sem IA.

Acha as tabelas, os períodos, a unidade, os sinais e as linhas que são soma de outras.
Não classifica as contas: isso é do de-para. O que não der para saber vira pergunta, nunca um palpite.
"""

import csv
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from io import BytesIO
from zipfile import BadZipFile

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

INCOME, BALANCE, CASH_BOOK, CASH_FLOW, TRIAL_BALANCE = "DRE", "Balanço", "Fluxo de caixa", "DFC", "Balancete"
UNKNOWN = "Não identificada"
UNITS = {"R$": 0.001, "R$ mil": 1.0, "R$ milhões": 1000.0}  # quanto vale em R$ mil
MONTHS = {name: number for number, name in enumerate(
    ("jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"), start=1
)}
FIRST_YEAR, LAST_YEAR = 1990, 2060
MAX_HEADER_GAP = 3  # linhas de cabeçalho empilhadas (trimestre, ano, mês) contam como um cabeçalho só
MAX_PARTS = 80  # quantas linhas em sequência um total pode somar


class UnreadableFile(ValueError):
    """O arquivo não abre ou não tem nenhuma tabela com períodos."""


@dataclass(frozen=True, order=True)
class Period:
    year: int
    month: int = 0  # 0 = ano inteiro
    forecast: bool = field(default=False, compare=False)

    def __str__(self) -> str:
        return f"{self.month:02d}/{self.year}" if self.month else str(self.year)


@dataclass
class Row:
    """Uma linha da tabela, com a posição dela no arquivo para registrar a origem do número."""

    number: int
    label: str
    values: dict[int, float]  # coluna -> valor
    code: str | None = None
    ratio: bool = False  # percentual, margem ou crescimento: não entra em soma nenhuma
    parts: list[int] = field(default_factory=list)  # linhas que somam este total

    @property
    def is_total(self) -> bool:
        return bool(self.parts)


@dataclass
class Table:
    sheet: str
    header: int
    kind: str
    unit: str | None
    periods: dict[int, Period]  # coluna -> período
    rows: list[Row]
    problems: list[str] = field(default_factory=list)  # o que o analista precisa responder ou conferir
    notes: list[str] = field(default_factory=list)  # o que o programa percebeu

    @property
    def monthly(self) -> bool:
        return any(period.month for period in self.periods.values())

    @property
    def years(self) -> list[int]:
        return sorted({period.year for period in self.periods.values()})

    def source(self, row: Row, column: int) -> str:
        """Onde o número está no arquivo: 'DRE!D12'."""
        return f"{self.sheet}!{get_column_letter(column)}{row.number}"


@dataclass
class _Grid:
    """Conteúdo de uma aba, igual para Excel e CSV."""

    name: str
    values: dict[tuple[int, int], object]
    formulas: dict[tuple[int, int], str] = field(default_factory=dict)
    percent: set[tuple[int, int]] = field(default_factory=set)
    hidden: bool = False

    @property
    def size(self) -> tuple[int, int]:
        if not self.values:
            return 0, 0
        return max(row for row, _ in self.values), max(column for _, column in self.values)


def plain(text: object) -> str:
    """Minúsculas, sem acento e sem espaço sobrando."""
    without = unicodedata.normalize("NFKD", str(text or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", without).strip().lower()


def parse_number(value: object) -> float | None:
    """'(1.234,56)' -> -1234.56; '1.234 C' -> -1234; '-' -> 0. Texto que não é número -> None."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value) if np.isfinite(value) else None
    if not isinstance(value, str):
        return None
    text = value.replace("\u2212", "-").replace("\u2013", "-").replace("\xa0", " ").strip()
    if text in ("-", "- "):
        return 0.0
    side = re.search(r"(?<=[\d)])\s*([DC])$", text)
    if side:
        text = text[: side.start()]
    negative = text.startswith("(") and text.endswith(")") or bool(side and side.group(1) == "C")
    text = re.sub(r"^R\$\s*", "", text.strip("() ")).replace(" ", "")
    if text.startswith("-") or text.endswith("-"):
        negative, text = not negative, text.strip("-")
        text = re.sub(r"^R\$", "", text)
    if not re.fullmatch(r"\d[\d.,]*", text):
        return None
    if "," in text and "." in text:
        decimal = max(text.rfind(","), text.rfind("."))
        text = re.sub(r"[.,]", "", text[:decimal]) + "." + text[decimal + 1 :]
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+|\d{1,3}(,\d{3}){2,}", text):
        text = re.sub(r"[.,]", "", text)  # separador de milhar
    else:
        text = text.replace(",", ".")
    try:
        number = float(text)
    except ValueError:
        return None
    return -number if negative else number


def parse_period(value: object) -> Period | None:
    """Reconhece 2024, '2025E', 'dez/24', '31/12/2024', 'Janeiro 2025' e datas do Excel."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (datetime, date)):
        return Period(value.year, value.month) if FIRST_YEAR <= value.year <= LAST_YEAR else None
    if isinstance(value, (int, float)):
        whole = float(value).is_integer() and FIRST_YEAR <= value <= LAST_YEAR
        return Period(int(value)) if whole else None
    text = plain(value)
    mark = r"(?:\s*\(?(e|p|proj\w*|orcad\w*|orc|prev\w*|estimad\w*|budget|real\w*|a)\)?\.?)?"
    ahead = lambda found: bool(found) and not re.match(r"a$|real", found)  # noqa: E731

    def full(year: str) -> int:
        return int(year) if len(year) == 4 else 2000 + int(year)

    if match := re.fullmatch(rf"(?:ano |exercicio |dez(?:embro)? de )?(\d{{4}}){mark}", text):
        period, forecast = Period(int(match[1])), ahead(match[2])
    elif match := re.fullmatch(rf"(?:\d{{1,2}}[/.-])?(\d{{1,2}})[/.-](\d{{4}}|\d{{2}}){mark}", text):
        period, forecast = Period(full(match[2]), int(match[1])), ahead(match[3])
    elif match := re.fullmatch(rf"([a-z]{{3}})[a-z]*\.?(?:\s*(?:de|/|-|\.)\s*|\s*)(\d{{4}}|\d{{2}}){mark}", text):
        if match[1] not in MONTHS:
            return None
        period, forecast = Period(full(match[2]), MONTHS[match[1]]), ahead(match[3])
    else:
        return None
    if not FIRST_YEAR <= period.year <= LAST_YEAR or period.month > 12:
        return None
    return Period(period.year, period.month, forecast)


# ---------- Abrir o arquivo ----------

def _grids(data: bytes, name: str) -> list[_Grid]:
    if name.lower().endswith(".csv"):
        return [_csv_grid(data, name)]
    try:
        values = openpyxl.load_workbook(BytesIO(data), data_only=True)
        formulas = openpyxl.load_workbook(BytesIO(data))
    except (BadZipFile, InvalidFileException, KeyError, ValueError, OSError) as error:
        raise UnreadableFile(
            "Não consegui abrir este arquivo. Confira se é .xlsx ou .csv, sem senha. "
            "Se for .xls, abra no Excel e salve como .xlsx."
        ) from error
    grids = []
    for sheet in values.worksheets:
        twin = formulas[sheet.title]
        grid = _Grid(sheet.title, {}, hidden=sheet.sheet_state != "visible")
        for row in sheet.iter_rows():
            for cell in row:
                position = (cell.row, cell.column)
                other = twin.cell(*position)
                if other.data_type == "f":
                    grid.formulas[position] = str(other.value)
                if cell.value is None:
                    continue
                grid.values[position] = cell.value
                if "%" in (cell.number_format or ""):
                    grid.percent.add(position)
        grids.append(grid)
    return grids


def _csv_grid(data: bytes, name: str) -> _Grid:
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = data.decode("latin-1")
    lines = text.splitlines()
    delimiter = max(";\t,", key=lambda mark: sum(line.count(mark) for line in lines[:50]))
    values = {
        (row, column): cell.strip()
        for row, cells in enumerate(csv.reader(lines, delimiter=delimiter), start=1)
        for column, cell in enumerate(cells, start=1)
        if cell.strip()
    }
    return _Grid(name, values)


# ---------- Achar as tabelas ----------

def _periods(grid: _Grid, row: int, columns: int) -> dict[int, Period]:
    found = {
        column: period
        for column in range(1, columns + 1)
        if (period := parse_period(grid.values.get((row, column)))) is not None
    }
    # Linha de cabeçalho: períodos em ordem, sem voltar atrás. Uma linha de valores raramente passa por aqui.
    ordered = [(period.year, period.month or 13) for period in found.values()]
    numbers = sum(
        1 for column in range(1, columns + 1)
        if column not in found and parse_number(grid.values.get((row, column))) is not None
    )
    return found if ordered == sorted(ordered) and numbers <= len(found) / 4 else {}


def _headers(grid: _Grid) -> list[tuple[int, int, dict[int, Period]]]:
    """Cabeçalhos da aba: (primeira linha do bloco, linha escolhida, períodos)."""
    rows, columns = grid.size
    blocks: list[list[tuple[int, dict[int, Period]]]] = []
    for row in range(1, rows + 1):
        periods = _periods(grid, row, columns)
        if len(set(periods.values())) < 2:
            continue
        if blocks and row - blocks[-1][-1][0] <= MAX_HEADER_GAP:
            blocks[-1].append((row, periods))
        else:
            blocks.append([(row, periods)])
    # No bloco, vale a linha com mais períodos diferentes; no empate, a mais próxima dos dados.
    chosen = [(block[0][0], *max(block, key=lambda item: (len(set(item[1].values())), item[0]))) for block in blocks]
    most = max((len(periods) for _, _, periods in chosen), default=0)
    return [item for item in chosen if len(item[2]) >= most / 4]


def _label_column(grid: _Grid, rows: range, first_period: int) -> int:
    def texts(column: int) -> int:
        cells = (grid.values.get((row, column)) for row in rows)
        return sum(1 for cell in cells if isinstance(cell, str) and re.search(r"[A-Za-zÀ-ÿ]{2}", cell))

    return max(range(1, max(first_period, 2)), key=lambda column: (texts(column), column))


_CODE = r"\d+(?:[.\-]\d+)*\.?"
_RATIO = r"%|\bmargem\b|\bcresc|\bvar\.|variacao %|\bcagr\b|\bindice\b"


def _rows(grid: _Grid, rows: range, label_column: int, columns: list[int]) -> list[Row]:
    found = []
    for number in rows:
        label = grid.values.get((number, label_column))
        code = None
        for column in range(1, label_column):
            text = str(grid.values.get((number, column)) or "").strip()
            if re.fullmatch(_CODE, text):
                code = text.rstrip(".")
        values = {
            column: value
            for column in columns
            if (value := parse_number(grid.values.get((number, column)))) is not None
        }
        if label is None or not values:
            continue
        shown_as_percent = sum((number, column) in grid.percent for column in values) > len(values) / 2
        ratio = shown_as_percent or bool(re.search(_RATIO, plain(label)))
        found.append(Row(number, str(label).strip(), values, code, ratio))
    return found


_UNIT_PATTERNS = (
    ("R$ milhões", r"r\$\s*(milhoes|mm\b|mi\b)|em milhoes|reais milhoes"),
    ("R$ mil", r"r\$\s*(/\s*)?(mil\b|000)|em milhares|(em|reais) mil\b|mil reais|\(mil\)"),
    ("R$", r"em reais|valores em r\$|r\$\s*1,00|\(r\$\)|em r\$"),
)


def _unit(grid: _Grid, start: int, header: int) -> str | None:
    """Unidade escrita no título, no cabeçalho ou no nome da aba. Sem texto, fica sem resposta."""
    texts = [grid.name] + [
        str(value) for (row, _), value in grid.values.items()
        if start <= row <= header + 1 and isinstance(value, str)
    ]
    for text in map(plain, texts):
        for unit, pattern in _UNIT_PATTERNS:
            if re.search(pattern, text):
                return unit
    return None


_KEYWORDS = {
    INCOME: ("receita bruta", "receita liquida", "lucro bruto", "ebitda", "lucro liquido", "prejuizo", "custo", "despesas"),
    BALANCE: ("ativo circulante", "passivo circulante", "nao circulante", "patrimonio liquido", "imobilizado",
              "total do ativo", "ativo total", "capital social"),
    CASH_FLOW: ("atividades operacionais", "atividades de investimento", "atividades de financiamento"),
    CASH_BOOK: ("recebimento", "pagamento", "saldo inicial", "saldo final", "aporte", "entradas", "saidas"),
}
_TITLES = {
    INCOME: r"\bdre\b|resultado",
    BALANCE: r"\bbp\b|balanco",
    CASH_FLOW: r"\bdfc\b|demonstracao (do|dos) fluxos? de caixa",
    CASH_BOOK: r"fluxo de caixa|\bcaixa\b",
}


def _kind(title: str, labels: list[str]) -> str:
    text = [plain(label) for label in labels]
    score = {
        kind: sum(any(word in label for label in text) for word in words)
        + 3 * bool(re.search(_TITLES[kind], plain(title)))
        for kind, words in _KEYWORDS.items()
    }
    first, second = sorted(score, key=score.get, reverse=True)[:2]
    return first if score[first] >= 3 and score[first] > score[second] else UNKNOWN


# ---------- Totais ----------

def _matrix(rows: list[Row], columns: list[int]) -> np.ndarray:
    return np.array([[row.values.get(column, 0.0) for column in columns] for row in rows])


def _formula_parts(grid: _Grid, row: Row, known: set[int], columns: list[int]) -> list[int]:
    """Linhas somadas pela fórmula, quando ela só soma células da própria coluna."""
    for column in columns:
        formula = grid.formulas.get((row.number, column))
        if not formula:
            continue
        letter = get_column_letter(column)
        body = formula.replace("$", "").replace(" ", "").lstrip("=+").upper()
        body = re.sub(r"\b(SUM|SOMA)\(([^()]*)\)", lambda match: match[2].replace(",", "+").replace(";", "+"), body)
        pieces = [re.fullmatch(rf"{letter}(\d+)(?::{letter}(\d+))?", piece) for piece in body.split("+")]
        if not all(pieces):
            continue  # nesta coluna a fórmula faz outra conta; em outro ano pode ser a soma
        parts = [
            number for match in pieces
            for number in range(int(match[1]), int(match[2] or match[1]) + 1) if number in known
        ]
        if len(parts) > 1 and row.number not in parts:
            return parts
    return []


def _find_totals(grid: _Grid, rows: list[Row], columns: list[int]) -> None:
    """Marca as linhas que somam outras: pela fórmula ou, sem fórmula, pela conta feita com os números."""
    amounts = [row for row in rows if not row.ratio]
    known = {row.number for row in amounts}
    for row in amounts:
        row.parts = _formula_parts(grid, row, known, columns)
    matrix = _matrix(amounts, columns)
    index = {row.number: position for position, row in enumerate(amounts)}
    tolerance = np.maximum(np.abs(matrix) * 1e-6, 0.011)

    def visible() -> list[int]:
        """Linhas que ainda não estão dentro de um total, na ordem do arquivo."""
        inside = {index[number] for row in amounts for number in row.parts}
        return [position for position in range(len(amounts)) if position not in inside]

    changed = True
    while changed:
        changed, shown = False, visible()
        for place, position in enumerate(shown):
            row = amounts[position]
            if row.parts or not matrix[position].any():
                continue
            for around in (shown[place + 1 : place + 1 + MAX_PARTS], shown[max(0, place - MAX_PARTS) : place][::-1]):
                size = _matching_run(matrix, position, around, tolerance[position])
                if size:
                    row.parts = sorted(amounts[item].number for item in around[:size])
                    changed = True
                    break
            if changed:
                break


def _matching_run(matrix: np.ndarray, position: int, around: list[int], tolerance: np.ndarray) -> int:
    """Quantas linhas em sequência somam exatamente a linha pedida, em todos os períodos (0 = nenhuma)."""
    if len(around) < 2:
        return 0
    sums = np.cumsum(matrix[around], axis=0)
    fits = np.all(np.abs(sums - matrix[position]) <= tolerance, axis=1)
    filled = np.cumsum(matrix[around].any(axis=1))
    for size in np.flatnonzero(fits) + 1:
        if filled[size - 1] >= 2:
            return int(size)
    return 0


# ---------- Conferências ----------

def _check(grid: _Grid, table: Table, last_row: int, today: date) -> None:
    columns = list(table.periods)
    if table.unit is None:
        largest = max((abs(value) for row in table.rows if not row.ratio for value in row.values.values()), default=0)
        table.problems.append(
            f"A unidade não está escrita (R$, R$ mil ou R$ milhões). O maior valor é {_shown(largest)}."
        )
    if table.kind == UNKNOWN:
        table.problems.append("Não identifiquei o tipo da tabela: DRE, balanço ou fluxo de caixa?")
    errors = [
        f"{get_column_letter(column)}{row}" for (row, column), value in grid.values.items()
        if table.header < row <= last_row and isinstance(value, str) and value.startswith("#") and value[1:2].isupper()
    ]
    if errors:
        table.problems.append(f"{len(errors)} célula(s) com erro de fórmula: {_listed(errors)}.")
    empty = [
        f"{get_column_letter(column)}{row}" for (row, column) in grid.formulas
        if table.header < row <= last_row and column in table.periods and (row, column) not in grid.values
    ]
    if empty:
        table.problems.append(
            f"{len(empty)} fórmula(s) sem resultado gravado: {_listed(empty)}. Abra no Excel, salve e envie de novo."
        )
    repeated = _repeated(table)
    if repeated:
        table.problems.append(f"Período repetido no cabeçalho: {_listed(repeated)}. Qual coluna vale?")
    if table.monthly:
        months = {year: {p.month for p in table.periods.values() if p.year == year and p.month} for year in table.years}
        partial = [f"{year} ({len(found)} meses)" for year, found in months.items() if 0 < len(found) < 12]
        if partial and table.kind != BALANCE:
            table.notes.append(f"Ano incompleto: {_listed(partial)}.")
        _check_year_columns(table)
    for row in table.rows:
        if re.match(r"(sub)?total\b", plain(row.label)) and not row.parts and any(row.values.values()):
            table.problems.append(f"Linha {row.number}, {row.label}: não bate com a soma das linhas em volta.")
    _check_details(table)
    forecast = [p for p in table.periods.values() if p.forecast]
    running = [p for p in table.periods.values() if not p.forecast and _end(p) > today]
    if running and not forecast:
        table.problems.append(
            f"Até que período os números são realizados? O arquivo não diz, e vai até {max(running)}, "
            "que ainda não terminou."
        )
    if table.kind == INCOME:
        _check_signs(table, columns)
    if table.kind == BALANCE:
        _check_balance(table, columns)


def _end(period: Period) -> date:
    month = period.month or 12
    return date(period.year + month // 12, month % 12 + 1, 1)


def _shown(value: float) -> str:
    return f"{value:,.0f}".replace(",", ".")


def _listed(items: list[str], limit: int = 5) -> str:
    return ", ".join(items[:limit]) + (f" e mais {len(items) - limit}" if len(items) > limit else "")


def _repeated(table: Table) -> list[str]:
    seen: dict[Period, int] = {}
    for period in table.periods.values():
        seen[period] = seen.get(period, 0) + 1
    return [str(period) for period, times in seen.items() if times > 1]


def _check_year_columns(table: Table) -> None:
    """Quando há meses e o total do ano na mesma tabela, os dois precisam bater."""
    if table.kind == BALANCE:
        return
    for column, period in table.periods.items():
        months = [c for c, other in table.periods.items() if other.year == period.year and other.month]
        if period.month or len(months) != 12:
            continue
        wrong = [
            str(row.number) for row in table.rows
            if not row.ratio and not _is_stock(row) and column in row.values
            and abs(sum(row.values.get(c, 0) for c in months) - row.values[column]) > 1
        ]
        if wrong:
            table.problems.append(f"{period}: a soma dos meses não bate com a coluna do ano nas linhas {_listed(wrong)}.")


def _check_details(table: Table) -> None:
    """Total cuja abertura só existe em alguns períodos: nos outros, vale o total, não o detalhe."""
    by_number = {row.number: row for row in table.rows}
    for row in table.rows:
        parts = [by_number[number] for number in row.parts if number in by_number]
        missing = [
            period for column, period in table.periods.items()
            if parts and abs(sum(part.values.get(column, 0) for part in parts) - row.values.get(column, 0))
            > max(1e-6 * abs(row.values.get(column, 0)), 0.011)
        ]
        if missing:
            table.problems.append(
                f"Linha {row.number}, {row.label}: de {min(missing)} a {max(missing)}, o detalhe não soma o total "
                f"em {len(missing)} período(s). Nesses períodos, vale o total?"
            )


_EXPENSE = r"^(\(-\)\s*)?(custo|cpv|cmv|despesa|imposto|deduc|deprecia|amortiza)"


def _check_signs(table: Table, columns: list[int]) -> None:
    expenses = [row for row in table.rows if not row.ratio and re.search(_EXPENSE, plain(row.label))]
    totals = {f"{row.number} ({row.label})": sum(row.values.get(c, 0) for c in columns) for row in expenses}
    positive = [name for name, value in totals.items() if value > 0]
    negative = [name for name, value in totals.items() if value < 0]
    if positive and not negative:
        table.notes.append("Custos e despesas estão positivos: o programa troca o sinal ao levar para o modelo.")
    elif positive and negative:
        few, usual = (positive, "negativos") if len(positive) <= len(negative) else (negative, "positivos")
        table.problems.append(
            f"Custos e despesas estão {usual}, menos na linha {_listed(few)}. Está certo ou o sinal foi trocado?"
        )


def _check_balance(table: Table, columns: list[int]) -> None:
    def find(pattern: str) -> Row | None:
        return next((row for row in table.rows if re.search(pattern, plain(row.label))), None)

    assets = find(r"^(total (do )?ativo|ativo total|ativo$)")
    liabilities = find(r"^(total (do )?passivo.*(patrimonio|pl\b)|passivo (e|\+) (patrimonio|pl\b)|passivo total|total (do )?passivo$|passivo$)")
    if assets is None or liabilities is None:
        table.problems.append("Não achei o total do ativo e o total do passivo para conferir se o balanço fecha.")
        return
    for column in columns:
        gap = assets.values.get(column, 0) - abs(liabilities.values.get(column, 0))
        if abs(gap) > 1:
            table.problems.append(f"{table.periods[column]}: o balanço não fecha. Ativo − passivo e PL = {_shown(gap)}.")


# ---------- Balancete ----------

_TRIAL_COLUMNS = {
    "before": r"^saldo (anterior|inicial)", "debit": r"^debitos?$", "credit": r"^creditos?$",
    "after": r"^saldo( atual| final)?$",
}


def _trial_balance(grid: _Grid) -> Table | None:
    """Balancete: saldo anterior, débito, crédito e saldo atual, com o código da conta."""
    rows, columns = grid.size
    for header in range(1, min(rows, 30) + 1):
        places = {
            name: column for name, pattern in _TRIAL_COLUMNS.items() for column in range(1, columns + 1)
            if re.search(pattern, plain(grid.values.get((header, column))))
        }
        if len(places) == 4:
            break
    else:
        return None
    label = _label_column(grid, range(header + 1, rows + 1), min(places.values()))
    order = [places[name] for name in ("before", "debit", "credit", "after")]
    found = _rows(grid, range(header + 1, rows + 1), label, order)
    texts = [str(value) for (row, _), value in sorted(grid.values.items()) if row < header]
    dates = [parse_period(piece) for text in texts for piece in re.findall(r"\d{1,2}/\d{1,2}/\d{4}|\d{1,2}/\d{4}", text)]
    period = max((item for item in dates if item), default=None)
    table = Table(grid.name, header, TRIAL_BALANCE, _unit(grid, 1, header), {order[3]: period} if period else {}, found)
    if period is None:
        table.problems.append("O balancete não diz de que mês é.")
    if table.unit is None:
        table.unit = "R$"
        table.notes.append("Sem unidade escrita: balancete sai do sistema contábil em R$. Confira a ordem de grandeza.")
    wrong = [
        row.code or str(row.number) for row in found
        if not any(
            abs(row.values.get(order[0], 0) + side * (abs(row.values.get(order[1], 0)) - abs(row.values.get(order[2], 0)))
                - row.values.get(order[3], 0)) <= 0.02
            for side in (1, -1)
        )
    ]
    if wrong:
        table.problems.append(f"Saldo anterior + débitos − créditos não dá o saldo atual em: {_listed(wrong)}.")
    by_code = {row.code: row for row in found if row.code}
    for code, row in by_code.items():
        children = [other for other in by_code.values() if other.code.rpartition(".")[0] == code]
        if not children:
            continue
        row.parts = [child.number for child in children]
        gap = row.values.get(order[3], 0) - sum(child.values.get(order[3], 0) for child in children)
        if abs(gap) > 0.02:
            table.problems.append(f"Conta {code} {row.label}: as contas abaixo não somam o total (diferença {_shown(gap)}).")
    return table


# ---------- Entrada principal ----------

def read_client_file(data: bytes, name: str, today: date) -> list[Table]:
    """Tabelas do arquivo, na ordem em que aparecem."""
    tables = []
    for grid in _grids(data, name):
        trial = _trial_balance(grid)
        if trial is not None:
            tables.append(trial)
            continue
        headers = _headers(grid)
        for place, (start, header, periods) in enumerate(headers):
            last = headers[place + 1][0] - 1 if place + 1 < len(headers) else grid.size[0]
            body = range(header + 1, last + 1)
            label = _label_column(grid, body, min(periods))
            rows = _rows(grid, body, label, list(periods))
            if len(rows) < 2:
                continue
            top = headers[place - 1][1] + 1 if place else 1
            title = " ".join([grid.name] + [
                str(value) for (row, _), value in sorted(grid.values.items())
                if max(top, start - 4) <= row <= header and isinstance(value, str) and parse_period(value) is None
            ])
            if place and len(headers) > 1:  # aba com várias tabelas: o nome dela não diz o tipo de cada uma
                title = title.removeprefix(grid.name)
            table = Table(
                grid.name, header, _kind(title, [row.label for row in rows]),
                _unit(grid, max(top, start - 4), header), periods, rows,
            )
            if grid.hidden:
                table.notes.append("A aba está oculta no arquivo.")
            _find_totals(grid, rows, list(periods))
            _check(grid, table, last, today)
            tables.append(table)
    if not tables:
        raise UnreadableFile("Não achei nenhuma tabela com anos ou meses no cabeçalho.")
    return tables


_STOCK = r"^saldo|saldo (inicial|final|acumulado)|caixa (inicial|final)|caixa no (inicio|fim)|acumulado"


def _is_stock(row: Row) -> bool:
    return bool(re.search(_STOCK, plain(row.label)))


def yearly(table: Table) -> pd.DataFrame:
    """Valores por ano, na unidade do arquivo. Mês vira ano pela soma; saldo, pelo primeiro ou último mês."""
    data = {}
    for year in table.years:
        whole = [c for c, p in table.periods.items() if p.year == year and not p.month]
        months = [c for c, p in table.periods.items() if p.year == year and p.month]
        column = []
        for row in table.rows:
            available = [c for c in months if c in row.values]
            if whole:
                column.append(row.values.get(whole[-1]))
            elif not available or row.ratio:
                column.append(None)
            elif table.kind in (BALANCE, TRIAL_BALANCE) or _is_stock(row):
                opening = bool(re.search(r"inicial|inicio|anterior", plain(row.label)))
                column.append(row.values[available[0 if opening else -1]])
            else:
                column.append(sum(row.values[c] for c in available))
        data[year] = column
    return pd.DataFrame(data, index=pd.MultiIndex.from_tuples(
        [(row.number, row.label) for row in table.rows], names=["linha", "conta"]
    ))
