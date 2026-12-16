"""Preenche o modelo com as demonstrações de uma companhia aberta (dados abertos da CVM)."""

from dataclasses import dataclass, field
from datetime import date
from functools import lru_cache

import openpyxl
import pandas as pd
from openpyxl.workbook import Workbook

from src.config import MODEL_PATH
from src.entrada.cvm import download, read_share_count, read_statements
from src.excel.writer import Inputs
from src.padronizacao.cvm_accounts import (
    EQUITY_METHOD,
    PROFIT,
    SKIP,
    Line,
    classify,
    equity_movements,
)
from src.valuation.assumptions import LOG_ROWS, format_value

LAST_YEAR = 2025  # último exercício com DFP publicada; muda quando sair a DFP seguinte
PENDING = "PENDENTE"
REVIEW = "Revisar classificação"
SOURCE_ROWS_START = 7


@dataclass(frozen=True)
class Datum:
    """Número que não vem das demonstrações, com a origem dele."""

    sheet: str
    cell: str
    name: str
    value: float | date
    period: str
    source: str
    percent: bool = True
    reason: str = ""  # preenchido = premissa decidida pelo analista, registrada em LogPremissas


@dataclass(frozen=True)
class Company:
    name: str
    ticker: str
    cnpj: str
    sector: str
    data: tuple[Datum, ...] = ()
    consulted: date | None = None  # data da consulta e da decisão


_DAMODARAN = "Damodaran, 01/07/2026 (tabela do InvestLog)"
_WEG_DATA = (
    Datum("Empresa", "C17", "Preço", 46.54, "15/12/2026", "ibovX, fechamento da WEGE3", percent=False),
    Datum("Empresa", "C18", "Data da cotação", date(2026, 12, 15), "15/12/2026", "ibovX", percent=False),
    Datum("WACC", "C22", "Juro do Treasury de 10 anos", 0.0486, "14/12/2026", "FRED, série DGS10"),
    Datum("WACC", "C23", "Inflação de longo prazo no Brasil", 0.0402, "2028", "Focus de 04/12/2026 (Sou Brasília)"),
    Datum("WACC", "C24", "Inflação de longo prazo nos EUA", 0.0207, "15/12/2026", "FRED, série T10YIE"),
    Datum(
        "Empresa", "C24", "Alíquota no ano 1", 0.17, "Ano 1", "DRE, linha da alíquota efetiva (LTM)",
        reason="Alíquota efetiva de 17% no LTM; sobe até 34% porque o benefício pode não durar",
    ),
    Datum(
        "WACC", "C6", "Taxa livre de risco", 0.0686, "Todos", "Conta em WACC!C22:C25",
        reason="Juro dos EUA convertido para R$ com IPCA de 4%; a NTN-F embute inflação perto de 6,7%",
    ),
    Datum(
        "WACC", "C7", "Beta desalavancado", 1.04, "Todos", "Damodaran, betas dos EUA de janeiro de 2026",
        percent=False,
        reason="Média de equipamentos elétricos (1,19) e máquinas (0,89), corrigidos pelo caixa",
    ),
    Datum(
        "WACC", "C8", "Dívida ÷ equity alvo", 0.023, "Todos", "BP em 30/09/2026 e cotação de 15/12/2026",
        reason="Estrutura atual a valor de mercado: dívida bruta com arrendamentos ÷ valor de mercado",
    ),
    Datum(
        "WACC", "C11", "Prêmio de risco de mercado", 0.042, "Todos", _DAMODARAN,
        reason="Prêmio de mercado maduro: 7,30% do Brasil menos 3,10% de risco-país",
    ),
    Datum(
        "WACC", "C12", "Prêmio de risco país", 0.031, "Todos", _DAMODARAN,
        reason="Somado porque o juro de partida é o dos EUA",
    ),
    Datum(
        "WACC", "C15", "Custo da dívida antes do IR", 0.0885, "Todos", _DAMODARAN,
        reason="Estimativa: taxa livre de risco + 1,99% de spread soberano; falta o custo real na nota",
    ),
    Datum(
        "DCF", "C5", "Crescimento na perpetuidade", 0.055, "Perpetuidade", "Focus de 04/12/2026 (Sou Brasília)",
        reason="Inflação de 4% + cerca de 1,5% real, perto do PIB projetado para 2028 (1,6%)",
    ),
)

COMPANIES = {
    "WEG (WEGE3)": Company(
        "WEG S.A.",
        "WEGE3",
        "84.429.695/0001-11",
        "Máquinas e equipamentos",
        data=_WEG_DATA,
        consulted=date(2026, 12, 16),
    ),
}

# O que a CVM não publica em dados estruturados: (aba, código, o que falta, onde procurar).
MISSING = (
    ("DRE", "DADU", "Depreciação de direito de uso", "Nota de arrendamentos ou de imobilizado"),
    ("DRE", "NREC", "Itens não recorrentes", "Julgamento do analista, com o release de resultados"),
    ("DRE", "RB / DED", "Receita bruta e deduções", "Nota de receita"),
    ("BP", "RSAC", "Risco sacado, se houver", "Nota de fornecedores"),
    ("DFC", "ARRP", "Pagamento de arrendamentos", "Nota de arrendamentos"),
    ("DivLiquida", "Cronograma", "Vencimentos da dívida por ano", "Nota de empréstimos"),
    (
        "DivLiquida",
        "Covenants",
        "Contrato ou covenant que inclua os dividendos a pagar na dívida líquida (sem ele, ficam fora)",
        "Nota de empréstimos e escrituras de debêntures",
    ),
    ("WACC", "Kd", "Custo da dívida em reais (o modelo usa uma estimativa)", "Nota de empréstimos"),
    ("Empresa", "Preço", "Cotação da ação e data", "B3"),
)


@dataclass
class Filled:
    inputs: Inputs
    problems: list[str] = field(default_factory=list)


@lru_cache(maxsize=1)
def _model_rows() -> dict[str, tuple[str, int]]:
    """Onde fica cada código do Catalogo: {código: (aba, linha)}, lido do próprio modelo."""
    workbook = openpyxl.load_workbook(MODEL_PATH)
    codes = {row[0].value for row in workbook["Catalogo"]["B6:B91"]}
    return {
        cell.value: (sheet, cell.row)
        for sheet in ("DRE", "BP", "DFC")
        for row in workbook[sheet].iter_rows(min_row=7, min_col=9)
        for cell in row
        if isinstance(cell.value, str) and cell.value in codes
    }


def _document(row: pd.Series) -> str:
    kind = "DFP" if row["DT_REFER"].endswith("12-31") else "ITR"
    label = f"CVM — {kind} {pd.Timestamp(row['DT_REFER']):%d/%m/%Y} consolidado, versão {row['VERSAO']}"
    return label + (" (coluna comparativa)" if row["DT_FIM_EXERC"] != row["DT_REFER"] else "")


def _accounts(data: pd.DataFrame, statement: str, end: str) -> tuple[pd.DataFrame, str]:
    """Contas de uma demonstração no período que termina em `end`, da publicação mais recente."""
    kinds = ["DFC_MI", "DFC_MD"] if statement == "DFC" else [statement]
    rows = data[data["statement"].isin(kinds) & (data["DT_FIM_EXERC"] == end)]
    if statement not in ("BPA", "BPP"):
        rows = rows[rows["DT_INI_EXERC"] == f"{end[:4]}-01-01"]
    if statement == "DMPL":
        rows = rows[rows["COLUNA_DF"].str.strip() == "Patrimônio Líquido Consolidado"]
    if rows.empty:
        raise ValueError(f"A CVM não tem {statement} consolidado da empresa até {end}.")
    rows = rows[rows["DT_REFER"] == rows["DT_REFER"].max()]
    table = rows.rename(columns={"CD_CONTA": "code", "DS_CONTA": "name_"})[["code", "name_", "value"]]
    return table, _document(rows.iloc[0])


def _cash_flow(lines: dict[str, Line], income: dict[str, Line]) -> dict[str, Line]:
    """Ajusta a DFC para o formato do modelo, que parte do lucro líquido."""

    def amount(source: dict[str, Line], code: str) -> float:
        return source[code].value if code in source else 0.0

    current, deferred = amount(income, "IRC"), amount(income, "IRD")
    before_tax = sum(
        amount(income, code)
        for code in ("RL", "CPV", "DV", "DGA", "PERD", "OROD", "EQP", "RF", "DF")
    )
    net_income = before_tax + current + deferred + amount(income, "LLDESC")
    base = amount(lines, PROFIT)
    if deferred and "DIRD" not in lines and base != net_income:
        lines["DIRD"] = Line(-deferred, ["3.08.02"])
        base += deferred
    rest = base - net_income  # quando a DFC parte do lucro antes do IR, é o IR corrente
    if abs(rest) > 1:
        lines.setdefault("DOCG", Line()).add(rest, "3.08.01")
    # O modelo já desconta a equivalência da DRE; só uma eventual diferença entra aqui.
    equity_gap = amount(lines, EQUITY_METHOD) + amount(income, "EQP")
    if abs(equity_gap) > 1:
        lines.setdefault("DPRO", Line()).add(equity_gap, "6.01 equivalência")
    return lines


def fill(company: Company, last_year: int, reference: date, today: date) -> Filled:
    """Monta as entradas do modelo com 5 anos, a data-base e os acumulados para o LTM."""
    annual = [download("DFP", year) for year in range(last_year - 4, last_year + 1)]
    quarterly = [download("ITR", year) for year in (last_year, last_year + 1)]
    data = pd.concat([read_statements(path, company.cnpj) for path in annual + quarterly])

    result = Filled({"Empresa": _company_cells(company, last_year, reference)})
    sources: list[tuple] = []
    rows = _model_rows()

    def put(column: str, period: str, lines: dict[str, Line], document: str) -> None:
        for code, line in lines.items():
            if code in (SKIP, PROFIT, EQUITY_METHOD):
                continue
            sheet, row = rows[code]
            value = round(line.value, 2)
            result.inputs.setdefault(sheet, {})[f"{column}{row}"] = value
            note = f"{REVIEW}: {'; '.join(line.review)}" if line.review else ""
            sources.append(
                (sheet, code, period, value, document, f"Conta {' + '.join(line.accounts)}", today, note)
            )

    years = {column: last_year - 4 + index for index, column in enumerate("CDEFG")}
    prior = reference.replace(year=reference.year - 1)
    flows = {column: f"{year}-12-31" for column, year in years.items()}
    flows |= {"I": reference.isoformat(), "J": prior.isoformat()}
    names = {column: str(year) for column, year in years.items()}
    names |= {"I": f"Acum. até {reference:%d/%m/%Y}", "J": f"Acum. até {prior:%d/%m/%Y}"}

    for column, end in flows.items():
        table, document = _accounts(data, "DRE", end)
        income, problems = classify("DRE", table)
        put(column, names[column], income, document)
        table, document = _accounts(data, "DFC", end)
        cash, more = classify("DFC", table)
        put(column, names[column], _cash_flow(cash, income), document)
        result.problems += [f"{names[column]} — {item}" for item in problems + more]
        balances = table.set_index("code")["value"]
        if column == "C":
            put("C", names["C"], {"CXI": Line(balances["6.05.01"], ["6.05.01"])}, document)
        if column == "J":
            put("H", "LTM", {"CXI": Line(balances["6.05.02"], ["6.05.02"])}, document)

    stocks = {column: f"{year}-12-31" for column, year in years.items()} | {"H": reference.isoformat()}
    for column, end in stocks.items():
        label = names.get(column, f"{reference:%d/%m/%Y}")
        for statement in ("BPA", "BPP"):
            table, document = _accounts(data, statement, end)
            lines, problems = classify(statement, table)
            if statement == "BPA":
                goodwill = table[
                    table["code"].str.startswith("1.02.04.")
                    & table["name_"].str.contains("goodwill|ágio", case=False)
                ]
                if not goodwill.empty:
                    lines["GW"] = Line(goodwill["value"].iloc[0], [goodwill["code"].iloc[0]])
            put(column, label, lines, document)
            result.problems += [f"{label} — {item}" for item in problems]
        if column in "DEFG":
            table, document = _accounts(data, "DMPL", end)
            put(column, label, equity_movements(table), document)

    shares = read_share_count(quarterly[-1], company.cnpj)
    shares = shares[shares["DT_REFER"] == reference.isoformat()].iloc[-1]
    net = (int(shares["QT_ACAO_TOTAL_CAP_INTEGR"]) - int(shares["QT_ACAO_TOTAL_TESOURO"])) / 1_000
    result.inputs["Empresa"]["C16"] = net
    document = f"CVM — ITR {reference:%d/%m/%Y}, composição do capital"
    sources.append(
        ("Empresa", "Ações (mil)", f"{reference:%d/%m/%Y}", net, document, "Emitidas − tesouraria", today, "")
    )
    result.inputs["LogPremissas"] = _log_cells(company)
    for item in company.data:
        result.inputs.setdefault(item.sheet, {})[item.cell] = item.value
        sources.append(
            (item.sheet, item.name, item.period, item.value, item.source, item.cell, company.consulted, item.reason)
        )
    for sheet, code, what, where in MISSING:
        if not any(source[1] == code for source in sources):
            sources.append((sheet, code, "Todos", PENDING, "Não está nos dados estruturados", where, today, what))
    for problem in result.problems:
        sources.append(("—", "—", "—", PENDING, "CVM", "Leitura das contas", today, problem))
    result.inputs["Fontes"] = _source_cells(sources)
    return result


def latest_quarter(company: Company, last_year: int = LAST_YEAR) -> date:
    """Data do ITR mais recente depois do último exercício completo."""
    shares = read_share_count(download("ITR", last_year + 1), company.cnpj)
    return date.fromisoformat(shares["DT_REFER"].max())


def accumulated(company: Company, end: date) -> dict[str, float]:
    """Receita, EBITDA, lucros, caixa operacional e capex acumulados no ano até `end`."""
    data = read_statements(download("ITR", end.year), company.cnpj)
    income = classify("DRE", _accounts(data, "DRE", end.isoformat())[0])[0]
    table = _accounts(data, "DFC", end.isoformat())[0]
    cash, totals = classify("DFC", table)[0], table.set_index("code")["value"]

    def amount(lines: dict[str, Line], *codes: str) -> float:
        return sum(lines[code].value for code in codes if code in lines)

    ebit = amount(income, "RL", "CPV", "DV", "DGA", "PERD", "OROD")
    before_tax = ebit + amount(income, "EQP", "RF", "DF")
    return {
        "receita líquida": amount(income, "RL"),
        "EBITDA": ebit + amount(cash, "DDA"),
        "lucro líquido": before_tax + amount(income, "IRC", "IRD", "LLDESC"),
        "lucro líquido (controladores)": amount(income, "LLCONT"),
        "caixa operacional": float(totals["6.01"]),
        "capex": -amount(cash, "CAPEXI", "CAPEXN"),
    }


def _log_cells(company: Company) -> dict:
    """Registro em LogPremissas das premissas já decididas para a empresa."""
    cells = {}
    for row, item in zip(LOG_ROWS, (item for item in company.data if item.reason)):
        shown = format_value(item.value, item.percent)
        content = (
            f"{company.consulted:%d/%m/%Y}", item.name, "Todos", "—", shown, item.reason, item.source, "Analista",
        )
        cells |= {f"{column}{row}": value for column, value in zip("BCDEFGHI", content)}
    return cells


def _company_cells(company: Company, last_year: int, reference: date) -> dict:
    quarter = (reference.month - 1) // 3 + 1
    return {
        "C4": company.name,
        "C5": company.ticker,
        "C6": company.cnpj,
        "C7": company.sector,
        "C8": 4,
        "C9": f"CVM — DFP {last_year} e ITR {quarter}T{reference:%y} (consolidado)",
        "C10": last_year,
        "C11": reference,
    }


def _source_cells(sources: list[tuple]) -> dict:
    cells = {}
    for row, source in enumerate(sources, start=SOURCE_ROWS_START):
        for column, value in zip("BCDEFGHI", source):
            cells[f"{column}{row}"] = f"{value:%d/%m/%Y}" if isinstance(value, date) else value
    return cells


def open_items(workbook: Workbook) -> tuple[list[str], list[str]]:
    """Lê da aba Fontes o que está pendente e o que o analista precisa revisar."""
    pending, review = [], []
    for row in workbook["Fontes"].iter_rows(min_row=SOURCE_ROWS_START, min_col=2, max_col=9, values_only=True):
        _, _, period, value, _, where, _, note = row
        if value == PENDING:
            pending.append(f"{note} — {where}" if where else str(note))
        elif note and str(note).startswith(REVIEW):
            review.append(f"{period}: {str(note).removeprefix(REVIEW + ': ')}")
    return pending, review
