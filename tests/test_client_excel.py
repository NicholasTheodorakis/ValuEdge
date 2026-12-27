"""Leitura do Excel de empresa fechada, sem IA. Só empresas e números fictícios."""

from datetime import date, datetime
from io import BytesIO

import openpyxl
import pytest

from src.entrada.client_excel import (
    BALANCE,
    CASH_BOOK,
    INCOME,
    TRIAL_BALANCE,
    UNKNOWN,
    Period,
    Table,
    UnreadableFile,
    parse_number,
    parse_period,
    read_client_file,
    yearly,
)

TODAY = date(2026, 12, 27)


def _file(sheets: dict[str, list[list]], hidden: tuple[str, ...] = ()) -> bytes:
    book = openpyxl.Workbook()
    book.remove(book.active)
    for name, rows in sheets.items():
        sheet = book.create_sheet(name)
        for row in rows:
            sheet.append(row)
        if name in hidden:
            sheet.sheet_state = "hidden"
    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def _read(sheets: dict[str, list[list]], **options: tuple) -> list[Table]:
    return read_client_file(_file(sheets, **options), "empresa.xlsx", TODAY)


def _parts(table: Table) -> dict[str, list[str]]:
    names = {row.number: row.label for row in table.rows}
    return {row.label: [names[number] for number in row.parts] for row in table.rows if row.is_total}


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("1.234,56", 1234.56), ("(1.234,56)", -1234.56), ("-1.234", -1234), ("R$ 1.000", 1000), ("1234.56", 1234.56),
        ("1,234,567.89", 1234567.89), ("12,5", 12.5), ("1.250,00 D", 1250), ("1.250,00 C", -1250), ("-", 0),
        ("1.250-", -1250), ("- R$ 300,00", -300), (7, 7), ("n.d.", None), ("12,5%", None), ("Total", None),
        (None, None), (True, None), ("(R$ 2.000)", -2000),
    ],
)
def test_numbers_typed_as_text(text: object, expected: float | None) -> None:
    assert parse_number(text) == (None if expected is None else pytest.approx(expected))


@pytest.mark.parametrize(
    ("text", "expected", "forecast"),
    [
        (2024, Period(2024), False), ("2024", Period(2024), False), ("2027E", Period(2027), True),
        ("2026 (proj)", Period(2026), True), ("2025 Realizado", Period(2025), False), ("dez/24", Period(2024, 12), False),
        ("31/12/2024", Period(2024, 12), False), ("Janeiro de 2025", Period(2025, 1), False),
        (datetime(2025, 3, 1), Period(2025, 3), False), ("mar-26 orçado", Period(2026, 3), True),
        ("1T25", None, False), ("abc/24", None, False), (1500, None, False), ("13/2024", None, False),
        ("Receita", None, False),
    ],
)
def test_periods_in_the_header(text: object, expected: Period | None, forecast: bool) -> None:
    found = parse_period(text)
    assert found == expected and (found is None or found.forecast is forecast)


INCOME_ROWS = [
    ["Padaria Fictícia Ltda."],
    ["DRE gerencial (em milhares de reais)"],
    [],
    [None, "Conta", 2023, 2024, 2025],
    [None, "Receita bruta", "1.000,0", "1.200,0", "1.500,0"],
    [None, "  Loja", 700, 800, 1_000],
    [None, "  Encomendas", 300, 400, 500],
    [None, "Impostos sobre vendas", -100, -120, -150],
    [None, "Receita líquida", 900, 1_080, 1_350],
    [None, "Custo dos produtos", -500, -600, -700],
    [None, "Lucro bruto", 400, 480, 650],
    [None, "Margem bruta", 0.444, 0.444, 0.481],
    [None, "Despesas com pessoal", -150, -160, -200],
    [None, "Despesas gerais", -50, -60, -90],
    [None, "Total das despesas", -200, -220, -290],
    [None, "EBITDA", 200, 260, 360],
]


def test_messy_income_statement() -> None:
    (table,) = _read({"Plan1": INCOME_ROWS})
    assert (table.kind, table.unit, table.header, table.years) == (INCOME, "R$ mil", 4, [2023, 2024, 2025])
    # Total em cima do detalhe, total embaixo e resultado que soma outros totais.
    assert _parts(table) == {
        "Receita bruta": ["Loja", "Encomendas"],
        "Receita líquida": ["Receita bruta", "Impostos sobre vendas"],
        "Lucro bruto": ["Receita líquida", "Custo dos produtos"],
        "Total das despesas": ["Despesas com pessoal", "Despesas gerais"],
        "EBITDA": ["Lucro bruto", "Total das despesas"],
    }
    assert [row.label for row in table.rows if row.ratio] == ["Margem bruta"]
    assert table.problems == []
    receipts = table.rows[0]
    assert receipts.values[5] == 1_500 and table.source(receipts, 5) == "Plan1!E5"


def test_each_doubt_becomes_a_question() -> None:
    rows = [list(row) for row in INCOME_ROWS]
    rows[1] = ["DRE gerencial"]  # sem unidade
    rows[9][2:] = [500, 600, 700]  # custo com o sinal trocado
    rows[14][4] = -300  # total digitado errado
    rows[3][4] = "2027"
    (table,) = _read({"Plan1": rows})
    text = " ".join(table.problems)
    assert "A unidade não está escrita" in text and "O maior valor é 1.500" in text
    assert "Total das despesas: não bate" in text
    assert "menos na linha 10 (Custo dos produtos)" in text
    assert "Até que período os números são realizados?" in text and "2027" in text


def test_marked_forecast_needs_no_question() -> None:
    rows = [list(row) for row in INCOME_ROWS]
    rows[3][4] = "2027E"
    (table,) = _read({"Plan1": rows})
    assert table.problems == [] and table.periods[5].forecast


def test_detail_that_exists_only_in_some_years() -> None:
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "DRE"
    for row in (["R$ mil", 2023, 2024], ["Receita bruta", 900, 1_000], ["Custo", -300, -350],
                ["Despesas com pessoal", -200, "=C5+C6"], ["Salários", None, -150], ["Encargos", None, -70]):
        sheet.append(row)
    buffer = BytesIO()
    book.save(buffer)
    (table,) = read_client_file(buffer.getvalue(), "x.xlsx", TODAY)
    assert _parts(table)["Despesas com pessoal"] == ["Salários", "Encargos"]  # pela fórmula de 2024
    text = " ".join(table.problems)
    assert "1 fórmula(s) sem resultado gravado: C4" in text  # o arquivo não passou pelo Excel
    assert "Linha 4, Despesas com pessoal" in text and "vale o total?" in text


def test_two_tables_in_the_same_sheet_and_a_balance_that_does_not_close() -> None:
    balance = [
        [], [], ["Balanço patrimonial (R$ mil)"], ["Conta", None, "31/12/2024", "31/12/2025"],
        ["Total do ativo", None, 500, 640], ["Ativo circulante", None, 200, 240], ["Imobilizado", None, 300, 400],
        ["Total do passivo e patrimônio líquido", None, 500, 630], ["Passivo circulante", None, 150, 180],
        ["Patrimônio líquido", None, 350, 450],
    ]
    income, sheet = _read({"Demonstrações": INCOME_ROWS + balance})
    assert (income.kind, sheet.kind) == (INCOME, BALANCE)
    assert sheet.problems == ["12/2025: o balanço não fecha. Ativo − passivo e PL = 10."]
    assert yearly(sheet)[2025].iloc[0] == 640


def test_monthly_cash_book_becomes_yearly() -> None:
    months = [datetime(2025, month, 1) for month in range(1, 13)]
    rows = [
        ["Fluxo de caixa em R$"], ["Mês", *months, "2025"], ["Saldo inicial", *range(100, 220, 10), 100],
        ["Recebimentos", *[50] * 12, 600], ["Pagamentos", *[-40] * 12, -480], ["Saldo final", *range(110, 230, 10), 220],
    ]
    (table,) = _read({"Caixa": rows})
    assert (table.kind, table.unit, table.monthly, table.problems) == (CASH_BOOK, "R$", True, [])
    assert list(yearly(table)[2025]) == [100, 600, -480, 220]
    rows = [row[:-1] for row in rows]  # sem a coluna do ano, o programa soma os meses e respeita os saldos
    (table,) = _read({"Caixa": rows})
    assert list(yearly(table)[2025]) == [100, 600, -480, 220]
    rows[1] = rows[1][:10]
    (table,) = _read({"Caixa": [row[:10] for row in rows]})
    assert table.notes == ["Ano incompleto: 2025 (9 meses)."]


def test_year_column_that_differs_from_the_months() -> None:
    months = [datetime(2025, month, 1) for month in range(1, 13)]
    (table,) = _read({"Caixa": [
        ["Fluxo de caixa (R$ mil)"], ["Mês", *months, 2025], ["Recebimentos", *[50] * 12, 650], ["Pagamentos", *[-40] * 12, -480],
    ]})
    assert table.problems == ["2025: a soma dos meses não bate com a coluna do ano nas linhas 3."]


TRIAL = """Balancete de verificação;;;;;
Período: 01/12/2025 a 31/12/2025;;;;;
Código;Descrição;Saldo anterior;Débito;Crédito;Saldo atual
1;ATIVO;1.000,00 D;500,00;300,00;1.200,00 D
1.1;CIRCULANTE;400,00 D;500,00;300,00;600,00 D
1.1.01;Caixa e bancos;100,00 D;300,00;200,00;200,00 D
1.1.02;Clientes à vista;300,00 D;200,00;100,00;400,00 D
1.2;NÃO CIRCULANTE;600,00 D;0,00;0,00;600,00 D
2;PASSIVO;1.000,00 C;300,00;500,00;1.200,00 C
"""


def test_trial_balance_from_the_accounting_system() -> None:
    (table,) = read_client_file(TRIAL.encode("latin-1"), "balancete.csv", TODAY)
    assert (table.kind, table.unit, table.problems) == (TRIAL_BALANCE, "R$", [])
    assert list(table.periods.values()) == [Period(2025, 12)]
    assert _parts(table) == {"ATIVO": ["CIRCULANTE", "NÃO CIRCULANTE"], "CIRCULANTE": ["Caixa e bancos", "Clientes à vista"]}
    assert table.rows[-1].values[6] == -1_200  # credor fica negativo
    broken = TRIAL.replace("1.1.02;Clientes à vista;300,00 D;200,00;100,00;400,00 D", "1.1.02;Clientes à vista;300,00 D;200,00;100,00;450,00 D")
    (table,) = read_client_file(broken.encode("utf-8"), "balancete.csv", TODAY)
    text = " ".join(table.problems)
    assert "não dá o saldo atual em: 1.1.02" in text and "Conta 1.1 CIRCULANTE" in text and "diferença -50" in text


def test_unknown_and_hidden_tables_are_shown_not_guessed() -> None:
    works = [["Obra", 2024, 2025], ["Torre A", 10, 12], ["Torre B", 3, 8]]
    (table,) = _read({"Obras": works, "Capa": [["Fictícia"]]}, hidden=("Obras",))
    assert table.kind == UNKNOWN and table.notes == ["A aba está oculta no arquivo."]
    assert any("Não identifiquei o tipo" in item for item in table.problems)


@pytest.mark.parametrize("data", [b"nada", _file({"Vazia": [["só texto"]]})])
def test_file_without_tables_is_refused(data: bytes) -> None:
    with pytest.raises(UnreadableFile):
        read_client_file(data, "x.xlsx", TODAY)
