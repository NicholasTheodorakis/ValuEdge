"""Modelo v1.12: DFC pelo método indireto e SPEs fora do capital de giro reconstruído."""

import zipfile
from copy import deepcopy
from datetime import date

import pytest
from openpyxl.workbook import Workbook

from src.config import ROOT
from src.entrada.example_company import (
    BALANCE_SHEET,
    build_inputs_without_balance,
    build_inputs_without_cash_flow,
)
from src.excel.writer import Inputs
from src.valuation.results import read_results
from tests.helpers import formula_errors, recalculate_all, status, version_changes

V1_11 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.11.xlsx"
V1_12 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.12.xlsx"
SHEET = "DFCIndireta"


def _case(**changes: dict) -> Inputs:
    inputs = build_inputs_without_cash_flow()
    for sheet, cells in changes.items():
        inputs[sheet] = {**inputs[sheet], **cells}
    return inputs


def _without(sheet: str, unwanted: str) -> dict[str, None]:
    """Apaga as células de uma aba: pela coluna ("I") ou pela linha ("9")."""
    cells = build_inputs_without_cash_flow()[sheet]
    return {cell: None for cell in cells if unwanted in (cell[0], cell[1:])}


def _raised(amounts: dict[int, float]) -> dict[str, float]:
    """Soma um valor a linhas do balanço em 2025 e na data-base: o movimento acontece só em 2025."""
    return {
        f"{column}{row}": BALANCE_SHEET.get(row, [0] * 6)[index] + amount
        for row, amount in amounts.items()
        for column, index in (("G", 4), ("H", 5))
    }


# Uma variação diferente em cada linha do balanço, com o PL parado: o caixa é o que fecha a conta.
ASSETS = {9: 11, 10: 13, 11: 17, 12: 19, 13: 23, 14: 29, 18: 31, 19: 37, 20: 41, 21: 43, 22: 47, 23: 53, 24: 59, 25: 61}
LIABILITIES = {
    30: 101, 31: 103, 32: 107, 33: 109, 34: 113, 35: 127, 36: 131, 37: 137, 38: 139,
    39: 149, 40: 151, 44: 157, 45: 163, 46: 167, 47: 173, 48: 179, 49: 181,
}
CASH_CHANGE = sum(LIABILITIES.values()) - sum(ASSETS.values())

def _cash_book_case(
    shifted: dict[str, dict[str, float]] | None = None, **changes: dict[str, float | None]
) -> Inputs:
    """Empresa sem balanço: soma valores a células preenchidas e troca outras."""
    inputs = build_inputs_without_balance()
    for sheet, cells in (shifted or {}).items():
        inputs[sheet] = inputs[sheet] | {cell: inputs[sheet][cell] + amount for cell, amount in cells.items()}
    for sheet, cells in changes.items():
        inputs[sheet] = inputs[sheet] | cells
    return inputs


# DRE consolidada em 2025: a SPE soma 1.000 de receita, 340 de IR/CSLL e 660 de lucro. O caixa é só da empresa.
SPE = {"DRE": {"G8": 1_000, "G25": -340, "G42": 660}}
LATE_TAXES = {"FluxoCaixa": {"G29": 6_000}, "BP": {"G8": 6_000, "H8": 6_000}}

CASES: dict[str, Inputs] = {
    "sem_dfc": _case(),
    "tudo_varia": _case(BP=_raised({8: CASH_CHANGE, **ASSETS, **LIABILITIES})),
    "risco_sacado_fora": _case(BP=_raised({30: -1_000, 31: 1_000}), Empresa={"C15": 0}),
    "impairment": _case(DRE={"G15": -500}, BP=_raised({23: -500, 54: -500}), Empresa={"C69": 0}),
    "sem_da": _case(DFC=_without("DFC", "9")),
    "sem_arrendamento": _case(DFC=_without("DFC", "37")),
    "dividendo_omitido": _case(BP={"G70": None}),
    "aporte_omitido": _case(BP=_raised({8: 1_000, 53: 1_000})),
    "aporte_informado": _case(BP=_raised({8: 1_000, 53: 1_000}) | {"G71": 1_000}),
    "dividendo_do_ano_omitido": _case(DFCIndireta={"I57": None}),
    "balanco_nao_fecha": _case(BP=_raised({10: 500})),
    "um_balanco_so": _case(BP={cell: None for column in "CDEF" for cell in _without("BP", column)}),
    "sem_ano_corrente": _case(
        Empresa={"C54": 0, "C11": date(2025, 12, 31)},
        DRE=_without("DRE", "I") | _without("DRE", "J"),
        DFC=_without("DFC", "I") | _without("DFC", "J"),
        BP={f"H{row}": values[4] for row, values in BALANCE_SHEET.items()},
        DFCIndireta={"I57": None},
    ),
    "fluxo_de_caixa": build_inputs_without_balance(),
    "spe_fora": _cash_book_case(SPE, Empresa={"C66": 1}, FluxoCaixa={"G17": 1_000, "G22": -340}),
    "spe_sem_o_imposto": _cash_book_case(SPE, Empresa={"C66": 1}, FluxoCaixa={"G17": 1_000}),
    "spe_sem_linha": _cash_book_case(Empresa={"C66": 1}),
    "spe_sem_resposta": _cash_book_case(Empresa={"C66": None}),
    "spe_e_imposto_em_atraso": _cash_book_case(
        SPE | LATE_TAXES, Empresa={"C66": 1}, FluxoCaixa={"G17": 1_000, "G22": -340}
    ),
}


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Workbook]:
    return recalculate_all(deepcopy(CASES), tmp_path_factory)


def _column(book: Workbook, column: str, *rows: int) -> list[float]:
    return [book[SHEET][f"{column}{row}"].value for row in rows]


def test_built_statement_matches_the_one_left_out(books: dict[str, Workbook]) -> None:
    book = books["sem_dfc"]
    # 2025, à mão: lucro 18.480 + D&A 8.400 − equivalência 700 + IR diferido 1.120 + despesas financeiras 4.900
    # − clientes 1.500 − estoques 1.000 + fornecedores 800 + IR corrente e salários 8.600
    # − despesas financeiras pagas 4.620 (4.900 − 280 de juros de arrendamento) − IR pago 8.400 = 26.080
    assert _column(book, "G", 8, 9, 10, 12, 13, 15, 16, 17, 18, 19, 20, 21) == pytest.approx(
        [18_480, 8_400, -700, 1_120, 4_900, -1_500, -1_000, 800, 8_600, -4_620, -8_400, 26_080]
    )
    assert _column(book, "G", 24, 29, 31) == pytest.approx([-9_800, 700, -9_100])
    assert _column(book, "G", 34, 37, 38, 41) == pytest.approx([0, -1_680, -9_240, -10_920])
    assert _column(book, "G", 45, 46, 47, 48) == pytest.approx([6_060, 34_940, 41_000, 0])
    assert [book[SHEET][f"{column}48"].value for column in "DEFGI"] == pytest.approx([0] * 5)
    assert status(book)[2] == "OK"


def test_valuation_is_the_same_with_the_built_statement(books: dict[str, Workbook]) -> None:
    book = books["sem_dfc"]
    assert book["DCF"]["C23"].value == pytest.approx(221_149.4, abs=0.1)
    assert book["DCF"]["C32"].value == pytest.approx(182_139.4, abs=0.1)
    assert book["Projecao"]["C18"].value == pytest.approx(-9_800)
    assert book["Premissas"]["C25"].value == pytest.approx(0.07)  # capex ÷ receita, média histórica
    assert read_results(book).valuation is not None


def test_first_year_and_ltm_stay_empty_instead_of_zero(books: dict[str, Workbook]) -> None:
    book = books["sem_dfc"]
    assert not any(_column(book, "C", 8, 21, 47)) and not any(_column(book, "H", 8, 21, 47))
    for row in (17, 18, 21, 22, 26):
        assert [book["Indicadores"][f"{column}{row}"].value for column in "CH"] in ([None, None], ["", ""])


def test_every_balance_sheet_line_is_in_the_statement(books: dict[str, Workbook]) -> None:
    book = books["tudo_varia"]
    base, moved = books["sem_dfc"], ASSETS | LIABILITIES
    expected = {
        14: moved[48],
        15: -moved[10],
        16: -moved[11],
        17: moved[30],
        18: -sum(moved[row] for row in (12, 13, 14, 19, 20, 21)) + sum(moved[row] for row in (35, 36, 39, 40, 47, 49)),
        19: moved[34] + moved[46] - moved[24],  # o que não é contrato novo nem pagamento é juro
        20: moved[37],
        24: -(moved[23] + moved[25]),
        28: -(moved[9] + moved[18]),
        29: -moved[22],
        34: moved[32] + moved[33] + moved[44] + moved[45],
        38: moved[38],
        40: moved[31],
        45: CASH_CHANGE,
        48: 0,
    }
    change = [new - old for new, old in zip(_column(book, "G", *expected), _column(base, "G", *expected))]
    assert change == pytest.approx(list(expected.values()))


def test_supplier_finance_follows_the_choice_in_the_form(books: dict[str, Workbook]) -> None:
    assert _column(books["risco_sacado_fora"], "G", 17, 40, 48) == pytest.approx([800, 0, 0])


def test_impairment_is_not_capex(books: dict[str, Workbook]) -> None:
    assert _column(books["impairment"], "G", 14, 24, 48) == pytest.approx([500, -9_800, 0])


@pytest.mark.parametrize("case", ["sem_da", "sem_arrendamento"])
def test_what_the_balance_does_not_show_is_asked(books: dict[str, Workbook], case: str) -> None:
    results = read_results(books[case])
    assert status(books[case])[2] == "PENDENTE" and results.valuation is None
    assert any("D&A (aba DFC, linha 9)" in reason for reason in results.blocked_by)


@pytest.mark.parametrize(
    ("case", "texts"),
    [
        ("dividendo_omitido", ("Em 2025", "R$ 9.240 mil a menos", "dividendos", "aba BP, linhas 70 a 72")),
        ("aporte_omitido", ("Em 2025", "R$ 1.000 mil a mais", "aporte dos sócios")),
        ("dividendo_do_ano_omitido", ("No ano corrente", "R$ 7.920 mil a menos", "aba DFCIndireta")),
    ],
)
def test_unexplained_equity_becomes_a_question(
    books: dict[str, Workbook], case: str, texts: tuple[str, ...]
) -> None:
    results = read_results(books[case])
    assert status(books[case])[2] == "ERRO" and results.valuation is None
    questions = [reason for reason in results.blocked_by if "Pergunte à empresa" in reason]
    assert len(questions) == 1 and all(text in questions[0] for text in texts)


def test_wrong_balance_sheet_is_not_blamed_on_the_shareholders(books: dict[str, Workbook]) -> None:
    results = read_results(books["balanco_nao_fecha"])
    assert status(books["balanco_nao_fecha"])[1] == "ERRO" and results.valuation is None
    assert not any("Pergunte à empresa" in reason for reason in results.blocked_by)


def test_informed_capital_increase_closes_the_statement(books: dict[str, Workbook]) -> None:
    assert _column(books["aporte_informado"], "G", 39, 48) == pytest.approx([1_000, 0])
    assert status(books["aporte_informado"])[2] == "OK"


def test_one_balance_sheet_is_not_enough(books: dict[str, Workbook]) -> None:
    book = books["um_balanco_so"]
    assert book["Empresa"]["C65"].value == "Sem DFC"
    assert "Sem DFC." in book["Empresa"]["D64"].value
    assert status(book)[2] == "SEM DADOS"
    assert book["Indicadores"]["G17"].value in (None, "")  # capex desconhecido não é capex zero


def test_ltm_is_the_last_year_when_there_is_no_current_year(books: dict[str, Workbook]) -> None:
    book = books["sem_ano_corrente"]
    assert _column(book, "H", 21, 51) == pytest.approx([26_080, -9_800])
    assert not any(_column(book, "I", 8, 21, 47))
    assert status(book)[2] == "OK"


def test_cash_book_company_shows_its_own_operating_cash(books: dict[str, Workbook]) -> None:
    book = books["fluxo_de_caixa"]
    assert book["Empresa"]["C65"].value == "Fluxo de caixa"
    assert book["Indicadores"]["G22"].value == pytest.approx(29_300 / 42_000)


def test_built_statement_still_counts_as_reduced_information(books: dict[str, Workbook]) -> None:
    book = books["sem_dfc"]
    assert "DFC montada pelo programa: dois balanços e a DRE." in book["Empresa"]["D64"].value
    assert status(book)[25] == "ALERTA"
    assert "EMPRESA SEM DFC" in book["DFC"]["B3"].value


def test_tax_of_other_companies_stays_out_of_working_capital(books: dict[str, Workbook]) -> None:
    book = books["spe_fora"]
    sheet = book["FluxoCaixa"]
    assert sheet["G21"].value == pytest.approx(-8_740)  # DRE consolidada: 8.400 da empresa e 340 da SPE
    assert sheet["G39"].value == pytest.approx(0)
    assert sheet["G40"].value == pytest.approx(21_000)  # o mesmo giro da empresa sem a SPE
    assert [sheet[f"{column}60"].value for column in "CDEFGI"] == pytest.approx([0] * 6)
    assert (status(book)[23], status(book)[26]) == ("OK", "OK")


def test_forgotten_tax_of_other_companies_is_an_alert(books: dict[str, Workbook]) -> None:
    book = books["spe_sem_o_imposto"]
    # O imposto da SPE entra no giro e a prova do caixa fecha mesmo assim: só a checagem 26 mostra.
    assert book["FluxoCaixa"]["G40"].value == pytest.approx(21_000 - 340)
    assert (status(book)[23], status(book)[26]) == ("OK", "ALERTA")
    assert book["Checagens"]["D33"].value == 1  # um ano com resultado e sem imposto


def test_other_companies_without_any_line_are_an_alert(books: dict[str, Workbook]) -> None:
    book = books["spe_sem_linha"]
    assert status(book)[26] == "ALERTA"
    assert read_results(book).valuation is not None  # alerta avisa; não bloqueia


def test_question_about_other_companies_must_be_answered(books: dict[str, Workbook]) -> None:
    results = read_results(books["spe_sem_resposta"])
    assert status(books["spe_sem_resposta"])[26] == "PENDENTE" and results.valuation is None
    assert any("SPEs" in reason for reason in results.blocked_by)
    # Com balanço, a pergunta não se aplica.
    assert status(books["sem_dfc"])[26] == "OK"


def test_days_of_late_taxes_use_only_the_company_tax(books: dict[str, Workbook]) -> None:
    # 6.000 em aberto ÷ (28.000 de impostos sobre vendas + 8.400 de IR da empresa) × 360
    days = books["spe_e_imposto_em_atraso"]["FluxoCaixa"]["H44"].value
    assert days == pytest.approx(6_000 / 36_400 * 360)


@pytest.mark.parametrize("case", list(CASES))
def test_no_formula_errors(books: dict[str, Workbook], case: str) -> None:
    assert formula_errors(books[case]) == []


def test_chart_is_identical_to_v1_11() -> None:
    with zipfile.ZipFile(V1_11) as old, zipfile.ZipFile(V1_12) as new:
        for part in ("xl/charts/chart1.xml", "xl/drawings/drawing1.xml"):
            assert old.read(part) == new.read(part)


def test_v1_12_keeps_every_number_of_v1_11(tmp_path) -> None:
    # Com balanço e DFC, só mudam textos de ajuda e a versão.
    texts = {"LEIAME!C30", "Empresa!D36", "Checagens!G9", "FluxoCaixa!B3", "FluxoCaixa!B22", "FluxoCaixa!B49"}
    assert version_changes(V1_11, V1_12, tmp_path) == texts
