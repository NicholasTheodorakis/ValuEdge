"""Modelo v1.13: o que a comparação com a DFC publicada corrigiu, e o atraso separado do nível normal."""

import zipfile
from copy import deepcopy

import pandas as pd
import pytest
from openpyxl.workbook import Workbook

from src.config import ROOT
from src.entrada.example_company import (
    BALANCE_SHEET,
    build_inputs_without_balance,
    build_inputs_without_cash_flow,
)
from src.excel.writer import Inputs
from src.padronizacao.cvm_accounts import long_term_dividends
from src.valuation.results import read_results
from tests.helpers import formula_errors, recalculate_all, status, version_changes

V1_12 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.12.xlsx"
V1_13 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.13.xlsx"


def _case(build=build_inputs_without_cash_flow, **changes: dict) -> Inputs:
    inputs = build()
    for sheet, cells in changes.items():
        inputs[sheet] = {**inputs[sheet], **cells}
    return inputs


def _raised(amounts: dict[int, float]) -> dict[str, float]:
    """Soma um valor a linhas do balanço em 2025 e na data-base: o movimento acontece só em 2025."""
    return {
        f"{column}{row}": BALANCE_SHEET.get(row, [0] * 6)[index] + amount
        for row, amount in amounts.items()
        for column, index in (("G", 4), ("H", 5))
    }


def _plus(sheet: str, amounts: dict[str, float]) -> dict[str, float]:
    inputs = build_inputs_without_balance()
    return {cell: inputs[sheet][cell] + amount for cell, amount in amounts.items()}


# 3.000 de dividendos declarados em 2025 para pagar depois de um ano: PL cai, outros passivos de longo prazo sobem.
LONG_DIVIDENDS = {"BP": _raised({49: 3_000, 54: -3_000}) | {"G70": -9_240 - 3_000}}
# 500 de perda com clientes em 2025: contas a receber e PL caem, nada sai do caixa.
CUSTOMER_LOSS = {"DRE": {"G15": -500}, "BP": _raised({10: -500, 54: -500})}
# 6.000 de salários e 6.000 de IR de 2025 sem pagar: sobra caixa no fim de 2025 e na data-base.
LATE = {"FluxoCaixa": _plus("FluxoCaixa", {"G27": 6_000, "G29": 6_000}), "BP": _plus("BP", {"G8": 12_000, "H8": 12_000})}

CASES: dict[str, Inputs] = {
    "sem_dfc": _case(),
    "dividendo_longo": _case(
        **(LONG_DIVIDENDS | {"BP": LONG_DIVIDENDS["BP"] | {"G66": 3_000, "H66": 3_000}})
    ),
    "dividendo_longo_sem_detalhe": _case(**LONG_DIVIDENDS),
    "perda_com_clientes": _case(**CUSTOMER_LOSS, Empresa={"C69": 1}),
    "perda_sem_resposta": _case(**CUSTOMER_LOSS),
    "sem_depreciacao_de_direito_de_uso": _case(DRE={"G35": None}),
    "em_dia": _case(build_inputs_without_balance, Empresa={"C61": 0, "C62": 0}),
    "atraso_divida": _case(build_inputs_without_balance, **LATE, Empresa={"C61": 0, "C62": 0}),
    "atraso_giro": _case(build_inputs_without_balance, **LATE, Empresa={"C61": 1, "C62": 1}),
    "atraso_sem_resposta": _case(build_inputs_without_balance, **LATE, Empresa={"C61": 0}),
}


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Workbook]:
    return recalculate_all(deepcopy(CASES), tmp_path_factory)


def _built(book: Workbook, *rows: int) -> list[float]:
    return [book["DFCIndireta"][f"G{row}"].value for row in rows]


def test_long_term_dividends_are_not_operating_cash(books: dict[str, Workbook]) -> None:
    # Nada foi pago a mais: o caixa das operações e os dividendos pagos são os da empresa sem esse item.
    assert _built(books["dividendo_longo"], 18, 21, 38, 48) == pytest.approx([8_600, 26_080, -9_240, 0])
    # Sem o detalhe, o total fecha mesmo assim, mas o operacional fica 3.000 maior. Era o caso da WEG em 2025.
    assert _built(books["dividendo_longo_sem_detalhe"], 21, 38, 48) == pytest.approx([29_080, -12_240, 0])


def test_customer_losses_stay_out_of_capex(books: dict[str, Workbook]) -> None:
    book = books["perda_com_clientes"]
    # Lucro 500 menor e contas a receber 500 menores: o caixa das operações não muda.
    assert _built(book, 8, 14, 15, 21, 24, 48) == pytest.approx([17_980, 0, -1_000, 26_080, -9_800, 0])
    assert status(book)[2] == "OK"


@pytest.mark.parametrize(
    ("case", "row"), [("perda_sem_resposta", 65), ("sem_depreciacao_de_direito_de_uso", 64)]
)
def test_missing_information_is_pending_instead_of_zero(
    books: dict[str, Workbook], case: str, row: int
) -> None:
    results = read_results(books[case])
    assert books[case]["DFCIndireta"][f"G{row}"].value == 1
    assert status(books[case])[2] == "PENDENTE" and results.valuation is None
    assert any("direito de uso" in reason and "perdas da DRE" in reason for reason in results.blocked_by)


def test_only_the_late_part_becomes_debt(books: dict[str, Workbook]) -> None:
    as_debt, as_giro = books["atraso_divida"], books["atraso_giro"]
    payroll, taxes = 28_000 / 360 * 60, 36_400 / 360 * 30  # nível normal: 4.666,67 e 3.033,33
    sheet = as_debt["FluxoCaixa"]
    assert (sheet["C9"].value, sheet["C10"].value) == (60, 30)
    assert [sheet[f"H{row}"].value for row in range(67, 71)] == pytest.approx(
        [payroll, 9_100 - payroll, taxes, 6_000 - taxes]
    )
    late = 9_100 - payroll + 6_000 - taxes
    debt = [book["DivLiquida"]["H24"].value for book in (as_debt, as_giro)]
    giro = [book["CapGiro"]["H24"].value for book in (as_debt, as_giro)]
    assert debt[0] - debt[1] == pytest.approx(late)
    assert giro[0] - giro[1] == pytest.approx(late)  # o que sai do giro é o que entra na dívida
    assert debt[1] == pytest.approx(39_770 - 12_000)


def test_balances_within_the_normal_term_stay_in_working_capital(books: dict[str, Workbook]) -> None:
    book = books["em_dia"]
    assert [book["CapGiro"][f"{column}17"].value for column in "CDEFGH"] == pytest.approx(BALANCE_SHEET[35])
    assert book["DivLiquida"]["H24"].value == pytest.approx(39_770)
    assert book["DCF"]["C32"].value == pytest.approx(182_139.4, abs=0.1)


def test_each_late_balance_needs_an_answer(books: dict[str, Workbook]) -> None:
    results = read_results(books["atraso_sem_resposta"])
    assert status(books["atraso_sem_resposta"])[24] == "PENDENTE" and results.valuation is None


def test_long_term_dividends_are_read_from_cvm_accounts() -> None:
    accounts = pd.DataFrame(
        [
            ("2.01.05.02.01", "Dividendos e JCP a Pagar", 900.0),  # curto prazo: já tem linha própria
            ("2.02.02.02", "Outros", 5_000.0),
            ("2.02.02.02.03", "Dividendos e Juros sobre Capital Próprio", 3_000.0),
            ("2.02.02.02.04", "Dividendos de exercícios anteriores", 0.0),
            ("2.02.02.02.05", "Outras contas a pagar", 2_000.0),
        ],
        columns=["code", "name_", "value"],
    )
    line = long_term_dividends(accounts)
    assert (line.value, line.accounts) == (3_000, ["2.02.02.02.03"])
    assert long_term_dividends(accounts.iloc[[0, 1, 3, 4]]) is None


@pytest.mark.parametrize("case", list(CASES))
def test_no_formula_errors(books: dict[str, Workbook], case: str) -> None:
    assert formula_errors(books[case]) == []


def test_chart_is_identical_to_v1_12() -> None:
    with zipfile.ZipFile(V1_12) as old, zipfile.ZipFile(V1_13) as new:
        for part in ("xl/charts/chart1.xml", "xl/drawings/drawing1.xml"):
            assert old.read(part) == new.read(part)


def test_v1_13_keeps_every_number_of_v1_12(tmp_path) -> None:
    # Com balanço e DFC, só mudam textos de ajuda e a versão.
    texts = {"LEIAME!C30", "Empresa!D61", "Empresa!D62", "FluxoCaixa!B9", "FluxoCaixa!D9", "DFCIndireta!B3"}
    new_lines = {"BP!B66", "BP!L66", "FluxoCaixa!B10", "FluxoCaixa!C10", "FluxoCaixa!D10"}
    assert version_changes(V1_12, V1_13, tmp_path) == texts | new_lines
