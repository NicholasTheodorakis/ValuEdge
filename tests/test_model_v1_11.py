"""Modelo v1.11: capital de giro sem balanço (DRE − caixa ou prazos médios) e informação reduzida."""

import zipfile
from copy import deepcopy

import pytest
from openpyxl.workbook import Workbook

from src.config import ROOT
from src.entrada.example_company import BALANCE_SHEET, build_inputs_without_balance
from src.excel.writer import Inputs
from src.valuation.results import read_results
from tests.helpers import example_inputs, formula_errors, recalculate_all, status, version_changes

V1_10 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.10.xlsx"
V1_11 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.11.xlsx"
CLOSED = {"C39": 2, "C5": None, "C16": None, "C17": None}
BALANCE_CELLS = {"G10": 21_000, "G11": 14_000, "G30": 11_200, "G35": 2_800}


def _case(**changes: dict) -> Inputs:
    inputs = build_inputs_without_balance()
    for sheet, cells in changes.items():
        inputs[sheet] = {**inputs[sheet], **cells}
    return inputs


def _shifted(sheet: str, amounts: dict[str, float]) -> dict[str, float]:
    """Soma um valor ao que já está em cada célula."""
    inputs = build_inputs_without_balance()
    return {cell: inputs[sheet][cell] + amount for cell, amount in amounts.items()}


# 6.000 de salários (ou de IR) de 2025 não foram pagos: sobra caixa no fim de 2025 e na data-base.
MORE_CASH = _shifted("BP", {"G8": 6_000, "H8": 6_000})
LATE_PAYROLL = _shifted("FluxoCaixa", {"G27": 6_000})
LATE_TAXES = _shifted("FluxoCaixa", {"G29": 6_000})
NO_CASH_BOOK = {cell: None for cell in build_inputs_without_balance()["FluxoCaixa"]}
DAYS = {"C52": 0, "C57": 54, "C58": 60, "C59": 48, "C60": -0.02}

CASES: dict[str, Inputs] = {
    "com_balanco": example_inputs(Empresa=CLOSED),
    "fluxo_de_caixa": _case(),
    "sem_contagem_de_estoque": _case(FluxoCaixa={f"{c}36": None for c in "CDEFGH"}),
    "desde_o_inicio": _case(FluxoCaixa={"C8": 1, "J33": None, "J35": None, "J37": None}),
    "linha_de_outra_empresa": _case(
        DRE=_shifted("DRE", {"G8": 1_000, "G42": 1_000}), FluxoCaixa={"G17": 1_000}
    ),
    "pagamento_errado": _case(FluxoCaixa=_shifted("FluxoCaixa", {"G26": 500})),
    "competencia_errada": _case(FluxoCaixa=_shifted("FluxoCaixa", {"G14": -1_000, "G26": -1_000})),
    "sem_o_caixa_de_um_ano": _case(BP={"E8": None}),
    "sem_dizer_o_inicio": _case(FluxoCaixa={"C8": None}),
    "salarios_em_atraso": _case(FluxoCaixa=LATE_PAYROLL, BP=MORE_CASH),
    "salarios_giro": _case(FluxoCaixa=LATE_PAYROLL, BP=MORE_CASH, Empresa={"C61": 1}),
    "salarios_divida": _case(FluxoCaixa=LATE_PAYROLL, BP=MORE_CASH, Empresa={"C61": 0}),
    "impostos_divida": _case(FluxoCaixa=LATE_TAXES, BP=MORE_CASH, Empresa={"C62": 0}),
    "prazos_medios": _case(Empresa=DAYS, FluxoCaixa=NO_CASH_BOOK),
    "prazo_faltando": _case(Empresa={**DAYS, "C59": None}, FluxoCaixa=NO_CASH_BOOK),
    "saldos_digitados": _case(Empresa={"C52": 0}, FluxoCaixa=NO_CASH_BOOK, BP=BALANCE_CELLS),
    "nada_sobre_o_giro": _case(Empresa={"C52": 0}, FluxoCaixa=NO_CASH_BOOK),
    "sem_o_ano_corrente": _case(
        Empresa={"C54": 0},
        DRE={cell: None for cell in build_inputs_without_balance()["DRE"] if cell[0] in "IJ"},
        DFC={cell: None for cell in build_inputs_without_balance()["DFC"] if cell[0] in "IJ"},
        FluxoCaixa={cell: None for cell in build_inputs_without_balance()["FluxoCaixa"] if cell[0] == "I"},
        BP={"H8": 41_000},
    ),
}


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Workbook]:
    return recalculate_all(deepcopy(CASES), tmp_path_factory)


def _giro(book: Workbook, row: int) -> list[float]:
    return [book["CapGiro"][f"{column}{row}"].value for column in "CDEFGH"]


def _values(book: Workbook) -> tuple[float, float]:
    return book["DCF"]["C23"].value, book["DCF"]["C32"].value


def test_cash_book_rebuilds_the_balance_that_was_left_out(books: dict[str, Workbook]) -> None:
    book = books["fluxo_de_caixa"]
    for row, balance_row in {8: 10, 9: 11, 15: 30, 17: 35}.items():
        assert _giro(book, row) == pytest.approx(BALANCE_SHEET[balance_row])
    assert _giro(book, 24) == pytest.approx([15_000, 16_500, 18_000, 19_500, 21_000, 23_250])
    # Mesmo giro, mesmo valuation da empresa com balanço.
    assert _values(book) == pytest.approx(_values(books["com_balanco"]))
    assert status(book)[23] == "OK" and read_results(book).valuation is not None


def test_cash_flow_proof_ties_every_year(books: dict[str, Workbook]) -> None:
    sheet = books["fluxo_de_caixa"]["FluxoCaixa"]
    # 2025, à mão: 39.200 de EBITDA − 8.400 de IR − 1.500 de giro + 1.400 de juros recebidos
    # − 9.100 de investimentos − 15.540 de financiamentos = 6.060; 34.940 + 6.060 = 41.000.
    assert [sheet[f"G{row}"].value for row in (47, 49, 50, 52, 54, 55, 56, 58)] == pytest.approx(
        [39_200, -8_400, -1_500, 1_400, -9_100, -15_540, 6_060, 41_000]
    )
    assert [sheet[f"{column}60"].value for column in "CDEFGI"] == pytest.approx([0] * 6)


def test_without_a_stock_count_only_the_split_changes(books: dict[str, Workbook]) -> None:
    book = books["sem_contagem_de_estoque"]
    assert _giro(book, 9)[4] == pytest.approx(2_800)  # estoque de 14.000 menos fornecedores de 11.200
    assert _giro(book, 15)[4] == pytest.approx(0)
    assert _giro(book, 24)[4] == pytest.approx(21_000)
    assert _values(book) == pytest.approx(_values(books["fluxo_de_caixa"]))


def test_company_covered_since_the_beginning_starts_from_zero(books: dict[str, Workbook]) -> None:
    book = books["desde_o_inicio"]
    assert _giro(book, 24)[4] == pytest.approx(21_000 - 13_500)  # sem o saldo do fim de 2020
    assert status(book)[23] == "OK"


def test_lines_of_other_companies_stay_out_of_both_sides(books: dict[str, Workbook]) -> None:
    book = books["linha_de_outra_empresa"]
    assert book["DRE"]["G36"].value == pytest.approx(40_200)
    assert _giro(book, 24)[4] == pytest.approx(21_000)
    assert status(book)[23] == "OK"


@pytest.mark.parametrize(("case", "difference"), [("pagamento_errado", 500), ("competencia_errada", 1_000)])
def test_what_does_not_tie_is_an_error(books: dict[str, Workbook], case: str, difference: float) -> None:
    book = books[case]
    assert status(book)[23] == "ERRO"
    assert book["Checagens"]["D30"].value == pytest.approx(difference)
    assert read_results(book).valuation is None


@pytest.mark.parametrize(
    "case", ["sem_o_caixa_de_um_ano", "sem_dizer_o_inicio", "prazo_faltando", "nada_sobre_o_giro"]
)
def test_missing_data_is_pending_and_blocks(books: dict[str, Workbook], case: str) -> None:
    results = read_results(books[case])
    assert status(books[case])[23] == "PENDENTE"
    assert results.valuation is None
    assert any("capital de giro" in reason for reason in results.blocked_by)


def test_late_payroll_needs_the_analyst(books: dict[str, Workbook]) -> None:
    waiting, as_giro, as_debt = (books[f"salarios_{name}"] for name in ("em_atraso", "giro", "divida"))
    # 3.100 + 6.000 em aberto ÷ 28.000 de despesa em 2025 × 360 = 117 dias
    assert waiting["FluxoCaixa"]["H43"].value == pytest.approx(117)
    assert status(waiting)[24] == "PENDENTE" and read_results(waiting).valuation is None
    assert status(as_giro)[24] == status(as_debt)[24] == "OK"
    assert _giro(as_giro, 17)[4:] == pytest.approx([8_800, 9_100])
    assert as_giro["DivLiquida"]["H24"].value == pytest.approx(39_770 - 6_000)  # só o caixa maior
    # Desde a v1.13, só o que passa de 60 dias é dívida: 28.000 ÷ 360 × 60 = 4.666,67 ficam no giro.
    assert _giro(as_debt, 17)[4:] == pytest.approx([28_000 / 6] * 2)
    assert as_debt["DivLiquida"]["H24"].value == pytest.approx(39_770 - 6_000 + 9_100 - 28_000 / 6)
    assert "em atraso" in as_debt["DivLiquida"]["B13"].value
    assert "em atraso" not in as_giro["DivLiquida"]["B13"].value


def test_late_taxes_as_debt(books: dict[str, Workbook]) -> None:
    book = books["impostos_divida"]
    # 6.000 ÷ (28.000 de tributos sobre vendas + 8.400 de IR) × 360
    assert book["FluxoCaixa"]["H44"].value == pytest.approx(6_000 / 36_400 * 360)
    # Desde a v1.13, só o que passa de 30 dias é dívida: 36.400 ÷ 360 × 30 = 3.033,33 ficam no giro.
    assert _giro(book, 19)[4:] == pytest.approx([36_400 / 12] * 2)
    assert book["DivLiquida"]["H24"].value == pytest.approx(39_770 - 36_400 / 12)


def test_average_terms_without_a_cash_book(books: dict[str, Workbook]) -> None:
    book = books["prazos_medios"]
    # 2025: 140.000 × 54 ÷ 360; 84.000 × 60 ÷ 360; 84.000 × 48 ÷ 360; 2% de 140.000 a pagar
    assert [_giro(book, row)[4] for row in (8, 9, 15, 21, 24)] == pytest.approx(
        [21_000, 14_000, 11_200, 2_800, 21_000]
    )
    assert _values(book) == pytest.approx(_values(books["com_balanco"]))


def test_typed_balances_still_work(books: dict[str, Workbook]) -> None:
    assert _giro(books["saldos_digitados"], 24)[4] == pytest.approx(21_000)
    assert _values(books["saldos_digitados"]) == pytest.approx(_values(books["com_balanco"]))


@pytest.mark.parametrize(
    ("case", "expected"),
    [
        ("com_balanco", None),
        ("fluxo_de_caixa", "reconstruído por DRE − caixa. Sem DFC."),
        ("prazos_medios", "capital de giro por prazos médios."),
        ("saldos_digitados", "capital de giro digitado pelo analista."),
        ("sem_o_ano_corrente", "Sem o realizado do ano: LTM = último exercício completo."),
    ],
)
def test_reduced_information_warning(books: dict[str, Workbook], case: str, expected: str | None) -> None:
    book = books[case]
    reduced = expected is not None
    assert book["Empresa"]["C64"].value == ("Reduzida" if reduced else "Completa")
    assert (expected or "") in (book["Empresa"]["D64"].value or "")
    assert status(book)[25] == ("ALERTA" if reduced else "OK")
    for sheet in ("DCF", "FootballField", "Pitchbook"):
        assert ("INFORMAÇÃO REDUZIDA" in book[sheet]["B2"].value) == reduced


def test_without_the_current_year_the_ltm_is_the_last_full_year(books: dict[str, Workbook]) -> None:
    book = books["sem_o_ano_corrente"]
    assert book["DRE"]["H38"].value == pytest.approx(42_000)
    assert _giro(book, 24)[4:] == pytest.approx([21_000, 21_000])
    assert read_results(book).valuation is not None


@pytest.mark.parametrize("case", list(CASES))
def test_no_formula_errors(books: dict[str, Workbook], case: str) -> None:
    assert formula_errors(books[case]) == []


def test_chart_is_identical_to_v1_10() -> None:
    with zipfile.ZipFile(V1_10) as old, zipfile.ZipFile(V1_11) as new:
        for part in ("xl/charts/chart1.xml", "xl/drawings/drawing1.xml"):
            assert old.read(part) == new.read(part)


def test_v1_11_keeps_every_number_of_v1_10(tmp_path) -> None:
    # Com balanço, só mudam dois textos de ajuda e a versão.
    assert version_changes(V1_10, V1_11, tmp_path) == {"LEIAME!C30", "Empresa!D35", "Empresa!D52"}
