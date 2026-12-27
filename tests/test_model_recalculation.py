"""O LibreOffice recalcula o modelo e os resultados batem com a conta feita à mão."""

from datetime import date

import pytest
from openpyxl.workbook import Workbook

from src.checagens.checks import CHECK_ROWS
from src.entrada.example_company import BALANCE_SHEET
from src.excel.writer import Inputs
from src.valuation.results import read_results
from tests.helpers import example_inputs, recalculate_all

# Um recálculo só para todos os casos: o LibreOffice abre uma vez, em vez de uma por teste.
CASES: dict[str, Inputs] = {
    "base": example_inputs(),
    "fim_do_ano": example_inputs(Empresa={"C11": date(2025, 12, 31)}),
    "aliquota_gradual": example_inputs(Empresa={"C24": 0.17}),
    "pre_ifrs16": example_inputs(Empresa={"C14": 0}),
    "sem_WACC_C6": example_inputs(WACC={"C6": None}),
    "sem_DCF_C5": example_inputs(DCF={"C5": None}),
    "sem_Empresa_C11": example_inputs(Empresa={"C11": None}),
    "data_base_tarde": example_inputs(Empresa={"C11": date(2027, 3, 31)}),
    # estoque a mais em 2025: o balanço deixa de fechar
    "desbalanceada": example_inputs(BP={"G11": BALANCE_SHEET[11][4] + 1_000}),
}


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Workbook]:
    return recalculate_all(CASES, tmp_path_factory)


@pytest.fixture(scope="module")
def results(books: dict[str, Workbook]) -> Workbook:
    return books["base"]


@pytest.mark.parametrize(
    ("sheet", "cell", "expected"),
    [
        ("DRE", "H8", 155_000),  # receita LTM = 140.000 + 120.000 − 105.000
        ("DRE", "G29", 18_480),  # lucro 2025 = 13.200 × 1,4
        ("DRE", "H38", 46_500),  # EBITDA ajustado LTM = 30.000 × 1,55
        ("DRE", "H40", 44_640),  # pré-IFRS 16 = 46.500 − 1.860
        ("BP", "G27", 188_000),  # ativo total de 2025
        ("CapGiro", "G24", 21_000),  # 21.000 + 14.000 − 11.200 − 2.800
        ("DivLiquida", "H22", 34_770),  # 80.000 − 45.230
        ("DivLiquida", "H23", 39_770),  # + arrendamentos de 5.000
        ("DivLiquida", "H26", 39_770 / 46_500),
        ("WACC", "C14", 0.1899),  # Ke = 10% + 1,165 × 6% + 2%
        ("WACC", "C19", 0.16776),  # 80% × 18,99% + 20% × 7,92%
        ("Projecao", "D8", 154_000),
        ("Projecao", "D21", 19_213.6),  # 24.393,6 + 9.240 − 10.780 − 1.540 − 2.100
        ("Projecao", "D29", 92 / 365),  # de 30/09 a 31/12/2026
        ("Comps", "P20", 6.5),  # mediana de 5, 6, 7 e 8
        ("Comps", "I29", 26.324),  # (6,5 × 46.500 − 39.770 − 2.240 + 3.000) ÷ 10.000
        ("Transacoes", "K20", 7),  # mediana de 6, 7 e 8
    ],
)
def test_hand_checked_numbers(results: Workbook, sheet: str, cell: str, expected: float) -> None:
    assert results[sheet][cell].value == pytest.approx(expected, rel=1e-9)


def _independent_dcf(growth: float = 0.05, stub: float = 92 / 365) -> tuple[float, float, float]:
    """DCF refeito fora da planilha: EV e valor por ação por Gordon, e por ação pelo múltiplo."""
    wacc, revenue, bridge = 0.16776, 154_000, -39_770 - 2_240 + 3_000
    # Margens e prazos constantes: o FCFF cresce 10% ao ano, como a receita.
    fcff = [19_213.6 * 1.1**year for year in range(5)]
    parts = [stub, 1, 1, 1, 1]
    periods = [stub / 2] + [stub + year - 0.5 for year in range(1, 5)]
    present_value = sum(
        cash * part / (1 + wacc) ** period for cash, part, period in zip(fcff, parts, periods)
    )
    # Ano terminal: receita e giro (15% da receita) crescem a g.
    last_revenue = revenue * 1.1**4
    terminal_revenue = last_revenue * (1 + growth)
    margin_after_tax = (0.30 - 0.06) * 0.66 + 0.06 - 0.07 - 0.01
    terminal_fcff = terminal_revenue * margin_after_tax - 0.15 * (terminal_revenue - last_revenue)
    gordon = terminal_fcff / (wacc - growth) / (1 + wacc) ** periods[-1]
    multiple = 5 * last_revenue * 0.30 / (1 + wacc) ** (stub + 4)
    enterprise_value = present_value + gordon
    return (
        enterprise_value,
        (enterprise_value + bridge) / 10_000,
        (present_value + multiple + bridge) / 10_000,
    )


def test_dcf_matches_independent_calculation(results: Workbook) -> None:
    dcf = results["DCF"]
    enterprise_value, per_share, _ = _independent_dcf()
    assert dcf["C23"].value == pytest.approx(enterprise_value, rel=1e-9)
    assert dcf["C35"].value == pytest.approx(per_share, rel=1e-9)
    # O centro das tabelas de sensibilidade repete o valor por ação de cada método.
    assert results["Sensibilidade"]["E11"].value == pytest.approx(per_share, rel=1e-9)
    assert results["Sensibilidade"]["E19"].value == pytest.approx(_independent_dcf()[2], rel=1e-9)


def test_implied_growth_reproduces_the_exit_multiple(results: Workbook) -> None:
    implied = results["DCF"]["C20"].value
    _, gordon, _ = _independent_dcf(growth=implied)
    _, _, multiple = _independent_dcf()
    assert gordon == pytest.approx(multiple, rel=1e-9)


def test_year_end_reference_date_uses_the_full_year(books: dict[str, Workbook]) -> None:
    results = books["fim_do_ano"]
    assert results["Projecao"]["D29"].value == 1
    assert results["DCF"]["C35"].value == pytest.approx(_independent_dcf(stub=1)[1], rel=1e-9)


def test_tax_rate_rises_in_a_straight_line(books: dict[str, Workbook]) -> None:
    results = books["aliquota_gradual"]
    rates = [results["Premissas"][f"{column}71"].value for column in "EFGHI"]
    assert rates == pytest.approx([0.17, 0.2125, 0.255, 0.2975, 0.34])
    assert results["Projecao"]["D14"].value == pytest.approx(-36_960 * 0.17)
    assert results["Projecao"]["I14"].value == pytest.approx(-results["Projecao"]["I13"].value * 0.34)
    assert results["WACC"]["C9"].value == 0.34  # o WACC usa a alíquota de longo prazo


def test_pre_ifrs16_ignores_new_leases(books: dict[str, Workbook]) -> None:
    results = books["pre_ifrs16"]
    assert results["Projecao"]["D19"].value == 0
    assert results["DCF"]["C25"].value == pytest.approx(34_770)  # sem os arrendamentos


@pytest.mark.parametrize(
    ("sheet", "cell", "row", "status"),
    [
        ("WACC", "C6", 20, "PENDENTE"),  # Rf vazio não pode virar juro zero
        ("DCF", "C5", 20, "PENDENTE"),
        ("Empresa", "C11", 21, "PENDENTE"),
    ],
)
def test_missing_essential_input_is_pending(
    books: dict[str, Workbook], sheet: str, cell: str, row: int, status: str
) -> None:
    results = books[f"sem_{sheet}_{cell}"]
    assert results["Checagens"][f"F{row}"].value == status
    assert read_results(results).valuation is None


def test_reference_date_outside_year_one_is_an_error(books: dict[str, Workbook]) -> None:
    assert books["data_base_tarde"]["Checagens"]["F21"].value == "ERRO"


def test_reference_date_in_headers(results: Workbook) -> None:
    assert {results[sheet]["H4"].value for sheet in ("DRE", "BP", "DFC")} == {"30/09/2026"}


def test_checks_are_clean(results: Workbook) -> None:
    sheet = results["Checagens"]
    status = {sheet[f"B{row}"].value: sheet[f"F{row}"].value for row in CHECK_ROWS}
    # As checagens 16 e 17 são confirmações manuais do analista.
    assert status == {n: "OK" for n in range(1, 27)} | {16: "PENDENTE", 17: "PENDENTE"}


def test_no_formula_errors(results: Workbook) -> None:
    errors = [
        f"{sheet.title}!{cell.coordinate}"
        for sheet in results
        for row in sheet.iter_rows()
        for cell in row
        if cell.data_type == "e"
    ]
    assert errors == []


def test_unbalanced_company_is_flagged(books: dict[str, Workbook]) -> None:
    sheet = books["desbalanceada"]["Checagens"]
    assert sheet["D8"].value == pytest.approx(1_000)
    assert sheet["F8"].value == "ERRO"
