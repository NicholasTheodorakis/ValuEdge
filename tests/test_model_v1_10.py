"""Modelo v1.10: campos da ficha de critérios, critério do EBITDA, período dos múltiplos e regressão."""

import zipfile

import pytest
from openpyxl.workbook import Workbook

from src.config import ROOT
from src.excel.writer import Inputs
from src.valuation.results import read_results
from tests.helpers import (
    example_inputs,
    formula_errors,
    recalculate_all,
    status,
    version_changes,
)

V1_9 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.9.xlsx"
V1_10 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.10.xlsx"
CASES: dict[str, Inputs] = {
    "base": example_inputs(),
    "reportado": example_inputs(Empresa={"C47": 0}),
    "reportado_pre_ifrs16": example_inputs(Empresa={"C47": 0, "C14": 0}),
    "ultimo_exercicio": example_inputs(Empresa={"C48": 0}),
    "ultimo_exercicio_fechada": example_inputs(Empresa={"C48": 0, "C39": 2, "C16": None, "C17": None}),
    "nao_confirmada": example_inputs(Empresa={"C49": None}),
    "sem_setor": example_inputs(Empresa={"C7": None}),
    "sem_numeros": example_inputs(Empresa={"C51": 0, "C53": 0}),
    "so_projecao": example_inputs(Empresa={"C51": 0, "C53": 1}),
}


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Workbook]:
    return recalculate_all(CASES, tmp_path_factory)


def test_reported_ebitda_ignores_the_adjustments(books: dict[str, Workbook]) -> None:
    adjusted, reported = books["base"]["DRE"], books["reportado"]["DRE"]
    # LTM: ajustes de 2.000 × 1,55 = 3.100. EBITDA de 46.500 ajustado e 43.400 reportado.
    assert adjusted["H37"].value == reported["H37"].value == pytest.approx(3_100)
    assert adjusted["H38"].value == pytest.approx(46_500)
    assert reported["H38"].value == pytest.approx(43_400)
    assert reported["G38"].value == pytest.approx(28_000 * 1.4)
    assert adjusted["H41"].value - reported["H41"].value == pytest.approx(3_100)  # EBIT também
    assert reported["B38"].value == "EBITDA reportado (pós-IFRS 16)"
    assert adjusted["B38"].value == "EBITDA ajustado (pós-IFRS 16)"


def test_reported_ebitda_reaches_leverage_and_multiples(books: dict[str, Workbook]) -> None:
    book = books["reportado"]
    assert book["DivLiquida"]["H26"].value == pytest.approx(39_770 / 43_400)
    # Mediana de 6,5x: (6,5 × 43.400 − 39.010 de ponte) ÷ 10.000 ações
    assert book["Comps"]["I29"].value == pytest.approx((6.5 * 43_400 - 39_010) / 10_000)
    assert book["Premissas"]["D13"].value == pytest.approx(0.28)  # referência histórica da margem
    # Pré-IFRS 16: 43.400 − 1.860 de arrendamentos pagos
    assert books["reportado_pre_ifrs16"]["DivLiquida"]["H25"].value == pytest.approx(41_540)
    # O DCF usa a margem projetada pelo analista: o critério sozinho não muda o valor.
    assert book["DCF"]["C35"].value == pytest.approx(books["base"]["DCF"]["C35"].value)


def test_multiples_on_the_last_full_year(books: dict[str, Workbook]) -> None:
    book = books["ultimo_exercicio"]
    # 2025: receita de 140.000, EBITDA de 42.000 e lucro dos controladores de 18.200.
    assert [book["Comps"][f"D{row}"].value for row in (28, 29, 30)] == pytest.approx([140_000, 42_000, 18_200])
    assert book["Comps"]["I29"].value == pytest.approx((6.5 * 42_000 - 39_010) / 10_000)
    assert book["Transacoes"]["D28"].value == pytest.approx(42_000)
    assert book["Transacoes"]["I28"].value == pytest.approx((7 * 42_000 - 39_010) / 10_000)
    dcf = book["DCF"]
    assert dcf["C42"].value == pytest.approx(dcf["C23"].value / 42_000)
    assert dcf["C41"].value == pytest.approx((150_000 + 39_010) / 42_000)  # valor de mercado + ponte
    assert dcf["B42"].value == "EV/EBITDA 2025 implícito no DCF"
    assert book["Comps"]["M6"].value == "EBITDA aj. 2025"
    assert book["Comps"]["D27"].value == "Métrica 2025 (R$ mil)"
    assert books["ultimo_exercicio_fechada"]["DCF"]["B41"].value in (None, "")
    # A dívida líquida continua a da data-base.
    assert dcf["C25"].value == pytest.approx(39_770)


@pytest.mark.parametrize(
    ("case", "expected", "missing"),
    [
        ("base", "OK", 0),
        ("so_projecao", "OK", 0),
        ("nao_confirmada", "PENDENTE", 1),
        ("sem_setor", "PENDENTE", 1),
        ("sem_numeros", "PENDENTE", 1),
    ],
)
def test_form_check(books: dict[str, Workbook], case: str, expected: str, missing: int) -> None:
    book = books[case]
    assert status(book)[22] == expected
    assert book["Checagens"]["D29"].value == missing
    results = read_results(book)
    assert (results.valuation is not None) == (expected == "OK")
    assert any("ficha de critérios" in reason for reason in results.blocked_by) == (expected != "OK")


@pytest.mark.parametrize("case", list(CASES))
def test_no_formula_errors(books: dict[str, Workbook], case: str) -> None:
    assert formula_errors(books[case]) == []


def test_chart_is_identical_to_v1_9() -> None:
    with zipfile.ZipFile(V1_9) as old, zipfile.ZipFile(V1_10) as new:
        for part in ("xl/charts/chart1.xml", "xl/drawings/drawing1.xml"):
            assert old.read(part) == new.read(part)


def test_v1_10_keeps_every_number_of_v1_9(tmp_path) -> None:
    # No critério ajustado e com LTM, só mudam dois textos de ajuda e a versão.
    assert version_changes(V1_9, V1_10, tmp_path) == {"LEIAME!C3", "LEIAME!C30", "Comps!B3"}
