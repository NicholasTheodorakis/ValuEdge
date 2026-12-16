"""O LibreOffice recalcula o modelo e os resultados batem com a conta feita à mão."""

from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook import Workbook

from src.config import MODEL_PATH
from src.excel.recalculate import recalculate
from src.excel.writer import write_inputs
from src.entrada.example_company import build_inputs


def _recalculated(inputs: dict, folder: Path) -> Workbook:
    filled = write_inputs(MODEL_PATH, folder / "ficticia.xlsx", inputs)
    return openpyxl.load_workbook(recalculate(filled, folder / "leitura"), data_only=True)


@pytest.fixture(scope="module")
def results(tmp_path_factory: pytest.TempPathFactory) -> Workbook:
    return _recalculated(build_inputs(), tmp_path_factory.mktemp("base"))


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
        ("Projecao", "D20", 20_753.6),  # 24.393,6 + 9.240 − 10.780 − 2.100
        ("Comps", "P20", 6.5),  # mediana de 5, 6, 7 e 8
        ("Comps", "I29", 26.324),  # (6,5 × 46.500 − 39.770 − 2.240 + 3.000) ÷ 10.000
        ("Transacoes", "K20", 7),  # mediana de 6, 7 e 8
    ],
)
def test_hand_checked_numbers(results: Workbook, sheet: str, cell: str, expected: float) -> None:
    assert results[sheet][cell].value == pytest.approx(expected, rel=1e-9)


def test_dcf_matches_independent_calculation(results: Workbook) -> None:
    wacc, growth = 0.16776, 0.05
    # Margens e prazos constantes: o FCFF cresce 10% ao ano, como a receita.
    fcff = [20_753.6 * 1.1**year for year in range(5)]
    present_value = sum(cf / (1 + wacc) ** (year + 0.5) for year, cf in enumerate(fcff))
    terminal = fcff[-1] * (1 + growth) / (wacc - growth) / (1 + wacc) ** 5
    enterprise_value = present_value + terminal
    per_share = (enterprise_value - 39_770 - 2_240 + 3_000) / 10_000

    assert results["DCF"]["C22"].value == pytest.approx(enterprise_value, rel=1e-9)
    assert results["DCF"]["C34"].value == pytest.approx(per_share, rel=1e-9)
    # O centro da tabela de sensibilidade repete o valor por ação do DCF.
    assert results["Sensibilidade"]["E11"].value == pytest.approx(per_share, rel=1e-9)


def test_reference_date_in_headers(results: Workbook) -> None:
    assert {results[sheet]["H4"].value for sheet in ("DRE", "BP", "DFC")} == {"30/09/2026"}


def test_checks_are_clean(results: Workbook) -> None:
    sheet = results["Checagens"]
    status = {sheet[f"B{row}"].value: sheet[f"F{row}"].value for row in range(8, 22)}
    # As checagens 13 e 14 são confirmações manuais do analista.
    assert status == {n: "OK" for n in range(1, 13)} | {13: "PENDENTE", 14: "PENDENTE"}


def test_no_formula_errors(results: Workbook) -> None:
    errors = [
        f"{sheet.title}!{cell.coordinate}"
        for sheet in results
        for row in sheet.iter_rows()
        for cell in row
        if cell.data_type == "e"
    ]
    assert errors == []


def test_unbalanced_company_is_flagged(tmp_path: Path) -> None:
    inputs = build_inputs()
    inputs["BP"]["G11"] += 1_000  # estoque a mais em 2025: o balanço deixa de fechar
    sheet = _recalculated(inputs, tmp_path)["Checagens"]
    assert sheet["D8"].value == pytest.approx(1_000)
    assert sheet["F8"].value == "ERRO"
