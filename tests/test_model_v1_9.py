"""Modelo v1.9: benefício fiscal da dívida só no Lucro Real, e a regressão contra o v1.8."""

import zipfile

import pytest
from openpyxl.workbook import Workbook

from src.config import ROOT
from src.entrada.example_company import build_inputs
from src.excel.writer import Inputs
from src.valuation.results import read_results
from tests.helpers import differences, formula_errors, recalculate_all, recalculated, status

V1_8 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.8.xlsx"
V1_9 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.9.xlsx"


def _inputs(**changes: dict) -> Inputs:
    inputs = build_inputs()
    for sheet, cells in changes.items():
        inputs.setdefault(sheet, {}).update(cells)
    return inputs


CLOSED = {"C39": 2, "C16": None, "C17": None}
CASES: dict[str, Inputs] = {
    "real": _inputs(Empresa=CLOSED),
    "presumido": _inputs(Empresa=CLOSED | {"C40": "Lucro Presumido"}),
    "simples": _inputs(Empresa=CLOSED | {"C40": "Simples Nacional"}),
    "presumido_20": _inputs(Empresa=CLOSED | {"C40": "Lucro Presumido", "C13": 0.20}),
    "sem_aliquota_dos_pares": _inputs(Comps={"T5": None}),
}


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Workbook]:
    return recalculate_all(CASES, tmp_path_factory)


def _enterprise_value(wacc: float) -> float:
    """DCF refeito fora da planilha: Gordon, meio de período, imposto de 34% sobre o EBIT."""
    stub, growth = 92 / 365, 0.05
    flows = 19_213.6 * stub / (1 + wacc) ** (stub / 2) + sum(
        19_213.6 * 1.1**year / (1 + wacc) ** (stub + year - 0.5) for year in range(1, 5)
    )
    revenue = 154_000 * 1.1**4
    terminal = revenue * (1 + growth) * (0.24 * 0.66 + 0.06 - 0.07 - 0.01) - 0.15 * revenue * growth
    return flows + terminal / (wacc - growth) / (1 + wacc) ** (stub + 3.5)


def test_lucro_real_keeps_the_tax_shield(books: dict[str, Workbook]) -> None:
    sheet = books["real"]["WACC"]
    # Beta 1 × (1 + 0,66 × 0,25) = 1,165; Ke 10% + 6,99% + 2%; Kd 12% × 0,66
    assert sheet["C10"].value == pytest.approx(1.165)
    assert sheet["C16"].value == pytest.approx(0.0792)
    assert sheet["C19"].value == pytest.approx(0.8 * 0.1899 + 0.2 * 0.0792)  # 16,776%
    assert books["real"]["DCF"]["C23"].value == pytest.approx(_enterprise_value(0.16776))


@pytest.mark.parametrize("case", ["presumido", "simples"])
def test_no_tax_shield_outside_lucro_real(books: dict[str, Workbook], case: str) -> None:
    sheet = books[case]["WACC"]
    # Beta 1 × (1 + 0,25) = 1,25; Ke 10% + 7,5% + 2% = 19,5%; Kd continua em 12%
    assert sheet["C9"].value == 0
    assert sheet["C10"].value == pytest.approx(1.25)
    assert sheet["C14"].value == pytest.approx(0.195)
    assert sheet["C16"].value == pytest.approx(0.12)
    assert sheet["C19"].value == pytest.approx(0.18)  # 0,8 × 19,5% + 0,2 × 12%

    book = books[case]
    assert book["DCF"]["C23"].value == pytest.approx(_enterprise_value(0.18))
    assert book["DCF"]["C23"].value < books["real"]["DCF"]["C23"].value
    assert status(book)[18] == "OK"  # a sensibilidade usa o mesmo WACC
    assert status(book)[21] == "ALERTA"
    assert read_results(book).valuation.wacc == pytest.approx(0.18)


def test_typed_rate_changes_the_flow_but_not_the_wacc(books: dict[str, Workbook]) -> None:
    book = books["presumido_20"]
    assert book["WACC"]["C19"].value == pytest.approx(0.18)
    assert book["Premissas"]["I68"].value == pytest.approx(0.20)
    assert book["DCF"]["C23"].value > books["presumido"]["DCF"]["C23"].value


def test_peers_keep_their_own_tax_rate(books: dict[str, Workbook]) -> None:
    # Par Um: beta 1,10 com D/E de 50% e alíquota de 34%, qualquer que seja a da empresa.
    for case in ("real", "presumido_20"):
        assert books[case]["Comps"]["T7"].value == pytest.approx(1.10 / (1 + 0.66 * 0.5))
    assert books["presumido_20"]["WACC"]["D7"].value == books["real"]["WACC"]["D7"].value
    # Sem a alíquota dos pares, o beta fica vazio, em vez de supor imposto zero.
    assert books["sem_aliquota_dos_pares"]["Comps"]["T7"].value in (None, "")


@pytest.mark.parametrize("case", list(CASES))
def test_no_formula_errors(books: dict[str, Workbook], case: str) -> None:
    assert formula_errors(books[case]) == []


def test_chart_is_identical_to_v1_8() -> None:
    with zipfile.ZipFile(V1_8) as old, zipfile.ZipFile(V1_9) as new:
        for part in ("xl/charts/chart1.xml", "xl/drawings/drawing1.xml"):
            assert old.read(part) == new.read(part)


def test_v1_9_keeps_every_number_of_v1_8(tmp_path) -> None:
    before = recalculated(build_inputs(), tmp_path / "antes", V1_8)
    after = recalculated(build_inputs(), tmp_path / "depois", V1_9)
    # No Lucro Real, só textos de explicação e o campo da alíquota dos pares mudam.
    assert differences(before, after) == {
        "LEIAME!C30", "WACC!B9", "WACC!E9", "WACC!E16", "Empresa!D13", "Empresa!D40",
        "Checagens!G28", "Comps!T4", "Comps!T5",
    }
