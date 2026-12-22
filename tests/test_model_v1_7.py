"""Modelo v1.7: um teste por mudança e a regressão contra as versões anteriores."""

from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook import Workbook

from src.config import MODEL_PATH, ROOT
from src.entrada.example_company import BALANCE_SHEET, build_inputs
from src.excel.writer import Inputs
from src.valuation.results import read_results
from tests.helpers import recalculated

V1_0 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.0.xlsx"
V1_6 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.6.xlsx"
WACC = 0.16776


def _inputs(**changes: dict) -> Inputs:
    inputs = build_inputs()
    for sheet, cells in changes.items():
        inputs[sheet].update(cells)
    return inputs


def _without(sheet: str, **changes: dict) -> Inputs:
    """Empresa fictícia sem nenhum número na aba `sheet`."""
    inputs = _inputs(**changes)
    inputs[sheet] = {}
    return inputs


# Os mesmos números fictícios, com só o que cada teste precisa mudar.
CASES: dict[str, Inputs] = {
    "base": _inputs(),
    "fim_de_ano": _inputs(Empresa={"C20": 0}),
    "ebitda_ruim": _inputs(
        Comps={"M7": -5_000, "M8": 0, "M9": None}, Transacoes={"I7": 0, "I8": -1_000}
    ),
    "multiplo": _inputs(DCF={"C7": 2}),
    "g10": _inputs(DCF={"C5": 0.10}),
    "g13": _inputs(DCF={"C5": 0.13}),
    "sem_balanco": _without("BP", Empresa={"C35": 0}),
    "sem_balanco_com_saldos": _without("BP", Empresa={"C35": 0})
    | {"BP": {"H8": 45_230, "H44": 80_000, "G10": 21_000, "G11": 14_000, "G30": 14_000}},
    "sem_dfc": _without("DFC", Empresa={"C36": 0}),
    "balanco_vazio": _without("BP"),
    "sem_data_base": _inputs(BP={f"H{row}": None for row in BALANCE_SHEET}),
    "campo_vazio": _inputs(Empresa={"C35": None}),
}


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Workbook]:
    """Recalcula todos os casos, quatro de cada vez."""
    folders = {name: tmp_path_factory.mktemp(name) for name in CASES}
    with ThreadPoolExecutor(max_workers=4) as pool:
        done = {name: pool.submit(recalculated, CASES[name], folders[name]) for name in CASES}
        return {name: job.result() for name, job in done.items()}


def _status(book: Workbook) -> dict[int, str]:
    sheet = book["Checagens"]
    return {sheet[f"B{row}"].value: sheet[f"F{row}"].value for row in range(8, 28)}


# ---------- 1. Meio de período no Gordon (já vinha da v1.2) ----------

def test_gordon_follows_the_mid_period_convention(books: dict[str, Workbook]) -> None:
    middle, end = books["base"]["DCF"], books["fim_de_ano"]["DCF"]
    stub = 92 / 365  # de 30/09 a 31/12/2026
    assert middle["C16"].value == pytest.approx(1 / (1 + WACC) ** (stub + 3.5))
    assert middle["C17"].value == pytest.approx(1 / (1 + WACC) ** (stub + 4))
    assert end["C16"].value == pytest.approx(end["C17"].value)  # convenção desligada: iguais


# ---------- 2. EV/EBITDA "n.s." ----------

def test_multiple_is_not_significant_without_positive_ebitda(books: dict[str, Workbook]) -> None:
    comps, deals = books["ebitda_ruim"]["Comps"], books["ebitda_ruim"]["Transacoes"]
    assert [comps[f"P{row}"].value for row in (7, 8)] == ["n.s.", "n.s."]  # negativo e zero
    assert comps["P9"].value in (None, "")  # sem EBITDA informado: vazio, não "n.s."
    # Só sobra o Par Quatro: (25 × 10.000 + 70.000) ÷ 40.000 = 8,0x
    assert comps["P10"].value == comps["P20"].value == pytest.approx(8)
    assert [deals[f"K{row}"].value for row in (7, 8)] == ["n.s.", "n.s."]
    assert deals["K20"].value == pytest.approx(8)  # 240.000 ÷ 30.000


# ---------- 3. Centro da sensibilidade ----------

@pytest.mark.parametrize("case", ["base", "fim_de_ano", "multiplo", "g13"])
def test_sensitivity_center_matches_the_dcf(books: dict[str, Workbook], case: str) -> None:
    book = books[case]
    assert _status(book)[18] == "OK"
    table = "E19" if case == "multiplo" else "E11"
    assert book["Sensibilidade"][table].value == pytest.approx(book["DCF"]["C35"].value, abs=1e-6)


@pytest.mark.parametrize("center", ["E11", "E19"])
def test_wrong_sensitivity_table_is_an_error(tmp_path: Path, center: str) -> None:
    broken = openpyxl.load_workbook(MODEL_PATH)
    broken["Sensibilidade"][center].value += "+0.02"  # dois centavos a mais por ação
    broken.save(tmp_path / "alterado.xlsx")
    book = recalculated(build_inputs(), tmp_path, tmp_path / "alterado.xlsx")
    assert book["Checagens"]["D25"].value == pytest.approx(0.02)
    assert _status(book)[18] == "ERRO"
    assert read_results(book).valuation is None


# ---------- 4. Alerta de 75% ----------

@pytest.mark.parametrize(
    ("case", "growth", "above_75", "above_85"),
    [("base", 0.05, "OK", "OK"), ("g10", 0.10, "ALERTA", "OK"), ("g13", 0.13, "ALERTA", "ALERTA")],
)
def test_terminal_value_alerts(
    books: dict[str, Workbook], case: str, growth: float, above_75: str, above_85: str
) -> None:
    # Conta à parte: fluxos de 19.213,6 crescendo 10% ao ano e ano terminal crescendo a g.
    stub = 92 / 365
    flows = 19_213.6 * stub / (1 + WACC) ** (stub / 2) + sum(
        19_213.6 * 1.1**year / (1 + WACC) ** (stub + year - 0.5) for year in range(1, 5)
    )
    revenue = 154_000 * 1.1**4
    terminal = revenue * (1 + growth) * (0.24 * 0.66 + 0.06 - 0.07 - 0.01) - 0.15 * revenue * growth
    terminal_value = terminal / (WACC - growth) / (1 + WACC) ** (stub + 3.5)
    share = terminal_value / (terminal_value + flows)

    book = books[case]
    assert book["DCF"]["C21"].value == pytest.approx(share, rel=1e-9)
    assert book["Checagens"]["D26"].value == pytest.approx(max(0, share - 0.75), abs=1e-9)
    status = _status(book)
    assert (status[19], status[9]) == (above_75, above_85)
    assert read_results(book).valuation is not None  # alerta não bloqueia


# ---------- 5. Lista suspensa: ver test_account_code_list_survives_filling ----------


# ---------- 6. Documentos disponíveis ----------

def test_checks_without_balance_have_no_data(books: dict[str, Workbook]) -> None:
    status = _status(books["sem_balanco"])
    assert {number for number, value in status.items() if value == "SEM DADOS"} == {1, 2, 3, 5, 20}


def test_checks_without_cash_flow_have_no_data(books: dict[str, Workbook]) -> None:
    status = _status(books["sem_dfc"])
    assert {number for number, value in status.items() if value == "SEM DADOS"} == {2}
    assert "ERRO" not in status.values()


def test_company_without_balance_needs_the_balances_typed(books: dict[str, Workbook]) -> None:
    # Sem os saldos, a planilha usaria dívida zero: o programa pede em vez de calcular.
    missing = read_results(books["sem_balanco"])
    assert missing.valuation is None
    assert len(missing.blocked_by) == 3
    assert ["caixa" in missing.blocked_by[0], "dívida" in missing.blocked_by[1]] == [True, True]

    typed = read_results(books["sem_balanco_com_saldos"])
    assert typed.blocked_by == []
    assert typed.valuation.net_debt == 80_000 - 45_230


@pytest.mark.parametrize(("case", "empty_columns"), [("balanco_vazio", 2), ("sem_data_base", 1)])
def test_empty_balance_is_pending(
    books: dict[str, Workbook], case: str, empty_columns: int
) -> None:
    assert books[case]["Checagens"]["D27"].value == empty_columns
    assert _status(books[case])[20] == "PENDENTE"
    results = read_results(books[case])
    assert results.valuation is None
    assert any("balanço está vazio" in reason for reason in results.blocked_by)


def test_blank_field_is_pending_not_absent(books: dict[str, Workbook]) -> None:
    status = _status(books["campo_vazio"])
    assert status[20] == "PENDENTE" and status[1] == "OK"


# ---------- Todas as situações sem erro de fórmula ----------

@pytest.mark.parametrize("case", list(CASES))
def test_no_formula_errors(books: dict[str, Workbook], case: str) -> None:
    errors = [
        f"{sheet.title}!{cell.coordinate}"
        for sheet in books[case]
        for row in sheet.iter_rows()
        for cell in row
        if cell.data_type == "e"
    ]
    assert errors == []


# ---------- Regressão ----------

def _differences(before: Workbook, after: Workbook) -> set[str]:
    """Células de `before` com outro valor em `after`."""
    changed = set()
    for sheet in before:
        for row in sheet.iter_rows():
            for cell in row:
                old, new = cell.value, after[sheet.title][cell.coordinate].value
                same = (
                    new == pytest.approx(old, rel=1e-9, abs=1e-9)
                    if isinstance(old, (int, float)) and isinstance(new, (int, float))
                    else old == new
                )
                if not same:
                    changed.add(f"{sheet.title}!{cell.coordinate}")
    return changed


def test_v1_7_keeps_every_number_of_v1_6(books: dict[str, Workbook], tmp_path: Path) -> None:
    before = recalculated(build_inputs(), tmp_path, V1_6)
    # Só textos de explicação e o número da versão mudam.
    assert _differences(before, books["base"]) == {
        "LEIAME!C6", "LEIAME!C30", "LEIAME!C48", "Checagens!B3",
    }


@pytest.mark.filterwarnings("ignore:Data Validation extension:UserWarning")
def test_gordon_correction_alone_on_v1_0(tmp_path: Path) -> None:
    """Efeito isolado da correção do meio de período, com os números fictícios na v1.0."""
    inputs = build_inputs()
    for column in "EFGHI":  # a v1.0 não tinha a premissa de novos arrendamentos
        for row in (62, 63, 64):
            del inputs["Premissas"][f"{column}{row}"]
    book = openpyxl.load_workbook(V1_0)
    middle = "(1+C9)^Projecao!H28"
    book["DCF"]["C17"] = f"=CHOOSE(C7,C13/{middle},C14*C16,AVERAGE(C13/{middle},C14*C16))"
    table = book["Sensibilidade"]
    for row in range(9, 14):
        for column in "CDEFG":
            cell = table[f"{column}{row}"]
            assert cell.value.count(f"(1+$B{row})^5") == 1
            cell.value = cell.value.replace(f"(1+$B{row})^5", f"(1+$B{row})^Projecao!$H$28")
    book.save(tmp_path / "v1.0_gordon.xlsx")
    (tmp_path / "antes").mkdir()
    before = recalculated(inputs, tmp_path / "antes", V1_0)
    after = recalculated(inputs, tmp_path / "depois", tmp_path / "v1.0_gordon.xlsx")

    # À mão: FCFF do ano 5 = 20.753,6 × 1,1^4; valor terminal = FCFF × 1,05 ÷ (WACC − 5%).
    terminal_value = 20_753.6 * 1.1**4 * 1.05 / (WACC - 0.05)
    old, new = terminal_value / (1 + WACC) ** 5, terminal_value / (1 + WACC) ** 4.5
    assert before["DCF"]["C17"].value == pytest.approx(old)
    assert after["DCF"]["C17"].value == pytest.approx(new)
    for cell in ("C22", "C31"):  # EV e equity value sobem o mesmo valor
        assert after["DCF"][cell].value - before["DCF"][cell].value == pytest.approx(new - old)
    assert round(before["DCF"]["C34"].value, 2) == 17.13
    assert round(after["DCF"]["C34"].value, 2) == 18.13
    assert after["DCF"]["C34"].value == pytest.approx(after["Sensibilidade"]["E11"].value)

    # Nada fora do DCF, da sensibilidade e dos resumos que leem o DCF muda.
    changed = {name.split("!")[0] for name in _differences(before, after)}
    assert changed <= {"DCF", "Sensibilidade", "Empresa", "FootballField", "Checagens"}
    assert not {"DCF!C10", "DCF!C13", "DCF!C14", "DCF!C24"} & _differences(before, after)
