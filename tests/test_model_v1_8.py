"""Modelo v1.8: empresa fechada, múltiplos novos, média histórica e regressão contra o v1.7."""

import openpyxl
import pytest
from openpyxl.workbook import Workbook

from src.config import MODEL_PATH, ROOT
from src.entrada.example_company import build_inputs
from src.excel.writer import Inputs, write_inputs
from src.valuation.results import read_results
from tests.helpers import differences, formula_errors, recalculate_all, recalculated, status

V1_7 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.7.xlsx"
V1_8 = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.8.xlsx"
BRIDGE = -39_770 - 2_240 + 3_000  # dívida líquida, não controladores e coligadas
YEARS = "CDEFG"

CLOSED = {"C39": 2, "C16": None, "C17": None}
# Pares: EV de 300.000, 360.000, 560.000 e 320.000; market cap de 200.000, 300.000, 400.000 e 250.000.
NEW_MULTIPLES = {
    "U7": 50_000, "U8": 45_000, "U9": 70_000, "U10": 32_000,
    "V7": 100_000, "V8": 150_000, "V9": 160_000, "V10": 62_500,
    "W7": 10_000, "W8": -12_000, "W9": 0, "W10": 10_000,  # o sinal digitado não importa
    # Ciclo: só o primeiro, o terceiro e o quinto ano
    "Y5": 0, "AA5": 0,
    "X7": 40_000, "Y7": 50_000, "Z7": 60_000, "AA7": 70_000, "AB7": 80_000,
    "X8": 30_000, "Z8": 60_000, "AB8": 90_000,  # falta só ano que não foi escolhido
    "X9": 80_000, "Y9": 80_000, "AA9": 80_000, "AB9": 80_000,  # falta um ano escolhido
    "X10": -10_000, "Z10": -20_000, "AB10": 30_000,  # média zero
}


def _inputs(**changes: dict) -> Inputs:
    inputs = build_inputs()
    for sheet, cells in changes.items():
        inputs.setdefault(sheet, {}).update(cells)
    return inputs


def _three_years_only() -> Inputs:
    """Empresa com demonstrações só dos três últimos anos."""
    inputs = _inputs(Premissas={"C4": 5})
    for sheet in ("DRE", "DFC", "BP"):
        inputs[sheet] = {cell: value for cell, value in inputs[sheet].items() if cell[0] not in "CD"}
    return inputs


UNEVEN = {"F8": 150_000}  # receita de 2024 fora do padrão, para os anos terem médias diferentes
CASES: dict[str, Inputs] = {
    "aberta": _inputs(),
    "fechada": _inputs(Empresa=CLOSED, FootballField={"C11": None, "D11": None}),
    "fechada_com_sobras": _inputs(Empresa={"C39": 2}),  # ações, preço e 52 semanas digitados
    "fechada_multiplo": _inputs(Empresa=CLOSED, DCF={"C7": 2}),
    "desconto": _inputs(Empresa=CLOSED | {"C41": 0.20}),
    "desconto_transacoes": _inputs(Empresa=CLOSED | {"C41": 0.20, "C42": 1}),
    "desconto_aberta": _inputs(Empresa={"C41": 0.10}),
    "risco_especifico": _inputs(WACC={"C13": 0.03}),
    "presumido": _inputs(Empresa=CLOSED | {"C40": "Lucro Presumido"}),
    "sem_regime": _inputs(Empresa=CLOSED | {"C40": None}),
    "sem_tipo": _inputs(Empresa={"C39": None}),
    "multiplos": _inputs(Comps=NEW_MULTIPLES),
    "multiplos_ns": _inputs(
        Comps=NEW_MULTIPLES
        | {"U7": 0, "U8": -1_000, "V7": -5_000, "V8": 0, "E7": 0}
        | {f"{column}5": 0 for column in ("X", "Z", "AB")}
    ),
    "media_1": _inputs(Premissas={"C4": 1}),
    "media_2": _inputs(Premissas={"C4": 2}, DRE=UNEVEN),
    "media_2_pre": _inputs(Premissas={"C4": 2}, DRE=UNEVEN, Empresa={"C14": 0}),
    "media_5": _inputs(Premissas={"C4": 5}),
    "media_vazia": _inputs(Premissas={"C4": None}),
    "tres_anos": _three_years_only(),
}


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Workbook]:
    return recalculate_all(CASES, tmp_path_factory)


# ---------- 1. Aba Empresa ----------

def test_specific_risk_premium_raises_the_cost_of_equity(books: dict[str, Workbook]) -> None:
    sheet = books["risco_especifico"]["WACC"]
    assert sheet["C14"].value == pytest.approx(0.2199)  # 18,99% + 3%
    assert sheet["C19"].value == pytest.approx(0.8 * 0.2199 + 0.2 * 0.0792)


def test_liquidity_discount_reduces_the_equity_value(books: dict[str, Workbook]) -> None:
    before, after = books["fechada"], books["desconto"]
    full = before["DCF"]["C32"].value
    assert after["DCF"]["C31"].value == pytest.approx(full)
    assert after["DCF"]["C32"].value == pytest.approx(full * 0.8)
    assert after["DCF"]["C23"].value == pytest.approx(before["DCF"]["C23"].value)  # o EV não muda
    # Comparáveis: (6,5 × 46.500 − 39.010) × 0,8
    assert after["Comps"]["I29"].value == pytest.approx((6.5 * 46_500 + BRIDGE) * 0.8)
    # Transações: fora do desconto por padrão; entram só com o campo ligado
    assert after["Transacoes"]["I28"].value == pytest.approx(7 * 46_500 + BRIDGE)
    deals = books["desconto_transacoes"]["Transacoes"]
    assert deals["I28"].value == pytest.approx((7 * 46_500 + BRIDGE) * 0.8)
    assert status(after)[18] == "OK"

    listed = books["desconto_aberta"]["DCF"]["C35"].value
    assert listed == pytest.approx(books["aberta"]["DCF"]["C35"].value * 0.9)


def test_tax_regime_and_type_are_checked(books: dict[str, Workbook]) -> None:
    assert status(books["fechada"])[21] == "OK"
    assert status(books["presumido"])[21] == "ALERTA"
    assert read_results(books["presumido"]).valuation is not None
    for case in ("sem_regime", "sem_tipo"):
        assert status(books[case])[21] == "PENDENTE"
        results = read_results(books[case])
        assert results.valuation is None
        assert any("regime tributário" in reason for reason in results.blocked_by)


# ---------- 2. Múltiplos novos ----------

def _column(book: Workbook, column: str, rows: range = range(7, 11)) -> list:
    return [book["Comps"][f"{column}{row}"].value or "" for row in rows]


def test_new_multiples(books: dict[str, Workbook]) -> None:
    book = books["multiplos"]
    assert _column(book, "AD") == pytest.approx([6, 8, 8, 10])  # EV ÷ EBIT
    assert _column(book, "AE") == pytest.approx([2, 2, 2.5, 4])  # market cap ÷ PL
    sheet = book["Comps"]
    yields = [sheet[f"AF{row}"].value for row in range(7, 11)]
    assert yields == pytest.approx([0.05, 0.04, 0, 0.04])
    # Médias de 60.000 (40, 60 e 80) e 60.000 (30, 60 e 90); a terceira falta; a quarta é zero.
    assert _column(book, "AC", range(7, 9)) == pytest.approx([60_000, 60_000])
    assert _column(book, "AG") == [pytest.approx(5), pytest.approx(6), "", "n.s."]


def test_new_multiples_statistics(books: dict[str, Workbook]) -> None:
    sheet = books["multiplos"]["Comps"]
    # EV/EBIT de 6, 8, 8 e 10: máximo, 3º quartil, mediana, média, 1º quartil e mínimo
    assert [sheet[f"AD{row}"].value for row in range(18, 24)] == pytest.approx([10, 8.5, 8, 8, 7.5, 6])
    assert sheet["AE20"].value == pytest.approx(2.25)
    assert sheet["AF20"].value == pytest.approx(0.04)
    assert sheet["AG20"].value == pytest.approx(5.5)  # vazio e "n.s." ficam fora


def test_new_multiples_without_positive_denominator(books: dict[str, Workbook]) -> None:
    book = books["multiplos_ns"]
    assert _column(book, "AD")[:2] == ["n.s.", "n.s."]
    assert _column(book, "AE")[:2] == ["n.s.", "n.s."]
    assert book["Comps"]["AF7"].value == "n.s."  # valor de mercado zero
    assert _column(book, "AG") == ["", "", "", ""]  # nenhum ano escolhido


# ---------- 3. Empresa fechada ----------

def test_closed_company_shows_total_equity_value(books: dict[str, Workbook]) -> None:
    book, listed = books["fechada"], books["aberta"]
    total = listed["DCF"]["C23"].value + BRIDGE
    assert total == pytest.approx(182_139.40, abs=0.01)
    assert book["DCF"]["C35"].value == pytest.approx(total)
    assert book["DCF"]["B35"].value == "EQUITY VALUE TOTAL (R$ mil)"
    assert book["Sensibilidade"]["E11"].value == pytest.approx(total)
    assert book["Empresa"]["C27"].value == pytest.approx(total)
    assert book["FootballField"]["C14"].value == pytest.approx(total)
    # Toda a tabela é a da companhia aberta vezes as 10.000 mil ações.
    for cell in ("C9", "G13", "C17", "G21"):
        per_share = listed["Sensibilidade"][cell].value
        assert book["Sensibilidade"][cell].value == pytest.approx(per_share * 10_000)
    assert book["Comps"]["I29"].value == pytest.approx(6.5 * 46_500 + BRIDGE)
    assert book["Comps"]["I30"].value == pytest.approx(11 * 20_150)  # P/L mediano × lucro LTM
    assert book["Transacoes"]["I28"].value == pytest.approx(7 * 46_500 + BRIDGE)
    assert status(book)[13] == "OK"  # não pede número de ações
    assert status(book)[18] == status(books["fechada_multiplo"])[18] == "OK"


@pytest.mark.parametrize("case", ["fechada", "fechada_com_sobras"])
def test_closed_company_has_no_price_or_upside(books: dict[str, Workbook], case: str) -> None:
    book = books[case]
    empty = {
        "DCF": ("B36", "C36", "B37", "C37", "B39", "C39", "B40", "C40", "B41", "C41", "D41"),
        "Empresa": ("B28", "C28"),
        "FootballField": ("B11", "F11", "B13", "C13"),
        "WACC": ("D8",),
    }
    for sheet, cells in empty.items():
        for cell in cells:
            assert book[sheet][cell].value in (None, ""), f"{sheet}!{cell}"
    assert book["FootballField"]["E11"].value == 0  # a barra da cotação some do gráfico
    shown = [
        f"{sheet}!{cell.coordinate}"
        for sheet in ("DCF", "Sensibilidade", "FootballField", "Comps", "Transacoes")
        for row in book[sheet].iter_rows(max_col=10)
        for cell in row
        if isinstance(cell.value, str)
        and ("por ação" in cell.value.lower() or "r$/ação" in cell.value.lower())
    ]
    assert shown == []

    valuation = read_results(book).valuation
    assert valuation.closed and valuation.price is None and valuation.upside is None
    assert len(valuation.football_field) == 5
    assert valuation.shown_value == pytest.approx(182_139.40, abs=0.01)


def test_chart_and_number_formats_survive_filling(tmp_path) -> None:
    filled = openpyxl.load_workbook(write_inputs(MODEL_PATH, tmp_path / "f.xlsx", CASES["fechada"]))
    chart = filled["FootballField"]._charts[0]
    assert chart.title.tx.strRef.f == "FootballField!$B$18"
    assert filled.defined_names["EmpresaFechada"].attr_text == "Empresa!$C$39=2"
    for sheet in ("Empresa", "DCF", "Sensibilidade", "Comps", "Transacoes", "FootballField"):
        rules = [rule for item in filled[sheet].conditional_formatting for rule in item.rules]
        formats = [rule.dxf.numFmt.formatCode for rule in rules if rule.formula == ["EmpresaFechada"]]
        hidden = [";;;"] if sheet == "FootballField" else []  # linha da cotação
        assert formats == [*hidden, '#,##0;\\(#,##0\\);"-"'], sheet


# ---------- 4. Média histórica ----------

@pytest.mark.parametrize(
    ("case", "growth", "header"),
    [  # crescimento: 10%, 9,09%, 8,33% e 7,69% de 2022 a 2025
        ("media_1", 1.4 / 1.3 - 1, "Média hist. (1 ano)"),
        ("aberta", (1.2 / 1.1 + 1.3 / 1.2 + 1.4 / 1.3) / 3 - 1, "Média hist. (3 anos)"),
        ("media_5", (1.1 + 1.2 / 1.1 + 1.3 / 1.2 + 1.4 / 1.3) / 4 - 1, "Média hist. (5 anos)"),
    ],
)
def test_average_uses_the_chosen_years(
    books: dict[str, Workbook], case: str, growth: float, header: str
) -> None:
    sheet = books[case]["Premissas"]
    assert sheet["C7"].value == pytest.approx(growth)
    assert sheet["C5"].value == header


@pytest.mark.parametrize(("case", "margin", "depreciation"), [("media_2", 48, 19), ("media_2_pre", 49, 20)])
def test_every_average_column_follows_the_field(
    books: dict[str, Workbook], case: str, margin: int, depreciation: int
) -> None:
    book = books[case]
    sources = {
        7: ("DRE", 46), 13: ("DRE", margin), 19: ("Indicadores", depreciation), 25: ("Indicadores", 17),
        31: ("CapGiro", 34), 37: ("CapGiro", 28), 43: ("CapGiro", 29), 49: ("CapGiro", 30),
        55: ("CapGiro", 33), 67: ("DRE", 52),
    }
    for row, (sheet, source) in sources.items():
        last_two = [book[sheet][f"{column}{source}"].value for column in "FG"]
        assert book["Premissas"][f"C{row}"].value == pytest.approx(sum(last_two) / 2), f"C{row}"
    leases = [book["DRE"][f"{column}35"].value / book["DRE"][f"{column}8"].value for column in "FG"]
    assert book["Premissas"]["C61"].value == pytest.approx(sum(leases) / 2)
    # À mão: receita de 150.000 em 2024 e 140.000 em 2025; capex de 9.100 e 9.800.
    assert book["Premissas"]["C25"].value == pytest.approx((9_100 / 150_000 + 9_800 / 140_000) / 2)


def test_average_with_fewer_years_than_chosen(books: dict[str, Workbook]) -> None:
    sheet = books["tres_anos"]["Premissas"]
    assert sheet["C7"].value == pytest.approx((1.3 / 1.2 + 1.4 / 1.3) / 2 - 1)
    assert sheet["C13"].value == pytest.approx(0.30)


def test_blank_average_field_is_pending(books: dict[str, Workbook]) -> None:
    assert status(books["media_vazia"])[7] == "PENDENTE"
    assert read_results(books["media_vazia"]).valuation is None


# ---------- Todas as situações ----------

@pytest.mark.parametrize("case", list(CASES))
def test_no_formula_errors(books: dict[str, Workbook], case: str) -> None:
    assert formula_errors(books[case]) == []


def test_v1_8_keeps_every_number_of_v1_7(tmp_path) -> None:
    before = recalculated(build_inputs(), tmp_path / "antes", V1_7)
    after = recalculated(build_inputs(), tmp_path / "depois", V1_8)
    # Só textos de explicação e células novas mudam; nenhum número da companhia aberta.
    assert differences(before, after) == {
        "Premissas!B4", "Premissas!C4", "Premissas!K4", "DCF!B31", "DCF!C31", "DCF!D31",
        "LEIAME!C30", "LEIAME!C43", "Empresa!D17", "Pitchbook!D15", "Pitchbook!D17",
        "Checagens!C20", "Checagens!G20", "Checagens!C25",
    }
