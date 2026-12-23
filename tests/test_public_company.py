"""Leitura da CVM: classificação das contas e conferência com a WEG."""

from datetime import date

import openpyxl
import pandas as pd
import pytest
from openpyxl.workbook import Workbook
from streamlit.testing.v1 import AppTest

from src.checagens.reference import Reference, compare
from src.config import MODEL_PATH, ROOT
from src.entrada.cvm import CACHE, file_name
from src.entrada.public_company import COMPANIES, fill, open_items
from src.padronizacao.cvm_accounts import classify, equity_movements
from src.valuation.results import apply_inputs, read_results, recalculated_workbook

FILES = [file_name("DFP", year) for year in range(2021, 2026)]
FILES += [file_name("ITR", year) for year in (2025, 2026)]
needs_cvm = pytest.mark.skipif(
    not all((CACHE / name).exists() for name in FILES), reason="arquivos da CVM não baixados"
)


def _accounts(*rows: tuple[str, str, float]) -> pd.DataFrame:
    return pd.DataFrame(rows, columns=["code", "name_", "value"])


def test_same_code_with_different_meaning_follows_the_description() -> None:
    # A WEG usa 6.01.02.02 para "contas a pagar" num ano e "estoques" em outro.
    old, _ = classify("DFC", _accounts(("6.01.02.02", "Aumento/Redução nas Contas a Pagar", 10)))
    assert old == {}  # sem a conta-mãe não há de onde descer
    tree = (("6.01", "FCO", 10), ("6.01.02", "Variações", 10))
    stock, _ = classify("DFC", _accounts(*tree, ("6.01.02.02", "(Aumento)/redução nos estoques", 10)))
    payables, _ = classify("DFC", _accounts(*tree, ("6.01.02.02", "Aumento/Redução nas Contas a Pagar", 10)))
    assert stock["DEST"].value == 10
    assert payables["DOCG"].value == 10


def test_each_amount_enters_once() -> None:
    lines, problems = classify(
        "BPP",
        _accounts(
            ("2", "Passivo Total", 100),
            ("2.01", "Passivo Circulante", 100),
            ("2.01.05", "Outras Obrigações", 100),
            ("2.01.05.02", "Outros", 100),
            ("2.01.05.02.01", "Dividendos e JCP a Pagar", 30),
            ("2.01.05.02.04", "Adiantamento de Clientes", 25),
            ("2.01.05.02.07", "Arrendamentos", 5),
            ("2.01.05.02.08", "Provisão para garantias de produtos", 40),
        ),
    )
    assert {code: line.value for code, line in lines.items()} == {
        "DIVP": 30, "ADC": 25, "ARRCP": 5, "OPC": 40,
    }
    assert problems == []


def test_group_that_does_not_add_up_is_reported() -> None:
    _, problems = classify(
        "BPA",
        _accounts(("1", "Ativo", 100), ("1.01", "Circulante", 100), ("1.01.01", "Caixa", 60)),
    )
    assert len(problems) == 1 and "não somam" in problems[0]


def test_unknown_account_is_reported_not_guessed() -> None:
    _, problems = classify("DRE", _accounts(("3.04", "Despesas", -5), ("3.04.09", "Conta nova", -5)))
    assert any("sem classificação" in item for item in problems)


def test_equity_movements_skip_balances_and_net_income() -> None:
    lines = equity_movements(
        _accounts(
            ("5.01", "Saldos Iniciais", 100),
            ("5.04", "Transações de Capital com os Sócios", -18),
            ("5.04.05", "Ações em Tesouraria Vendidas", 2),
            ("5.04.06", "Dividendos", -20),
            ("5.05", "Resultado Abrangente Total", 33),
            ("5.05.01", "Lucro Líquido do Período", 30),
            ("5.05.02", "Outros Resultados Abrangentes", 3),
            ("5.05.02.04", "Ajustes de Conversão do Período", 3),
            ("5.06", "Mutações Internas", -4),
            ("5.06.04", "Pagamento de Dividendos", -4),
            ("5.07", "Saldos Finais", 111),
        )
    )
    assert {code: line.value for code, line in lines.items()} == {"PLCAP": 2, "PLDIV": -24, "PLORA": 3}


@pytest.fixture(scope="module")
def weg() -> Workbook:
    filled = fill(COMPANIES["WEG (WEGE3)"], 2025, date(2026, 9, 30), date(2026, 12, 16))
    assert filled.problems == []
    # Ficha de critérios confirmada, como o analista faz no painel.
    filled.inputs["Empresa"] |= {"C45": "Treino", "C46": 0, "C49": date(2026, 12, 16)}
    return recalculated_workbook(apply_inputs(MODEL_PATH.read_bytes(), filled.inputs))


@needs_cvm
@pytest.mark.parametrize(
    ("sheet", "cell", "expected"),
    [  # números das demonstrações publicadas (R$ mil)
        ("DRE", "G8", 40_804_110),
        ("DRE", "H8", 40_804_110 + 30_472_677 - 30_557_320),
        ("DRE", "G18", 7_998_741),
        ("DRE", "G36", 7_998_741 + 11_616 + 1_001_296),
        ("DRE", "G29", 6_775_958),
        ("BP", "H27", 45_635_446),
        ("BP", "H60", 21_367_143),
        ("DFC", "G21", 6_451_033),
        ("DFC", "H44", -228_467 - 226_856 + 366_867),
        # dívida 1.917.755 + 1.836.690; caixa 5.484.016 + 855.431 + 11.755
        ("DivLiquida", "H22", 3_754_445 - 6_351_202),
        ("Empresa", "C16", 4_195_829.691),
        ("WACC", "C25", 1.0486 * 1.0402 / 1.0207 - 1),
        # Ke = 6,86% + 1,04 × (1 + 0,66 × 2,3%) × 4,2% + 3,1%; WACC com Kd de 8,85% × 0,66
        ("WACC", "C14", 0.0686 + 1.04 * (1 + 0.66 * 0.023) * 0.042 + 0.031),
        ("WACC", "C19", ((0.0686 + 1.04 * (1 + 0.66 * 0.023) * 0.042 + 0.031) + 0.023 * 0.0885 * 0.66) / 1.023),
        ("WACC", "D8", -1_804_665 / (4_195_829.691 * 46.54)),  # referência: dívida líquida
        ("Premissas", "E71", 0.17),
        ("Premissas", "I71", 0.34),
        ("DRE", "H52", (1_371_719 + 986_375 - 1_008_641) / 8_039_731),  # 16,8%
    ],
)
def test_weg_matches_published_statements(
    weg: Workbook, sheet: str, cell: str, expected: float
) -> None:
    assert weg[sheet][cell].value == pytest.approx(expected, rel=1e-6)


@needs_cvm
def test_weg_integrity_and_valuation(weg: Workbook) -> None:
    results = read_results(weg)
    status = {check.number: check.status for check in results.checks}
    assert [status[number] for number in (1, 2, 3)] == ["OK"] * 3
    # 12,85: mesmo valor do DCF refeito à parte, fora da planilha, com as premissas do cenário base
    assert weg["DCF"]["C35"].value == pytest.approx(12.85, abs=0.005)
    assert results.valuation is not None
    # Sem múltiplo de saída, comparáveis e 52 semanas, só o DCF por Gordon tem faixa
    assert [bar.method for bar in results.valuation.football_field] == ["DCF — WACC × g (Gordon)"]
    assert weg["DCF"]["C20"].value in (None, "")
    assert weg["LogPremissas"]["C24"].value == "Novos arrendamentos sobre a receita"
    assert "Estimativa" in weg["LogPremissas"]["G24"].value
    pending, _ = open_items(weg)
    assert any("arrendamentos" in item for item in pending)


@needs_cvm
def test_every_statement_number_has_a_source(weg: Workbook) -> None:
    filled = fill(COMPANIES["WEG (WEGE3)"], 2025, date(2026, 9, 30), date(2026, 12, 16)).inputs
    numbers = sum(len(filled[sheet]) for sheet in ("DRE", "BP", "DFC")) + 1  # + ações
    numbers += sum(isinstance(item.value, (int, float)) for item in COMPANIES["WEG (WEGE3)"].data)
    values = [value for cell, value in filled["Fontes"].items() if cell.startswith("E")]
    assert sum(isinstance(value, (int, float)) for value in values) == numbers


@needs_cvm
def test_weg_wacc_is_logged_and_matches_the_conversion(weg: Workbook) -> None:
    assert weg["WACC"]["C6"].value == pytest.approx(weg["WACC"]["D6"].value, abs=1e-4)
    assert round(weg["WACC"]["C19"].value, 3) == 0.142  # a escolha do analista
    logged = {row[0]: row[3] for row in weg["LogPremissas"]["C7:F13"] for row in [[c.value for c in row]]}
    assert logged["Taxa livre de risco"] == "6,86%" and logged["Beta desalavancado"] == "1,04"
    assert weg["DCF"]["C5"].value == 0.055
    assert weg["LogPremissas"]["C14"].value == "Crescimento na perpetuidade"
    assert not any("Cotação" in item for item in open_items(weg)[0])


def test_comparison_classifies_the_gap() -> None:
    workbook = openpyxl.Workbook()
    workbook.create_sheet("Empresa")["C10"] = 2025
    sheet = workbook.create_sheet("DRE")
    sheet["G8"], sheet["J8"] = 400, 300
    references = [
        Reference("receita líquida", "2025", 401, "", ""),
        Reference("receita líquida", "4T25", 90, "", ""),
        Reference("receita líquida", "4T25", 90, "", "", "critério diferente"),
        Reference("receita líquida", "3T26", 90, "", ""),
    ]
    table = compare(workbook, references)
    assert list(table["Situação"]) == ["Dentro de 2%", "Investigar", "Explicada", "Sem comparação"]
    assert table["Programa"][1] == 100


@needs_cvm
def test_panel_shows_the_public_company() -> None:
    app = AppTest.from_file(str(ROOT / "app.py"), default_timeout=180).run()
    app.radio[0].set_value("Companhia aberta (CVM)").run()
    assert not app.exception
    assert app.header[0].value == "WEG S.A."
    assert not app.metric  # sem a ficha confirmada, nenhum resultado aparece
    assert any("sugestões" in item.value for item in app.info)
    assert any("classificação da B3" in item.value for item in app.caption)
    assert any("Pagamento de arrendamentos" in item.value for item in app.markdown)


@needs_cvm
def test_dividends_payable_stay_out_of_net_debt(weg: Workbook) -> None:
    # Regra do projeto: só entram se um contrato ou covenant disser que entram.
    assert weg["BP"]["H38"].value == 2_833_763  # dividendos a pagar no curto prazo
    debt_and_leases = 3_754_445 + 792_092
    assert weg["DivLiquida"]["H24"].value == pytest.approx(debt_and_leases - 6_351_202)
    assert any("covenant" in item for item in open_items(weg)[0])
