"""Lojas Renner: o de-para das contas em outro setor e o LTM nos três trimestres."""

from datetime import date

import pandas as pd
import pytest
from openpyxl.workbook import Workbook

from src.checagens.checks import read_checks
from src.config import MODEL_PATH
from src.entrada import public_company
from src.entrada.public_company import COMPANIES, fill
from src.padronizacao.cvm_accounts import classify
from src.valuation.results import apply_inputs, recalculated_workbook
from tests.test_public_company import _accounts, needs_cvm

RENNER = "Lojas Renner (LREN3)"
DATES = {"1T26": date(2026, 3, 31), "2T26": date(2026, 6, 30), "3T26": date(2026, 9, 30)}


def _cash_flow(*rows: tuple[str, str, float]) -> pd.DataFrame:
    """DFC mínima com as contas dadas no nível 6.0X.YY.ZZ (ou 6.0X.YY) e as contas-mãe somadas."""
    totals: dict[str, float] = {}
    for code, _, value in rows:
        parts = code.split(".")
        for size in range(2, len(parts)):
            parent = ".".join(parts[:size])
            totals[parent] = totals.get(parent, 0) + value
    return _accounts(*((code, "Grupo", value) for code, value in totals.items()), *rows)


@pytest.mark.parametrize(
    ("code", "description", "standard"),
    [  # nomes que a WEG não usa
        ("6.01.01.02", "Depreciações e amortizações", "DDA"),
        ("6.01.02.09", "Pagamento de imposto de renda e contribuição social", "DIRP"),
        ("6.02.04", "Recebimentos por vendas de ativos fixos", "VDA"),
        ("6.02.05", "Aquisição de controladas, líquida do caixa", "AQ"),
        ("6.03.01", "Captações de empréstimos", "CAPT"),
        ("6.03.02", "Aumento do capital social", "ACOES"),
        ("6.03.04", "Recompra de ações", "ACOES"),
    ],
)
def test_names_used_by_other_companies(code: str, description: str, standard: str) -> None:
    lines, _ = classify("DFC", _cash_flow((code, description, 100)))
    assert {key: line.value for key, line in lines.items()} == {standard: 100}


def test_net_borrowings_are_not_split_by_guess() -> None:
    # "Captações e amortização" numa linha só: fica em outros, com revisão, e não vira captação.
    row = ("6.03.03", "Captações e amortização de empréstimos e debêntures", -500)
    lines, _ = classify("DFC", _cash_flow(row))
    assert lines["OFCF"].value == -500 and "CAPT" not in lines
    assert lines["OFCF"].review


def test_card_obligations_are_flagged_for_the_analyst() -> None:
    lines, _ = classify(
        "BPP",
        _accounts(
            ("2", "Passivo Total", 100),
            ("2.01", "Passivo Circulante", 100),
            ("2.01.05", "Outras Obrigações", 100),
            ("2.01.05.02", "Outros", 100),
            ("2.01.05.02.07", "Obrigações com Administradoras de Cartões", 100),
        ),
    )
    assert lines["OPC"].value == 100 and lines["OPC"].review


def test_total_income_tax_added_back_is_split() -> None:
    # Lucro 100 depois de imposto corrente de 30 e diferido positivo de 10: a DFC soma de volta 20.
    cash = _cash_flow(
        ("6.01.01.01", "Lucro líquido do período", 100),
        ("6.01.01.02", "Depreciações e amortizações", 50),
        ("6.01.01.09", "Imposto de renda e contribuição social", 20),
    )
    lines, _ = classify("DFC", cash)
    income = {"RL": public_company.Line(120), "IRC": public_company.Line(-30), "IRD": public_company.Line(10)}
    result = public_company._cash_flow(lines, income)
    assert result["DDA"].value == 50
    assert result["DIRD"].value == -10  # sem efeito caixa
    assert result["DOCG"].value == 30  # corrente: volta aqui e sai em impostos pagos


@pytest.fixture(scope="module")
def renner() -> dict[str, Workbook]:
    books = {}
    for quarter, reference in DATES.items():
        filled = fill(COMPANIES[RENNER], 2025, reference, date(2026, 12, 27))
        assert filled.problems == []
        inputs = {sheet: cells for sheet, cells in filled.inputs.items() if cells}
        books[quarter] = recalculated_workbook(apply_inputs(MODEL_PATH.read_bytes(), inputs))
    return books


@needs_cvm
@pytest.mark.parametrize("quarter", DATES)
def test_origin_checks_are_clean(renner: dict[str, Workbook], quarter: str) -> None:
    status = {check.number: check.status for check in read_checks(renner[quarter])}
    assert [status[number] for number in (1, 2, 3)] == ["OK"] * 3
    assert status[7] == "PENDENTE"  # premissas são do analista: o valuation não sai


@needs_cvm
@pytest.mark.parametrize(
    ("sheet", "cell", "expected"),
    [  # números das demonstrações publicadas (R$ mil)
        ("DRE", "G8", 15_829_500),
        ("DRE", "G29", 1_457_566),
        ("DFC", "G9", 1_290_958),  # igual à conta 7.04.01 da DVA
        ("DFC", "F9", 1_244_254),
        ("BP", "G27", 19_626_027),
        ("BP", "H27", 18_954_537),
        ("BP", "H60", 10_212_929),
    ],
)
def test_renner_matches_published_statements(
    renner: dict[str, Workbook], sheet: str, cell: str, expected: float
) -> None:
    assert renner["3T26"][sheet][cell].value == pytest.approx(expected, rel=5e-6)
