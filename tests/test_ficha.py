"""Ficha de critérios: sugestões, origem, pendências, registro e memória."""

import json
from datetime import date
from io import BytesIO
from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook import Workbook

from src.config import MODEL_PATH
from src.entrada.example_company import build_inputs_without_balance, build_inputs_without_cash_flow
from src.excel.writer import Inputs
from src.ficha.fields import (
    CLOSED,
    FIELDS,
    Suggester,
    Suggestion,
    Values,
    criteria_entries,
    problems,
    read_values,
    sectors,
    sheet_facts,
    split_by_term,
    to_inputs,
)
from src.ficha.memory import CriteriaMemory
from src.ficha.sources import cash_flow_source
from src.valuation.assumptions import write_log
from src.valuation.results import apply_inputs
from tests.helpers import example_inputs

TODAY = date(2026, 12, 23)
RETAIL = "Consumo Cíclico › Comércio"
MODEL = openpyxl.load_workbook(MODEL_PATH)


def _book(inputs: Inputs) -> Workbook:
    return openpyxl.load_workbook(BytesIO(apply_inputs(MODEL_PATH.read_bytes(), inputs)))


def _fill(suggester: Suggester, **chosen: object) -> tuple[Values, dict[str, Suggestion]]:
    """Percorre a ficha como a tela: aceita a sugestão, menos no que o analista escolheu."""
    values: Values = dict(suggester.facts)
    suggestions = {}
    for field in FIELDS:
        suggestions[field.key] = suggester.suggest(field, values)
        values[field.key] = chosen.get(field.key, suggestions[field.key].value)
    return values, suggestions


@pytest.fixture
def unconfirmed() -> Workbook:
    return _book(example_inputs(Empresa={"C7": None, "C45": None, "C46": None, "C49": None}))


def test_every_field_shows_where_the_suggestion_came_from(unconfirmed: Workbook) -> None:
    values, suggestions = _fill(Suggester(unconfirmed, read_values(MODEL)))
    assert all(item.origin for item in suggestions.values())
    assert suggestions["ifrs16"] == Suggestion(1, "padrão do modelo")
    assert suggestions["regime"].value == "Lucro Real"
    assert suggestions["tax_rate"] == Suggestion(0.34, "IR de 25% + CSLL de 9% no Lucro Real")
    assert suggestions["has_balance"] == Suggestion(1, "planilha")
    assert suggestions["has_cash_book"].value == 0
    # Só o setor não tem de onde vir: continua pendente, sem palpite.
    assert problems(values) == {"sector": "Falta preencher."}


def test_retail_suggests_the_pre_ifrs16_criterion(unconfirmed: Workbook) -> None:
    _, suggestions = _fill(Suggester(unconfirmed, read_values(MODEL)), sector=RETAIL)
    assert suggestions["ifrs16"] == Suggestion(0, "padrão do setor")
    assert sectors()["Consumo Cíclico › Utilidades Domésticas"] == 1


def test_closed_company_must_answer_the_tax_regime(unconfirmed: Workbook) -> None:
    suggester = Suggester(unconfirmed, read_values(MODEL))
    values, _ = _fill(suggester, sector=RETAIL, kind=CLOSED)
    assert set(problems(values)) == {"regime", "tax_rate"}  # não supõe Lucro Real nem 34%
    values, _ = _fill(suggester, sector=RETAIL, kind=CLOSED, regime="Lucro Real")
    assert problems(values) == {}
    values, _ = _fill(suggester, sector=RETAIL, kind=CLOSED, regime="Lucro Presumido")
    assert set(problems(values)) == {"tax_rate"}


def test_client_valuation_is_always_confidential(unconfirmed: Workbook) -> None:
    values, suggestions = _fill(Suggester(unconfirmed, read_values(MODEL)), sector=RETAIL, purpose="Cliente")
    assert suggestions["confidential"].value == 1 and problems(values) == {}
    assert "confidential" in problems(values | {"confidential": 0})


@pytest.mark.parametrize(
    ("reference", "valid"),
    [(date(2025, 12, 31), True), (date(2026, 12, 30), True), (date(2026, 12, 31), False), (date(2025, 9, 30), False)],
)
def test_reference_date_must_be_inside_year_one(unconfirmed: Workbook, reference: date, valid: bool) -> None:
    values, _ = _fill(Suggester(unconfirmed, read_values(MODEL)), sector=RETAIL, reference=reference)
    assert ("reference" not in problems(values)) == valid


def test_needs_the_income_statement_or_a_forecast(unconfirmed: Workbook) -> None:
    values, _ = _fill(Suggester(unconfirmed, read_values(MODEL)), sector=RETAIL, has_income=0)
    assert set(problems(values)) == {"has_income"}
    assert problems(values | {"has_forecast": 1}) == {}


def test_documents_come_from_what_is_typed() -> None:
    inputs = example_inputs(Empresa={"C49": None, "C35": 0}, BP={"H8": 100})
    inputs["DFC"] = {}
    inputs["DRE"] = {cell: value for cell, value in inputs["DRE"].items() if cell[0] in "FG"}
    _, suggestions = _fill(Suggester(_book(inputs), read_values(MODEL)))
    found = {key: suggestions[key].value for key in ("has_income", "has_balance", "has_cash_flow", "has_current_year")}
    assert found == {"has_income": 1, "has_balance": 0, "has_cash_flow": 0, "has_current_year": 0}


def test_first_confirmation_logs_every_criterion_and_later_only_the_changes(unconfirmed: Workbook) -> None:
    values, suggestions = _fill(Suggester(unconfirmed, read_values(MODEL)), sector=RETAIL, ebitda=0)
    entries = criteria_entries(None, values, suggestions, "")
    logged = {name: (value, why, source) for name, value, why, source in entries}
    assert logged["Dias do ano"] == ("360", "Sugestão confirmada pelo analista", "padrão do modelo")
    assert logged["IFRS 16"] == ("Pré-IFRS 16", "Sugestão confirmada pelo analista", "padrão do setor")
    assert logged["Alíquota de IR/CSLL de longo prazo"][0] == "34%"
    assert logged["Critério do EBITDA"] == ("Reportado", "PENDENTE", "Ficha de critérios")  # mudou sem motivo
    assert logged["Setor de atuação"] == (RETAIL, "Informado pelo analista", "Ficha de critérios")
    assert logged["Data-base"][0] == "30/09/2026"
    assert "Nome da empresa" not in logged and "Desconto de liquidez" not in logged  # aberta

    changed = criteria_entries(values, values | {"days": 365}, suggestions, "Mesmo critério dos pares")
    assert changed == [("Dias do ano", "365", "Mesmo critério dos pares", "Ficha de critérios")]


def test_confirmed_form_is_written_and_read_back(unconfirmed: Workbook) -> None:
    values, _ = _fill(
        Suggester(unconfirmed, read_values(MODEL)),
        sector=RETAIL, kind=CLOSED, regime="Lucro Presumido", tax_rate=0.2, liquidity_discount=0.15,
    )
    saved = _book(example_inputs(Empresa=to_inputs(values, TODAY)["Empresa"]))
    suggester = Suggester(saved, read_values(MODEL))
    assert suggester.confirmed == TODAY
    again, suggestions = _fill(suggester)
    # Volta tudo o que se aplica à empresa: fechada não tem ticker, com balanço não há prazos médios.
    # O que não se aplica volta ao padrão do modelo.
    applied = {field.key for field in FIELDS if field.applies(values)}
    assert {key: again[key] for key in applied} == {key: values[key] for key in applied}
    assert all(again[field.key] == field.unused for field in FIELDS if field.key not in applied)
    assert suggestions["regime"] == Suggestion("Lucro Presumido", "ficha confirmada em 23/12/2026")


def test_open_company_with_a_typed_discount_does_not_lose_it() -> None:
    book = _book(example_inputs(Empresa={"C41": 0.10, "C49": None}))
    values, _ = _fill(Suggester(book, read_values(MODEL)))
    assert to_inputs(values, TODAY)["Empresa"]["C41"] == 0.10


def test_text_never_becomes_a_formula(unconfirmed: Workbook) -> None:
    values, suggestions = _fill(Suggester(unconfirmed, read_values(MODEL)), sector="=1+1", name="=A1")
    assert to_inputs(values, TODAY)["Empresa"]["C4"] == "A1"
    entries = [(n, "Todos", "—", v, w, s) for n, v, w, s in criteria_entries(None, values, suggestions, "=2")]
    log = write_log(unconfirmed, entries, TODAY)["LogPremissas"]
    assert not any(str(value).startswith("=") for value in log.values())


# ---------- Empresa sem balanço ----------

def _without_balance(**facts: object) -> Suggester:
    inputs = build_inputs_without_balance()
    inputs["Empresa"] |= {"C35": None, "C36": None, "C40": "Lucro Presumido", "C13": 0.2, "C49": None, "C52": None}
    return Suggester(_book(inputs), read_values(MODEL), facts=facts)


def test_cash_and_debt_alone_are_not_a_balance_sheet() -> None:
    values, suggestions = _fill(_without_balance())
    found = {key: suggestions[key].value for key in ("has_balance", "has_cash_flow", "has_cash_book")}
    assert found == {"has_balance": 0, "has_cash_flow": 0, "has_cash_book": 1}
    assert problems(values) == {}  # o giro vem do fluxo de caixa: nada mais a perguntar
    cells = to_inputs(values, TODAY)["Empresa"]
    assert (cells["C35"], cells["C52"], cells["C57"]) == (0, 1, None)


def test_average_terms_are_asked_when_there_is_no_cash_book() -> None:
    suggester = _without_balance()
    values, suggestions = _fill(suggester, has_cash_book=0)
    assert suggestions["receivable_days"] == Suggestion(54, "ano 1 das Premissas, cenário base")
    assert suggestions["other_share"].value == -0.02
    suggester.forecast = dict.fromkeys(suggester.forecast)
    values, _ = _fill(suggester, has_cash_book=0)
    assert set(problems(values)) == {"receivable_days", "inventory_days", "payable_days", "other_share"}
    # Com os saldos digitados na aba BP, os prazos não são pedidos.
    values, _ = _fill(_without_balance(typed_balances=True), has_cash_book=0)
    assert problems(values) == {}


def test_late_balances_become_a_question() -> None:
    values, _ = _fill(_without_balance(payroll_days=117, payroll_owed=9_100, taxes_days=30, taxes_owed=3_000))
    assert (values["payroll_normal_days"], values["taxes_normal_days"]) == (60, 30)
    assert set(problems(values)) == {"payroll_overdue_as"}  # impostos: 30 dias ainda é o prazo normal
    # 9.100 ÷ 117 dias × 60 dias = 4.666,67 no giro; o resto está em atraso
    assert split_by_term(values, "payroll") == pytest.approx((4_666.67, 4_433.33), abs=0.01)
    assert split_by_term(values, "taxes") == pytest.approx((3_000, 0))
    cells = to_inputs(values | {"payroll_overdue_as": 0}, TODAY)["Empresa"]
    assert (cells["C61"], cells["C62"], cells["C67"], cells["C68"]) == (0, None, 60, 30)
    # Quem muda o prazo na ficha muda também a pergunta.
    values, _ = _fill(_without_balance(payroll_days=117, payroll_owed=9_100), payroll_normal_days=120)
    assert problems(values) == {}


def test_losses_are_asked_only_when_the_program_builds_the_cash_flow() -> None:
    inputs = build_inputs_without_cash_flow()
    del inputs["Empresa"]["C49"]

    def fill(**facts: object) -> tuple:
        return _fill(Suggester(_book(inputs), read_values(MODEL), facts=facts), regime="Lucro Real")

    values, suggestions = fill(two_balances=True, has_losses=True)
    assert suggestions["losses_kind"].value == 1 and "padrão do programa" in suggestions["losses_kind"].origin
    assert to_inputs(values, TODAY)["Empresa"]["C69"] == 1
    assert "losses_kind" in problems(values | {"losses_kind": None})
    values, _ = fill(two_balances=True, has_losses=False)
    assert to_inputs(values | {"losses_kind": None}, TODAY)["Empresa"]["C69"] is None
    assert "losses_kind" not in problems(values | {"losses_kind": None})


def test_what_was_supplied_goes_to_the_log() -> None:
    values, suggestions = _fill(_without_balance(), has_current_year=0)
    logged = {name: value for name, value, _, _ in criteria_entries(None, values, suggestions, "")}
    assert logged["Capital de giro do último exercício"] == "Reconstruído: competência (DRE) − caixa, acumulado"
    assert logged["Caixa e dívida na data-base"] == "Informados pelo analista"
    assert logged["LTM"] == "Último exercício completo"
    # Depois, só entra o que mudou.
    changed = criteria_entries(values, values | {"has_cash_book": 0, "typed_balances": True}, suggestions, "x")
    assert [row[:2] for row in changed] == [
        ("Fluxo de caixa disponível", "Não"),
        ("Capital de giro do último exercício", "Saldos digitados pelo analista"),
    ]


def test_facts_come_from_the_recalculated_sheet() -> None:
    recalculated = openpyxl.Workbook()
    sheet = recalculated.create_sheet("FluxoCaixa")
    sheet["H43"], sheet["H67"], sheet["H68"], sheet["H44"] = 117.0, 4_666.67, 4_433.33, 12.0
    recalculated.create_sheet("BP")["G27"] = 188_000  # só um balanço
    recalculated.create_sheet("DRE")["F15"] = -500
    facts = sheet_facts(_book(build_inputs_without_balance()), recalculated)
    assert (facts["payroll_days"], facts["taxes_days"], facts["typed_balances"]) == (117, 12, False)
    assert facts["payroll_owed"] == pytest.approx(9_100) and facts["taxes_owed"] == 0
    assert facts["has_losses"] is True
    assert facts["two_balances"] is False


def test_other_companies_are_asked_only_when_the_cash_book_is_used() -> None:
    inputs = build_inputs_without_balance()
    inputs["Empresa"] |= {"C49": None, "C66": None}
    suggester = Suggester(_book(inputs), read_values(MODEL), facts={"typed_balances": False})
    values, suggestions = _fill(suggester, regime="Lucro Real", tax_rate=0.34)
    assert set(problems(values)) == {"other_companies"}  # sem resposta, a ficha não é confirmada
    answered = values | {"other_companies": 1}
    logged = {name: (value, why) for name, value, why, _ in criteria_entries(None, answered, suggestions, "")}
    question = "A DRE inclui SPEs ou outras empresas que não estão no fluxo de caixa?"
    assert logged[question] == ("Sim", "Informado pelo analista")  # é um fato: não pede justificativa
    assert to_inputs(answered, TODAY)["Empresa"]["C66"] == 1
    # Sem o fluxo de caixa, a pergunta some e a célula fica vazia.
    assert to_inputs(answered | {"has_cash_book": 0}, TODAY)["Empresa"]["C66"] is None


# ---------- Empresa com balanço e sem DFC ----------

def test_cash_flow_built_by_the_program_is_logged_and_marked_in_sources() -> None:
    inputs = build_inputs_without_cash_flow()
    inputs["Empresa"] |= {"C36": None, "C49": None}
    book = _book(inputs)
    values, suggestions = _fill(Suggester(book, read_values(MODEL), facts={"two_balances": True}))
    assert (values["has_balance"], values["has_cash_flow"]) == (1, 0)  # só D&A e arrendamentos não são uma DFC
    logged = {name: value for name, value, _, _ in criteria_entries(None, values, suggestions, "")}
    assert logged["DFC"] == "Montada: dois balanços e a DRE"

    marked = cash_flow_source(book, values, TODAY)["Fontes"]
    assert (marked["B7"], marked["F7"]) == ("DFCIndireta", "Montada pelo programa (método indireto)")
    for address, value in marked.items():
        book["Fontes"][address].value = value
    assert cash_flow_source(book, values, TODAY) == {}  # não repete a linha
    # A empresa mandou a DFC depois: a marca sai.
    erased = cash_flow_source(book, values | {"has_cash_flow": 1}, TODAY)["Fontes"]
    assert set(erased) == set(marked) and set(erased.values()) == {None}


def test_one_balance_sheet_is_not_enough_to_build_the_cash_flow() -> None:
    values, suggestions = _fill(
        Suggester(_book(build_inputs_without_cash_flow()), read_values(MODEL), facts={"two_balances": False})
    )
    assert "DFC" not in {row[0] for row in criteria_entries(None, values, suggestions, "")}
    assert cash_flow_source(MODEL, values, TODAY) == {}


# ---------- Memória ----------

def test_next_form_of_the_same_company_brings_the_last_choices(unconfirmed: Workbook, tmp_path: Path) -> None:
    memory = CriteriaMemory(tmp_path)
    values, _ = _fill(
        Suggester(unconfirmed, read_values(MODEL)),
        name="Padaria São João Ltda.", cnpj="12.345.678/0001-90", sector=RETAIL, ifrs16=1, days=365,
    )
    path = memory.save(values, TODAY)
    assert path == tmp_path / "dados" / "fichas" / "padaria_sao_joao_ltda.json"
    kept = json.loads(path.read_text(encoding="utf-8"))["values"]
    assert not {"reference", "last_year", "has_balance"} & set(kept)  # mudam a cada valuation

    book = _book(example_inputs(Empresa={"C4": "PADARIA SAO JOAO LTDA", "C7": None, "C49": None}))
    _, suggestions = _fill(Suggester(book, read_values(MODEL), recall=memory.load))
    assert suggestions["days"] == Suggestion(365, "última ficha desta empresa, de 23/12/2026")
    assert suggestions["ifrs16"].value == 1  # a escolha anterior vale mais que o padrão do setor
    assert suggestions["reference"].origin != suggestions["days"].origin


def test_same_name_with_another_cnpj_is_another_company(unconfirmed: Workbook, tmp_path: Path) -> None:
    memory = CriteriaMemory(tmp_path)
    values, _ = _fill(Suggester(unconfirmed, read_values(MODEL)), cnpj="12.345.678/0001-90", sector=RETAIL)
    memory.save(values, TODAY)
    assert memory.load("12345678000190", "Outro nome")[1] == TODAY
    assert memory.load("98.765.432/0001-10", values["name"]) is None
    assert memory.load(None, "") is None


def test_confidential_form_stays_in_the_clients_folder(unconfirmed: Workbook, tmp_path: Path) -> None:
    memory = CriteriaMemory(tmp_path)
    values, _ = _fill(Suggester(unconfirmed, read_values(MODEL)), sector=RETAIL)
    memory.save(values, TODAY)
    path = memory.save(values | {"purpose": "Cliente", "confidential": 1}, TODAY)
    assert path == tmp_path / "clientes" / "empresa_ficticia_s_a" / "ficha.json"
    assert list((tmp_path / "dados" / "fichas").iterdir()) == []  # a cópia fora da pasta sai


def test_damaged_file_is_ignored(tmp_path: Path) -> None:
    folder = tmp_path / "dados" / "fichas"
    folder.mkdir(parents=True)
    (folder / "x.json").write_text("{", encoding="utf-8")
    assert CriteriaMemory(tmp_path).load("1", "x") is None
