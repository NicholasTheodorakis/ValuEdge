"""Ficha de critérios: sugestões, origem, pendências, registro e memória."""

import json
from datetime import date
from io import BytesIO
from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook import Workbook

from src.config import MODEL_PATH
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
    to_inputs,
)
from src.ficha.memory import CriteriaMemory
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
    values: Values = {}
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
    assert again == values | {"ticker": None}  # fechada não tem ticker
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
