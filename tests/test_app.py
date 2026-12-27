"""O painel funciona do ponto de vista de quem usa."""

from io import BytesIO
from pathlib import Path

import openpyxl
import pytest
from streamlit.testing.v1 import AppTest

from src.config import MODEL_PATH, ROOT
from src.entrada.example_company import (
    build_inputs,
    build_inputs_without_balance,
    build_inputs_without_cash_flow,
)
from src.entrada.model_file import find_problem
from src.interface.formatting import like_excel, number, percent, thousands_to_text
from src.valuation.results import apply_inputs

TIMEOUT = 120


def _run(data: bytes | None = None) -> AppTest:
    """Abre o painel; com `data`, usa essa planilha no lugar da empresa fictícia."""
    app = AppTest.from_file(str(ROOT / "app.py"), default_timeout=TIMEOUT)
    if data is not None:
        app.session_state["source"], app.session_state["data"] = "example", data
        app.session_state["version"] = 1
    app.run()
    assert not app.exception
    return app


def _metric(app: AppTest, label: str) -> str:
    return next(item.value for item in app.metric if item.label == label)


def _example(**changes: dict) -> bytes:
    inputs = build_inputs()
    for sheet, cells in changes.items():
        inputs.setdefault(sheet, {}).update(cells)
    return apply_inputs(MODEL_PATH.read_bytes(), inputs)


def test_example_company_and_new_assumption() -> None:
    app = _run()
    assert _metric(app, "Valor por ação (DCF)") == "R$ 18,21"

    risk_free = next(item for item in app.number_input if item.label == "Taxa livre de risco (%)")
    risk_free.set_value(12.0)
    next(item for item in app.button if item.label == "Calcular").click().run()
    assert not app.exception
    assert _metric(app, "Valor por ação (DCF)") == "R$ 15,60"
    assert any("15,60" in item.value and "18,21" in item.value for item in app.success)

    saved = openpyxl.load_workbook(BytesIO(app.session_state["data"]))
    assert saved["WACC"]["C6"].value == 0.12
    assert saved["LogPremissas"]["C7"].value == "Taxa livre de risco"
    assert saved["LogPremissas"]["G7"].value == "PENDENTE"


def test_first_year_tax_can_be_changed_and_is_logged() -> None:
    app = _run()
    tax = next(item for item in app.number_input if item.label == "Alíquota no ano 1 (%)")
    tax.set_value(17.0)
    next(item for item in app.button if item.label == "Calcular").click().run()
    assert not app.exception
    saved = openpyxl.load_workbook(BytesIO(app.session_state["data"]))
    assert saved["Empresa"]["C24"].value == 0.17
    assert saved["Empresa"]["C14"].value == 1  # o critério de IFRS 16 não muda junto
    assert saved["LogPremissas"]["C7"].value == "Alíquota no ano 1"


def test_scenario_switch_recalculates() -> None:
    app = _run()
    app.segmented_control(key="scenario").set_value("Otimista").run()
    assert not app.exception
    assert _metric(app, "Valor por ação (DCF)") == "R$ 22,36"


def test_scenario_on_screen_does_not_change_the_delivered_file() -> None:
    app = _run()
    app.segmented_control(key="scenario").set_value("Otimista").run()
    saved = openpyxl.load_workbook(BytesIO(app.session_state["data"]))
    assert saved["Empresa"]["C19"].value == 1  # a ficha manda: cenário base
    assert any("sai no cenário **Base**" in item.value for item in app.sidebar.caption)


def _form(app: AppTest, group: str, label: str):
    """Campo da ficha: a chave muda de versão a cada confirmação."""
    return next(item for item in getattr(app, group) if item.label == label and "ficha_" in str(item.key))


def test_valuation_waits_for_the_confirmed_form() -> None:
    app = _run(_example(Empresa={"C7": None, "C49": None}))
    assert not app.metric
    assert any("confirmar a ficha" in item.value for item in app.markdown)
    assert any("Setor de atuação" in item.value for item in app.warning)
    button = next(item for item in app.button if item.label == "Confirmar ficha")
    assert button.disabled

    _form(app, "selectbox", "Setor de atuação").set_value("Consumo Cíclico › Comércio").run()
    assert _form(app, "segmented_control", "IFRS 16").value == 0  # varejo sugere pré-IFRS 16
    next(item for item in app.button if item.label == "Confirmar ficha").click().run()
    assert not app.exception
    assert _metric(app, "Valor por ação (DCF)")
    assert any("Ficha confirmada. **Valor por ação" in item.value for item in app.success)
    saved = openpyxl.load_workbook(BytesIO(app.session_state["data"]))
    assert saved["Empresa"]["C14"].value == 0 and saved["Empresa"]["C49"].value is not None
    logged = {row[0].value: row[3].value for row in saved["LogPremissas"]["C7:F40"] if row[0].value}
    assert logged["Setor de atuação"] == "Consumo Cíclico › Comércio"
    assert logged["IFRS 16"] == "Pré-IFRS 16"


def test_changing_a_confirmed_criterion_recalculates_and_logs_it() -> None:
    app = _run()
    _form(app, "segmented_control", "Critério do EBITDA").set_value(0).run()
    assert any("Confirme de novo" in item.value for item in app.info)
    assert _metric(app, "EV/EBITDA implícito") == "4,8x"  # nada muda antes de confirmar
    next(item for item in app.text_input if item.label == "Justificativa das suas escolhas").set_value("Teste").run()
    next(item for item in app.button if item.label == "Confirmar ficha").click().run()
    assert not app.exception
    assert _metric(app, "EV/EBITDA implícito") == "5,1x"  # 221.149 ÷ 43.400
    assert any("(antes:" in item.value and "18,21)" in item.value for item in app.success)
    saved = openpyxl.load_workbook(BytesIO(app.session_state["data"]))
    row = [saved["LogPremissas"][f"{column}7"].value for column in "CFGH"]
    assert row == ["Critério do EBITDA", "Reportado", "Teste", "Ficha de critérios"]
    assert saved["LogPremissas"]["C8"].value is None  # só o que mudou


def test_company_without_balance_shows_the_reduced_information_warning() -> None:
    app = _run(apply_inputs(MODEL_PATH.read_bytes(), build_inputs_without_balance()))
    assert not app.exception
    assert "182,1" in _metric(app, "Equity value total (DCF)")  # o mesmo da empresa com balanço
    assert any("Informação reduzida" in item.value and "DRE − caixa" in item.value for item in app.warning)
    assert any("Reconstruído conta a conta" in item.value for item in app.caption)
    view = next(item for item in app.segmented_control if item.label == "Demonstração")
    view.set_value("Reconstrução do giro").run()
    assert not app.exception
    tables = [item.value.set_index("R$ mil") for item in app.dataframe if "R$ mil" in item.value]
    rebuilt = next(table for table in tables if "Capital de giro reconstruído" in table.index)
    assert rebuilt.loc["Capital de giro reconstruído", "2025"] == "21.000"


def test_client_file_is_read_and_shown_without_touching_the_model() -> None:
    book = openpyxl.Workbook()
    for row in (
        ["DRE da Padaria Fictícia"], ["Conta", 2025, "2026E"], ["Receita bruta", 1_200, 1_500], ["Loja", 800, 1_000],
        ["Encomendas", 400, 500], ["Custo dos produtos", -600, -700], ["Lucro bruto", 600, 800],
    ):
        book.active.append(row)
    buffer = BytesIO()
    book.save(buffer)
    app = AppTest.from_file(str(ROOT / "app.py"), default_timeout=120).run()
    app.sidebar.radio[0].set_value("Ler o Excel da empresa (novo)").run()
    assert not app.exception and not app.metric
    app.sidebar.file_uploader[0].upload("dre.xlsx", buffer.getvalue()).run()
    assert not app.exception and not app.metric
    assert any("1 tabela(s) encontrada(s) e 1 ponto(s)" in item.value for item in app.warning)
    assert any("A unidade não está escrita" in item.value for item in app.markdown)
    table = app.dataframe[0].value.set_index("Conta")
    assert table.loc["Receita bruta", ["Tipo", "2026 (proj.)"]].tolist() == ["Total", "1.500"]
    assert table.loc["Lucro bruto", "Tipo"] == "Total" and table.loc["Loja", "Tipo"] == ""


def test_form_shows_how_much_of_the_late_payroll_goes_to_each_side() -> None:
    inputs = build_inputs_without_balance()
    inputs["Empresa"] |= {"C49": None, "C61": None}
    inputs["FluxoCaixa"]["G27"] += 6_000  # 6.000 de salários de 2025 sem pagar
    inputs["BP"] |= {cell: inputs["BP"][cell] + 6_000 for cell in ("G8", "H8")}
    app = _run(apply_inputs(MODEL_PATH.read_bytes(), inputs))
    assert not app.exception and not app.metric
    note = next(item.value for item in app.caption if "Reconstruído conta a conta" in item.value)
    # 9.100 em aberto = 117 dias; 60 dias de 28.000 ÷ 360 = 4.667 ficam no giro
    assert "117 dias" in note and "4.667 mil, no giro" in note and "4.433 mil" in note
    assert any("Salários em atraso" in item.value for item in app.warning)


def test_company_without_cash_flow_shows_the_statement_built_by_the_program() -> None:
    app = _run(apply_inputs(MODEL_PATH.read_bytes(), build_inputs_without_cash_flow()))
    assert not app.exception
    assert "182,1" in _metric(app, "Equity value total (DCF)")
    assert any("DFC montada pelo programa: dois balanços" in item.value for item in app.warning)
    assert any("**DFC montada pelo programa**" in item.value for item in app.caption)
    view = next(item for item in app.segmented_control if item.label == "Demonstração")
    view.set_value("Fluxo de caixa").run()
    assert not app.exception
    tables = [item.value.set_index("R$ mil") for item in app.dataframe if "R$ mil" in item.value]
    built = next(table for table in tables if "Caixa no fim do período" in table.index)
    assert built.loc["Caixa líquido das atividades operacionais", "2025"] == "26.080"
    assert built.loc["Caixa no fim do período", "2025"] == "41.000"


def test_confirming_the_form_marks_the_built_cash_flow_in_sources() -> None:
    inputs = build_inputs_without_cash_flow()
    del inputs["Empresa"]["C49"]  # ficha ainda não confirmada
    app = _run(apply_inputs(MODEL_PATH.read_bytes(), inputs))
    assert not app.metric
    _form(app, "segmented_control", "Regime tributário").set_value("Real").run()
    assert _form(app, "number_input", "Alíquota de IR/CSLL de longo prazo (%)").value == 34
    next(item for item in app.button if item.label == "Confirmar ficha").click().run()
    assert not app.exception
    assert "182,1" in _metric(app, "Equity value total (DCF)")
    saved = openpyxl.load_workbook(BytesIO(app.session_state["data"]))
    assert saved["Fontes"]["B7"].value == "DFCIndireta"
    assert saved["Fontes"]["F7"].value == "Montada pelo programa (método indireto)"
    logged = {row[0].value: row[3].value for row in saved["LogPremissas"]["C7:F40"] if row[0].value}
    assert logged["DFC"] == "Montada: dois balanços e a DRE"


def test_upload_shows_the_attached_company() -> None:
    app = _run()
    app.radio[0].set_value("Anexar planilha").run()
    assert not app.metric  # sem arquivo, nada é mostrado

    data = _example(Empresa={"C4": "Empresa Anexada S.A.", "C19": 3})
    app.file_uploader[0].set_value(("empresa.xlsx", data, "application/octet-stream")).run()
    assert not app.exception
    assert app.header[0].value == "Empresa Anexada S.A."
    assert _metric(app, "Valor por ação (DCF)") == "R$ 11,37"


def test_manual_confirmation_is_written_to_the_file() -> None:
    app = _run()
    app.checkbox[0].check().run()
    assert not app.exception
    saved = openpyxl.load_workbook(BytesIO(app.session_state["data"]))
    assert saved["Checagens"]["D23"].value == 0


def test_error_blocks_the_valuation() -> None:
    app = _run(_example(BP={"G11": 15_000}))
    assert not app.metric
    assert any("bloqueado" in item.value for item in app.error)
    assert any("balanço fecha" in item.value for item in app.markdown)


def test_missing_document_is_shown_without_blocking() -> None:
    # Sem DFC e com um balanço só, não há como montar a DFC.
    older = {cell: None for cell in build_inputs()["BP"] if cell[0] in "CDEF"}
    app = _run(_example(Empresa={"C36": 0}, BP=older))
    assert _metric(app, "Valor por ação (DCF)") == "R$ 18,21"
    checks = next(item.value for item in app.dataframe if "Checagem" in item.value.columns)
    row = checks[checks["Checagem"] == "Caixa final da DFC = caixa do balanço"].iloc[0]
    assert row["Status"] == "➖ Sem dados"
    assert "não tem o documento" in row["O que fazer"]
    # Contam os alertas de informação reduzida e do PL sem os anos anteriores; a checagem sem dados, não.
    assert "Checagens (2)" in [tab.label for tab in app.tabs]
    assert any("Informação reduzida" in item.value for item in app.warning)


def test_closed_company_shows_only_the_total_equity_value() -> None:
    # Ações, preço e 52 semanas ficaram digitados: mesmo assim, não podem aparecer.
    app = _run(_example(Empresa={"C39": 2, "C41": 0.10}))
    assert _metric(app, "Equity value total (DCF)") == "R$ 163,9 mi"  # 182.139 × 0,9
    assert not any("ação" in item.label or item.delta for item in app.metric)
    texts = [item.value for item in (*app.caption, *app.subheader, *app.markdown)]
    assert not any("por ação" in text.lower() or "cotação" in text.lower() for text in texts)

    bridge = next(item.value for item in app.dataframe if "Item" in item.value.columns)
    rows = dict(zip(bridge["Item"], bridge["Valor"]))
    assert rows["Equity antes do desconto"] == "R$ 182,1 mi"
    assert rows["(−) Desconto de liquidez (10,0%)"] == "−R$ 18,2 mi"
    assert rows["Equity Value"] == "R$ 163,9 mi"
    assert not any("ação" in item.lower() or "ações" in item.lower() for item in rows)

    risk_free = next(item for item in app.number_input if item.label == "Taxa livre de risco (%)")
    risk_free.set_value(12.0)
    next(item for item in app.button if item.label == "Calcular").click().run()
    assert not app.exception
    assert any("Equity value total" in item.value and "163,9" in item.value for item in app.success)


def test_blank_model_opens_without_inventing_a_result() -> None:
    app = _run(MODEL_PATH.read_bytes())
    assert not app.metric
    assert any("Faltam premissas" in item.value for item in app.markdown)


def test_accepts_model_and_filled_model() -> None:
    assert find_problem(MODEL_PATH.read_bytes()) is None
    assert find_problem(_example()) is None


def test_refuses_other_files() -> None:
    assert "abrir" in find_problem(b"isto nao e uma planilha")
    other = BytesIO()
    openpyxl.Workbook().save(other)
    assert "formato do modelo" in find_problem(other.getvalue())


def test_refuses_model_with_changed_formula(tmp_path: Path) -> None:
    workbook = openpyxl.load_workbook(MODEL_PATH)
    workbook["DCF"]["C23"] = 999
    workbook.save(tmp_path / "alterado.xlsx")
    assert "DCF!C23" in find_problem((tmp_path / "alterado.xlsx").read_bytes())


@pytest.mark.parametrize(
    ("shown", "expected"),
    [
        (number(1234567.891, 2), "1.234.567,89"),
        (number(-0.04, 1), "0,0"),
        (percent(-0.256), "-25,6%"),
        (thousands_to_text(210_273), "R$ 210,3 mi"),
        (thousands_to_text(-39_770), "−R$ 39,8 mi"),
        (thousands_to_text(2_500_000), "R$ 2,50 bi"),
        (thousands_to_text(3_254), "R$ 3,25 mi"),
        (thousands_to_text(-850), "−R$ 850 mil"),
        (like_excel(54, '0" d";\\(0" d"\\);"-"'), "54 dias"),
        (like_excel(4.52, '0.0"x";\\(0.0"x"\\);"-"'), "4,5x"),
        (like_excel(None, "General"), ""),
    ],
)
def test_brazilian_formatting(shown: str, expected: str) -> None:
    assert shown == expected
