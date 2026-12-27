"""Painel do Valuedge. Para abrir: dois cliques em Abrir_Valuedge.bat."""

import re
from datetime import date
from functools import partial
from io import BytesIO

import openpyxl
import pandas as pd
import requests
import streamlit as st
from openpyxl.workbook import Workbook

from src.checagens.checks import MANUAL_CHECKS, NO_DATA, Check
from src.config import MODEL_PATH
from src.entrada.client_excel import Table, UnreadableFile, read_client_file
from src.entrada.example_company import build_inputs
from src.entrada.model_file import find_problem
from src.entrada.public_company import COMPANIES, LAST_YEAR, fill, latest_quarter, open_items
from src.excel.writer import Inputs
from src.ficha.fields import (
    Suggester,
    Values,
    confirmed_on,
    criteria_entries,
    read_values,
    sheet_facts,
    to_inputs,
)
from src.ficha.memory import CriteriaMemory
from src.ficha.sources import cash_flow_source
from src.interface import client_reading, criteria_form, football_field, statements
from src.interface.formatting import markdown, number, per_share, percent, shown_value, thousands_to_text
from src.valuation.assumptions import (
    DRIVERS,
    SCENARIOS,
    TAX_ITEMS,
    TERMINAL_ITEMS,
    WACC_ITEMS,
    YEAR_COLUMNS,
    Single,
    find_changes,
    from_display,
    log_entries,
    to_display,
    write_log,
)
from src.valuation.results import (
    Results,
    Valuation,
    apply_inputs,
    is_closed,
    read_results,
    recalculated_workbook,
)

EXAMPLE, PUBLIC, UPLOAD = "Empresa fictícia (exemplo)", "Companhia aberta (CVM)", "Anexar planilha"
CLIENT = "Ler o Excel da empresa (novo)"
STATUS_LABELS = {
    "OK": "✅ OK",
    "ALERTA": "⚠️ Alerta",
    "ERRO": "⛔ Erro",
    "PENDENTE": "🕓 Pendente",
    NO_DATA: "➖ Sem dados",
}
FORM_CHECK = 22  # ficha de critérios completa e confirmada
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

state = st.session_state


# ---------- Dados ----------

@st.cache_data(show_spinner=False)
def example_file() -> bytes:
    return apply_inputs(MODEL_PATH.read_bytes(), build_inputs())


@st.cache_data(show_spinner="Lendo os dados da CVM…", max_entries=5)
def public_file(name: str) -> bytes:
    company = COMPANIES[name]
    filled = fill(company, LAST_YEAR, latest_quarter(company), date.today())
    return apply_inputs(MODEL_PATH.read_bytes(), filled.inputs)


@st.cache_data(show_spinner=False, max_entries=5)
def upload_problem(data: bytes) -> str | None:
    return find_problem(data)


@st.cache_data(show_spinner="Lendo o arquivo da empresa…", max_entries=3)
def client_tables(data: bytes, name: str, today: date) -> list[Table]:
    return read_client_file(data, name, today)


@st.cache_resource(show_spinner="Calculando…", max_entries=10)
def calculated(data: bytes, scenario: int) -> Workbook:
    """Cópia de leitura no cenário que está na tela; a planilha entregue não muda."""
    return recalculated_workbook(apply_inputs(data, {"Empresa": {"C19": scenario}}))


@st.cache_resource(show_spinner=False, max_entries=10)
def with_formulas(data: bytes) -> Workbook:
    return openpyxl.load_workbook(BytesIO(data))


@st.cache_resource(show_spinner=False)
def model_defaults() -> Values:
    return read_values(openpyxl.load_workbook(MODEL_PATH))


def use_file(source: str, data: bytes) -> None:
    """Começa a trabalhar numa planilha nova, descartando a anterior."""
    if state.get("source") != source:
        state.source, state.data = source, data
        state.version = state.get("version", 0) + 1
        for key in ("scenario", *(f"manual_{number}" for number in MANUAL_CHECKS)):
            state.pop(key, None)


def save(inputs: Inputs) -> None:
    state.data = apply_inputs(state.data, inputs)


# ---------- Barra lateral ----------

def sidebar() -> bool:
    """Escolha da planilha. Devolve False enquanto não houver nada para mostrar."""
    with st.sidebar:
        st.title("Valuedge")
        st.caption("Copiloto do analista de Investment Banking")
        state.client_file = None
        choice = st.radio("Com qual empresa trabalhar?", [EXAMPLE, PUBLIC, UPLOAD, CLIENT])
        ready = True
        if choice == EXAMPLE:
            use_file("example", example_file())
        elif choice == PUBLIC:
            name = st.selectbox("Companhia", list(COMPANIES))
            try:
                use_file(f"cvm:{name}", public_file(name))
            except (requests.RequestException, ValueError, KeyError) as error:
                st.error(f"Não consegui ler os dados da CVM. {error}")
                ready = False
        elif choice == CLIENT:
            ready = False  # a leitura ainda não vira modelo: falta o de-para das contas
            state.client_file = st.file_uploader("Arquivo que a empresa enviou (.xlsx ou .csv)", type=["xlsx", "csv"])
        else:
            file = st.file_uploader("Planilha no formato do modelo (.xlsx)", type="xlsx")
            ready = file is not None
            if file is not None:
                data = file.getvalue()
                if problem := upload_problem(data):
                    st.error(problem)
                    ready = False
                else:
                    use_file(file.file_id, data)
        st.download_button(
            "Baixar modelo em branco", MODEL_PATH.read_bytes(), MODEL_PATH.name, XLSX, width="stretch"
        )
        st.divider()
        st.caption(
            "Os dados ficam só neste computador. Empresa real de cliente: marque a finalidade "
            "**Cliente** na ficha de critérios."
        )
        st.caption("**Este programa não faz recomendação de investimento.**")
    return ready


# ---------- Resultado ----------

def header(book: Workbook, results: Results) -> None:
    company, info = st.columns([3, 2], vertical_alignment="bottom")
    sheet = book["Empresa"]
    reference = sheet["C11"].value
    company.header(str(sheet["C4"].value or "Empresa sem nome"), anchor=False)
    details = ["Empresa fechada" if is_closed(book) else str(sheet["C5"].value or "")]
    if sheet["C46"].value == 1:
        details.append("confidencial")
    if sheet["C64"].value == "Reduzida":
        details.append("informação reduzida")
    if hasattr(reference, "strftime"):
        details.append(f"data-base {reference:%d/%m/%Y}")
    company.caption(" · ".join(item for item in details if item))
    info.segmented_control("Cenário na tela", SCENARIOS, key="scenario", required=True)


# ---------- Ficha de critérios ----------

def criteria_tab(book: Workbook, inputs_book: Workbook, results: Results, just_confirmed: bool) -> None:
    memory, recalled = CriteriaMemory(), {}

    def recall(cnpj: str | None, name: str | None) -> tuple[Values, date] | None:
        if (cnpj, name) not in recalled:
            recalled[cnpj, name] = memory.load(cnpj, name)
        return recalled[cnpj, name]

    from_cvm = str(state.source).startswith("cvm:")
    facts = sheet_facts(inputs_book, book)
    suggester = Suggester(inputs_book, model_defaults(), from_cvm, recall, facts)
    answer = partial(show_confirmed, results) if just_confirmed else None
    submission = criteria_form.render(suggester, state.version, answer)
    if submission is None:
        return
    today = date.today()
    before = suggester.stored if suggester.confirmed else None
    entries = [
        (name, "Todos", "—", value, reason, origin)
        for name, value, reason, origin in criteria_entries(
            before, submission.values, submission.suggestions, submission.reason
        )
    ]
    try:
        save(
            to_inputs(submission.values, today)
            | write_log(inputs_book, entries, today)
            | cash_flow_source(inputs_book, submission.values, today)
        )
    except ValueError as error:
        st.error(str(error))
        return
    if state.source != "example":  # a empresa fictícia abre sempre igual
        memory.save(submission.values, today)
    state.version += 1
    state.previous = results.valuation
    state.criteria_confirmed = True
    st.rerun()


def show_confirmed(results: Results) -> None:
    """Resposta ao clique em Confirmar: o novo resultado ou o que ainda falta."""
    if results.valuation is None:
        st.success("Ficha confirmada.", icon="✅")
        blocked(results)
    else:
        show_effect(results, "Ficha confirmada. ")


def blocked(results: Results) -> None:
    st.error("**Valuation bloqueado.** Corrija os itens abaixo para ver o resultado.", icon="⛔")
    for reason in results.blocked_by:
        st.markdown(f"- {markdown(reason)}")


def result_tab(book: Workbook, results: Results) -> None:
    if results.valuation is None:
        blocked(results)
        return
    valuation = results.valuation
    alerts = sum(check.status == "ALERTA" for check in results.checks)
    pending = sum(check.status == "PENDENTE" for check in results.checks)
    if alerts or pending:
        st.info(
            f"Resultado preliminar: {alerts} alerta(s) e {pending} confirmação(ões) pendente(s) "
            "na aba Checagens.",
            icon="🕓",
        )
    reduced_information(book)
    headline(book, valuation)
    unit = "equity value total" if valuation.closed else "valor por ação"

    chart_column, bridge_column = st.columns([2, 1], gap="medium")
    with chart_column:
        st.subheader("Football field", anchor=False)
        st.caption(f"Faixa de {unit} em cada método")
        st.altair_chart(football_field.chart(valuation), width="stretch")
        with st.expander("Ver em tabela"):
            st.dataframe(football_field.table(valuation), hide_index=True, width="stretch")
    with bridge_column:
        st.subheader(f"Do EV ao {unit}", anchor=False)
        st.caption("DCF no cenário ativo")
        st.dataframe(bridge(book, valuation), hide_index=True, width="stretch")

    st.subheader("Sensibilidade", anchor=False)
    st.caption(f"{unit.capitalize()} conforme o WACC e o crescimento na perpetuidade (g)")
    st.dataframe(statements.sensitivity(book, valuation.closed), hide_index=True, width="stretch")


def reduced_information(book: Workbook) -> None:
    """Aviso obrigatório quando faltou documento, com a lista do que foi suprido."""
    sheet = book["Empresa"]
    if sheet["C64"].value == "Reduzida":
        st.warning(f"**Informação reduzida.** {str(sheet['D64'].value).strip()}", icon="⚠️")


def headline(book: Workbook, valuation: Valuation) -> None:
    delta = None
    if valuation.upside is not None and valuation.price:
        delta = markdown(f"{percent(valuation.upside)} vs. {per_share(valuation.price)}")
    # Na empresa fechada, o equity value já é o número principal.
    columns = iter(st.columns(4 if valuation.closed else 5))
    next(columns).metric(
        "Equity value total (DCF)" if valuation.closed else "Valor por ação (DCF)",
        shown_value(valuation.shown_value, valuation.closed),
        delta,
        border=True,
    )
    ev, equity = valuation.enterprise_value / 1_000, valuation.equity_value / 1_000
    next(columns).metric(markdown("EV (R$ milhões)"), number(ev, 1), border=True)
    if not valuation.closed:
        next(columns).metric(markdown("Equity (R$ milhões)"), number(equity, 1), border=True)
    multiple = valuation.implied_multiple
    next(columns).metric(
        "EV/EBITDA implícito",
        f"{number(multiple, 1)}x" if multiple is not None else "n.d.",
        border=True,
        help=f"Enterprise Value do DCF dividido pelo EBITDA {ebitda_basis(book)}.",
    )
    next(columns).metric("WACC", percent(valuation.wacc), border=True)


def ebitda_basis(book: Workbook) -> str:
    """'ajustado LTM' ou, conforme a ficha, 'reportado de 2025'."""
    sheet = book["Empresa"]
    criterion = "reportado" if sheet["C47"].value == 0 else "ajustado"
    return f"{criterion} de {sheet['C10'].value}" if sheet["C48"].value == 0 else f"{criterion} LTM"


def bridge(book: Workbook, valuation: Valuation) -> pd.DataFrame:
    rows = [
        ("Enterprise Value", thousands_to_text(valuation.enterprise_value)),
        ("(−) Dívida líquida", thousands_to_text(-valuation.net_debt)),
        ("(−) Não controladores", thousands_to_text(-valuation.minorities)),
        ("(+) Coligadas", thousands_to_text(valuation.associates)),
    ]
    if valuation.other_adjustments:
        rows.append(("(±) Outros ajustes", thousands_to_text(valuation.other_adjustments)))
    if valuation.liquidity_discount:
        discount = valuation.equity_value - valuation.equity_before_discount
        rows += [
            ("Equity antes do desconto", thousands_to_text(valuation.equity_before_discount)),
            (f"(−) Desconto de liquidez ({percent(valuation.liquidity_discount)})", thousands_to_text(discount)),
        ]
    rows.append(("Equity Value", thousands_to_text(valuation.equity_value)))
    if not valuation.closed:
        shares = book["Empresa"]["C16"].value / 1_000
        rows += [
            ("Ações (milhões)", number(shares, 1)),
            ("Valor por ação", per_share(valuation.shown_value)),
        ]
    return pd.DataFrame(rows, columns=["Item", "Valor"])


# ---------- Premissas ----------

def assumptions_tab(book: Workbook, inputs_book: Workbook, results: Results) -> None:
    st.caption(
        "Mude os valores e clique em **Calcular**. Cada mudança fica registrada na aba "
        "LogPremissas da planilha, com a sua justificativa."
    )
    with st.form(f"assumptions_{state.version}", border=False, enter_to_submit=False):
        wanted: Inputs = {"Premissas": {}}
        for offset, tab in enumerate(st.tabs([f"Cenário {name.lower()}" for name in SCENARIOS])):
            with tab:
                wanted["Premissas"] |= scenario_editor(book, inputs_book, offset)

        wacc_column, terminal_column = st.columns(2, gap="large")
        with wacc_column:
            st.subheader("WACC", anchor=False)
            single_inputs(inputs_book, WACC_ITEMS, wanted)
            st.subheader("Imposto", anchor=False)
            long_term = inputs_book["Empresa"]["C13"].value
            target = percent(long_term) if isinstance(long_term, (int, float)) else "a preencher"
            st.caption(
                f"Sobe em linha reta do ano 1 até a alíquota de longo prazo no ano 5 ({target}, na "
                "ficha de critérios). Vazia = a de longo prazo em todos os anos."
            )
            single_inputs(inputs_book, TAX_ITEMS, wanted)
        with terminal_column:
            st.subheader("Valor terminal", anchor=False)
            single_inputs(inputs_book, TERMINAL_ITEMS, wanted)
            methods = ("Gordon (perpetuidade)", "Múltiplo de saída", "Média dos dois")
            current = int(inputs_book["DCF"]["C7"].value or 1) - 1
            method = st.selectbox("Método", methods, index=current)
            wanted["DCF"]["C7"] = methods.index(method) + 1

        st.subheader("Por que você mudou?", anchor=False)
        reason = st.text_input("Justificativa", placeholder="Ex.: crescimento em linha com o setor")
        reference = st.text_input("Fonte", placeholder="Ex.: Focus (BCB), relatório do setor")
        submitted = st.form_submit_button("Calcular", type="primary")

    if submitted:
        changes = find_changes(inputs_book, wanted)
        if not changes:
            st.info("Nenhuma premissa mudou.")
            return
        try:
            save(changes | log_entries(inputs_book, changes, reason, reference, date.today()))
        except ValueError as error:
            st.error(str(error))
            return
        state.version += 1
        state.previous = results.valuation
        state.just_calculated = True
        st.rerun()
    if state.pop("just_calculated", False):
        show_effect(results)


def show_effect(results: Results, prefix: str = "") -> None:
    """Mostra o que a mudança fez com o resultado."""
    if results.valuation is None:
        blocked(results)
        return
    closed = results.valuation.closed
    name = "Equity value total" if closed else "Valor por ação"
    text = f"{prefix}**{name}: {shown_value(results.valuation.shown_value, closed)}**"
    # Valor por ação e equity value total não se comparam: só mostra o anterior do mesmo tipo.
    if state.previous is not None and state.previous.closed == closed:
        text += f" (antes: {shown_value(state.previous.shown_value, closed)})"
    st.success(markdown(f"{text}. Detalhes na aba Resultado."), icon="✅")


def scenario_editor(book: Workbook, inputs_book: Workbook, offset: int) -> dict:
    """Tabela editável de um cenário. Devolve {célula: valor} como a planilha espera."""
    history, sheet = book["Premissas"], inputs_book["Premissas"]
    years = [str(history[f"{column}5"].value) for column in YEAR_COLUMNS]
    rows = []
    for driver in DRIVERS:
        past = [to_display(history[f"{c}{driver.row - 1}"].value, driver.percent) for c in "CD"]
        future = [
            to_display(sheet[f"{column}{driver.row + offset}"].value, driver.percent)
            for column in YEAR_COLUMNS
        ]
        label = driver.label
        if inputs_book["Empresa"]["C47"].value == 0:
            label = label.replace("ajustada", "reportada")
        rows.append([label, *past, *future])
    average_years = sheet["C4"].value or "histórica:"
    past_names = [f"Média {average_years} {'ano' if average_years == 1 else 'anos'}", "Último ano"]
    numeric = {
        name: st.column_config.NumberColumn(name, format="localized", step=0.01)
        for name in past_names + years
    }
    edited = st.data_editor(
        pd.DataFrame(rows, columns=["Premissa", *past_names, *years]).astype(
            {name: "float64" for name in past_names + years}
        ),
        key=f"editor_{state.version}_{offset}",
        hide_index=True,
        width="stretch",
        disabled=["Premissa", *past_names],
        column_config={"Premissa": st.column_config.TextColumn(width=280), **numeric},
    )
    return {
        f"{column}{driver.row + offset}": from_display(edited.iloc[index][year], driver.percent)
        for index, driver in enumerate(DRIVERS)
        for column, year in zip(YEAR_COLUMNS, years)
    }


def single_inputs(inputs_book: Workbook, items: tuple[Single, ...], wanted: Inputs) -> None:
    columns = st.columns(2)
    for index, item in enumerate(items):
        value = columns[index % 2].number_input(
            item.name,
            value=to_display(inputs_book[item.sheet][item.cell].value, item.percent),
            step=0.1,
            format="%.2f",
            key=f"{item.sheet}_{item.cell}_{state.version}",
        )
        wanted.setdefault(item.sheet, {})[item.cell] = from_display(value, item.percent)


# ---------- Demonstrações e checagens ----------

def statements_tab(book: Workbook, inputs_book: Workbook) -> None:
    sheets = statements.available(book)
    choice = st.segmented_control(
        "Demonstração", list(sheets), default="DRE", required=True, label_visibility="collapsed"
    )
    hide_empty = st.toggle("Esconder linhas sem valor", value=True)
    data = statements.statement(book, inputs_book, sheets[choice], hide_empty)
    # Largura fixa: numa coluna estreita, o começo de um número grande some.
    config = {
        name: st.column_config.TextColumn(alignment="right", width=115) for name in data.columns[1:]
    }
    config["R$ mil"] = st.column_config.TextColumn(width=330)
    st.dataframe(
        data, hide_index=True, width="stretch", height=35 * (len(data) + 1) + 3, column_config=config
    )


def confirm(number: int) -> None:
    value = 0 if state[f"manual_{number}"] else None
    save({"Checagens": {MANUAL_CHECKS[number]: value}})


def action_text(check: Check) -> str:
    if check.status == "OK":
        return ""
    if check.status == NO_DATA:
        return "Não se aplica: a empresa não tem o documento."
    if check.number == FORM_CHECK:
        return "Preencha e confirme na aba Ficha de critérios."
    if check.number in MANUAL_CHECKS:
        return "Marque abaixo depois de conferir."
    return check.action


def checks_tab(results: Results, inputs_book: Workbook) -> None:
    table = pd.DataFrame(
        {
            "Checagem": [check.name for check in results.checks],
            "Status": [STATUS_LABELS.get(check.status, f"⛔ {check.status}") for check in results.checks],
            "O que fazer": [
                action_text(check) for check in results.checks
            ],
        }
    )
    st.dataframe(table, hide_index=True, width="stretch", height=35 * (len(table) + 1) + 3)
    st.subheader("Confirmações do analista", anchor=False)
    st.caption("O programa não consegue conferir estes dois itens por você.")
    labels = {
        16: "Os comparáveis usam o mesmo critério de IFRS 16 da empresa avaliada.",
        17: "Todos os números digitados têm a fonte registrada na aba Fontes.",
    }
    for number, label in labels.items():
        key = f"manual_{number}"
        if key not in state:
            state[key] = inputs_book["Checagens"][MANUAL_CHECKS[number]].value == 0
        st.checkbox(label, key=key, on_change=confirm, args=(number,))

    pending, review = open_items(inputs_book)
    if pending:
        st.subheader("Dados pendentes", anchor=False)
        st.caption("O programa não encontrou estes dados e não os inventou. Preencha na planilha.")
        st.markdown("\n".join(f"- {markdown(item)}" for item in pending))
    if review:
        st.subheader("Classificações para revisar", anchor=False)
        st.markdown("\n".join(f"- {markdown(item)}" for item in review))


# ---------- Excel da empresa ----------

def client_page(file: BytesIO) -> None:
    """Só a leitura: o arquivo da empresa ainda não vira modelo."""
    try:
        client_reading.render(client_tables(file.getvalue(), file.name, date.today()))
    except UnreadableFile as error:
        st.error(str(error))


# ---------- Página ----------

def main() -> None:
    st.set_page_config(page_title="Valuedge", page_icon="📊", layout="wide")
    if not sidebar():
        if state.client_file is not None:
            client_page(state.client_file)
            return
        st.header("Anexe uma planilha para começar", anchor=False)
        st.markdown(
            "1. Baixe o **modelo em branco** na barra ao lado.\n"
            "2. Preencha as células azuis no Excel e salve.\n"
            "3. Anexe o arquivo na barra ao lado.\n\n"
            "Para ver o que o programa entende de um arquivo que a empresa enviou, em qualquer formato, escolha "
            "**Ler o Excel da empresa**.\n\n"
            "Para conhecer o painel antes, escolha a **empresa fictícia**."
        )
        return
    inputs_book = with_formulas(state.data)
    delivered = int(inputs_book["Empresa"]["C19"].value or 1)
    if "scenario" not in state:
        state.scenario = SCENARIOS[delivered - 1]
    try:
        book = calculated(state.data, SCENARIOS.index(state.scenario) + 1)
    except (RuntimeError, OSError) as error:
        st.error(f"Não consegui calcular a planilha. {error}")
        return
    results = read_results(book)
    header(book, results)

    problems = sum(check.status not in ("OK", "PENDENTE", NO_DATA) for check in results.checks)
    names = [
        "Ficha de critérios", "Resultado", "Premissas", "Demonstrações",
        f"Checagens ({problems})" if problems else "Checagens",
    ]
    confirmed = confirmed_on(inputs_book) is not None
    criteria, result, assumptions, data, checks = st.tabs(names, default=names[1 if confirmed else 0])
    with criteria:
        criteria_tab(book, inputs_book, results, state.pop("criteria_confirmed", False))
    with result:
        result_tab(book, results)
    with assumptions:
        assumptions_tab(book, inputs_book, results)
    with data:
        statements_tab(book, inputs_book)
    with checks:
        checks_tab(results, inputs_book)

    name = re.sub(r"[^\w-]+", "_", str(book["Empresa"]["C4"].value or "Empresa")).strip("_")
    st.sidebar.download_button(
        "Baixar planilha com o resultado",
        state.data,
        f"Valuedge_{name}.xlsx",
        XLSX,
        type="primary",
        width="stretch",
    )
    if SCENARIOS.index(state.scenario) + 1 != delivered:
        st.sidebar.caption(
            f"A planilha sai no cenário **{SCENARIOS[delivered - 1]}**, o da ficha de critérios. "
            f"Na tela, você está vendo o {state.scenario.lower()}."
        )


main()
