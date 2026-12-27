"""Tela da ficha de critérios: cada campo com a sugestão, a origem dela e o que falta."""

from collections.abc import Callable
from dataclasses import dataclass

import streamlit as st

from src.excel.writer import CellValue
from src.ficha.fields import (
    COMPANY_FIELDS,
    CRITERIA_FIELDS,
    DOCUMENT_FIELDS,
    EMPTY,
    FIELDS,
    LOSSES,
    WORKING_CAPITAL_FIELDS,
    Field,
    Suggester,
    Suggestion,
    Values,
    builds_cash_flow,
    is_overdue,
    needs_reason,
    problems,
    sectors,
    split_by_term,
)
from src.interface.formatting import markdown

COLUMNS = 3
DOCUMENTS_KEY = "documents"
# O nome inteiro não cabe na coluna; na planilha e na LogPremissas ele vai completo.
SHORT_NAMES = {"Lucro Real": "Real", "Lucro Presumido": "Presumido", "Simples Nacional": "Simples"}


@dataclass(frozen=True)
class Submission:
    """O que o analista confirmou."""

    values: Values
    suggestions: dict[str, Suggestion]
    reason: str


def _key(name: str, version: int) -> str:
    return f"ficha_{version}_{name}"


def _to_widget(field: Field, value: CellValue) -> object:
    if field.percent and isinstance(value, (int, float)):
        return round(value * 100, 6)
    if field.options is None and not (field.percent or field.days) and field.key not in ("last_year", "reference", "sector"):
        return value or ""  # caixa de texto
    return value


def _from_widget(field: Field, value: object) -> CellValue:
    if isinstance(value, str):
        return value.strip() or None
    if field.percent and value is not None:
        return round(value / 100, 8)
    return value


def _seed(suggester: Suggester, version: int) -> tuple[Values, dict[str, Suggestion]]:
    """Lê o que está na tela. Campo ainda não tocado acompanha a sugestão, que pode ter mudado."""
    state = st.session_state
    values: Values = dict(suggester.facts)
    suggestions: dict[str, Suggestion] = {}

    def settle(key: str, suggested: object) -> object:
        """Troca o valor da tela se ele ainda for a sugestão anterior."""
        last = f"{key}_sugestao"
        if key not in state or state[key] == state.get(last):
            state[key] = suggested
        state[last] = suggested
        return state[key]

    for field in FIELDS:
        suggestions[field.key] = suggestion = suggester.suggest(field, values)
        if field in DOCUMENT_FIELDS:
            continue
        shown = settle(_key(field.key, version), _to_widget(field, suggestion.value))
        values[field.key] = _from_widget(field, shown)
        if field.key == "confidential" and values.get("purpose") == "Cliente":
            values[field.key] = state[_key(field.key, version)] = 1
        if field is COMPANY_FIELDS[-1]:  # os documentos dividem um campo só na tela
            offered = [item.label for item in DOCUMENT_FIELDS if suggester.suggest(item, values).value == 1]
            chosen = settle(_key(DOCUMENTS_KEY, version), offered)
            values |= {item.key: int(item.label in chosen) for item in DOCUMENT_FIELDS}
    return values, suggestions


def _widget(field: Field, version: int, values: Values) -> None:
    key = _key(field.key, version)
    if field.key == "sector":
        current = values.get("sector")
        options = list(sectors())
        st.selectbox(
            field.label,
            options if current is None or current in options else [current, *options],
            key=key,
            placeholder="Escolha",
            help="Lista editável em config/setores.csv, que abre no Excel.",
        )
    elif field.options:
        st.segmented_control(
            field.label,
            list(field.options),
            key=key,
            format_func=lambda value: SHORT_NAMES.get(value, field.options.get(value, str(value))),
            help=field.help,
            disabled=field.key == "confidential" and values.get("purpose") == "Cliente",
        )
    elif field.key == "reference":
        st.date_input(field.label, key=key, format="DD/MM/YYYY", help=field.help)
    elif field.key == "last_year":
        st.number_input(field.label, key=key, step=1, format="%d", min_value=1990, max_value=2100)
    elif field.percent:
        st.number_input(
            f"{field.label} (%)", key=key, step=0.5, format="%.2f", help=field.help,
            min_value=-99.0 if field.can_be_negative else 0.0, max_value=99.0,
        )
    elif field.days:
        st.number_input(field.label, key=key, step=1.0, format="%.0f", min_value=0.0, help=field.help)
    else:
        st.text_input(field.label, key=key, help=field.help)


def _note(shown: str, suggested: str, origin: str, problem: str | None, confirmed: bool) -> str:
    """Linha embaixo do campo: o que falta, o que mudou ou de onde veio a sugestão."""
    if problem:
        return f":red[{problem}]"
    if shown != suggested and suggested == EMPTY:
        return "Informado por você."
    if shown != suggested:
        before = "Estava" if confirmed else "Você mudou. A sugestão era"
        return markdown(f"{before}: {suggested}" + ("" if confirmed else f" ({origin})"))
    return "" if confirmed else markdown(f"Sugestão: {origin}")


def _grid(
    fields: tuple[Field, ...],
    version: int,
    values: Values,
    suggestions: dict[str, Suggestion],
    missing: dict[str, str],
    confirmed: bool,
) -> None:
    shown = [field for field in fields if field.applies(values)]
    for start in range(0, len(shown), COLUMNS):
        for column, field in zip(st.columns(COLUMNS, gap="medium"), shown[start : start + COLUMNS]):
            with column:
                _widget(field, version, values)
                suggestion = suggestions[field.key]
                same_empty = values[field.key] in (None, "") and suggestion.value in (None, "")
                note = (
                    "" if same_empty and not field.required
                    else _note(
                        field.text(values[field.key]), field.text(suggestion.value),
                        suggestion.origin, missing.get(field.key), confirmed,
                    )
                )
                st.caption(note or " ")


def _documents(
    version: int, values: Values, suggestions: dict[str, Suggestion], missing: dict[str, str], confirmed: bool
) -> None:
    st.pills(
        "O que a empresa entregou",
        [field.label for field in DOCUMENT_FIELDS],
        selection_mode="multi",
        key=_key(DOCUMENTS_KEY, version),
        help="A checagem que depende de um documento ausente fica SEM DADOS, em vez de ERRO.",
    )
    suggested = [field.label for field in DOCUMENT_FIELDS if suggestions[field.key].value == 1]
    chosen = [field.label for field in DOCUMENT_FIELDS if values[field.key] == 1]
    note = _note(
        ", ".join(chosen) or "nenhum", ", ".join(suggested) or "nenhum",
        f"o que há na {suggestions['has_income'].origin}", missing.get("has_income"), confirmed,
    )
    st.caption(note or " ")
    if values["has_balance"] == 1 and values["has_cash_flow"] == 0:
        st.caption(
            "**DFC montada pelo programa**, com dois balanços e a DRE. Digite na aba DFC a D&A (linha 9). Se houver "
            "aluguéis no IFRS 16, digite também o pagamento de arrendamentos (aba DFC, linha 37) e a depreciação de "
            "direito de uso (aba DRE, linha 35)."
            if builds_cash_flow(values)
            else "Sem DFC e sem dois balanços seguidos, o programa não consegue montar a DFC."
        )


def _working_capital_note(values: Values) -> str:
    """De onde sai o giro e, se houver atraso, quantos dias estão em aberto."""
    if values["has_cash_book"] == 1:
        text = (
            "Reconstruído conta a conta: DRE − caixa, na aba FluxoCaixa. "
            "A conta aparece em Demonstrações, em Reconstrução do giro."
        )
        for name, label in (("payroll", "Salários"), ("taxes", "Impostos")):
            if is_overdue(values, name):
                normal, late = (f"{part:,.0f}".replace(",", ".") for part in split_by_term(values, name))
                text += (
                    f" **{label} a pagar: {values[f'{name}_days']:.0f} dias de despesa em aberto.** "
                    f"Até {values[f'{name}_normal_days'] or 0:.0f} dias: {normal} mil, no giro. "
                    f"Acima disso: {late} mil, giro ou dívida conforme a sua escolha."
                )
        if values.get("other_companies") == 1:
            text += (
                " **SPEs e outras empresas:** digite na aba FluxoCaixa o resultado delas (linha 17) e o IR/CSLL "
                "delas (linha 22). Os dois ficam fora do giro."
            )
        return text
    if values.get("typed_balances"):
        return "Usa os saldos digitados na aba BP (contas a receber, estoques e fornecedores)."
    return "Sem fluxo de caixa, o saldo é calculado por prazos médios. Se houver fluxo de caixa, marque acima."


def render(
    suggester: Suggester, version: int, show_answer: Callable[[], None] | None = None
) -> Submission | None:
    """Desenha a ficha. Devolve o que foi confirmado, no clique do botão.

    `show_answer` mostra o efeito da última confirmação, logo acima do botão.
    """
    values, suggestions = _seed(suggester, version)
    missing = problems(values)
    confirmed = suggester.confirmed is not None
    changed = [
        field for field in FIELDS
        if field.applies(values) and values.get(field.key) != suggestions[field.key].value
        and not (values.get(field.key) in (None, "") and suggestions[field.key].value in (None, ""))
    ]
    if missing:
        names = [field.label for field in FIELDS if field.key in missing]
        st.warning(
            f"**Ficha pendente: {len(missing)} campo(s) para preencher ou corrigir.** {', '.join(names)}.",
            icon="🕓",
        )
    elif confirmed and changed:
        st.info("Você mudou a ficha. Confirme de novo para recalcular.", icon="✏️")
    elif confirmed:
        st.success(
            f"Ficha confirmada em {suggester.confirmed:%d/%m/%Y}. Para mudar um critério, altere o "
            "campo e confirme de novo.",
            icon="✅",
        )
    else:
        st.info("Confira as sugestões, mude o que precisar e confirme. O valuation só roda depois disso.", icon="📋")

    st.subheader("Empresa", anchor=False)
    _grid(COMPANY_FIELDS, version, values, suggestions, missing, confirmed)
    st.subheader("Documentos disponíveis", anchor=False)
    _documents(version, values, suggestions, missing, confirmed)
    if LOSSES.applies(values):
        _grid((LOSSES,), version, values, suggestions, missing, confirmed)
    if values["has_balance"] == 0:
        st.subheader("Capital de giro sem balanço", anchor=False)
        st.caption(_working_capital_note(values))
        _grid(WORKING_CAPITAL_FIELDS, version, values, suggestions, missing, confirmed)
    st.subheader("Critérios", anchor=False)
    _grid(CRITERIA_FIELDS, version, values, suggestions, missing, confirmed)

    reason = ""
    if any(needs_reason(field, suggestions[field.key]) for field in changed):
        reason = st.text_input(
            "Justificativa das suas escolhas",
            key=_key("reason", version),
            placeholder="Ex.: imposto efetivo de 2025 ÷ EBIT. Sem justificativa, o registro fica PENDENTE.",
        )
    if show_answer:
        show_answer()
    clicked = st.button(
        "Confirmar ficha",
        type="primary",
        key=_key("confirm", version),
        disabled=bool(missing) or (confirmed and not changed),
    )
    return Submission(values, suggestions, reason) if clicked else None
