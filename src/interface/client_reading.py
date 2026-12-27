"""Tela com o que o programa encontrou no Excel que a empresa enviou."""

import pandas as pd
import streamlit as st

from src.entrada.client_excel import UNKNOWN, Table, yearly
from src.interface.formatting import markdown, number


def _frame(table: Table) -> pd.DataFrame:
    """Valores por ano, com a marca de quais linhas são soma de outras."""
    values = yearly(table)
    decimals = 2 if table.unit == "R$ milhões" else 0
    frame = pd.DataFrame({"Linha": [row.number for row in table.rows], "Conta": [row.label for row in table.rows]})
    frame["Tipo"] = ["Total" if row.is_total else "Índice" if row.ratio else "" for row in table.rows]
    forecast = {period.year for period in table.periods.values() if period.forecast}
    for year in table.years:
        frame[f"{year} (proj.)" if year in forecast else str(year)] = [
            "" if pd.isna(value)
            else f"{number(value * 100, 1)}%" if row.ratio and abs(value) <= 10
            else number(value, decimals)
            for value, row in zip(values[year], table.rows)
        ]
    return frame


def _summary(table: Table) -> str:
    totals = sum(row.is_total for row in table.rows)
    period = "sem período"
    if table.years:
        first, last = table.years[0], table.years[-1]
        period = f"{first} a {last}" if first != last else str(first)
        period += ", mês a mês" if table.monthly and len(table.periods) > 1 else ""
    counted = "1 é total" if totals == 1 else f"{totals or 'nenhuma'} {'são totais' if totals else 'é total'}"
    return f"{table.unit or 'unidade não informada'} · {period} · {len(table.rows)} linhas, {counted}"


def render(tables: list[Table]) -> None:
    doubts = sum(len(table.problems) for table in tables)
    st.header("Leitura do Excel da empresa", anchor=False)
    st.caption(
        "Lido neste computador, sem IA. Nada saiu daqui nem entrou no modelo: falta classificar as contas, "
        "que é a próxima etapa."
    )
    if doubts:
        st.warning(f"**{len(tables)} tabela(s) encontrada(s) e {doubts} ponto(s) para você conferir.**", icon="🕓")
    else:
        st.success(f"{len(tables)} tabela(s) encontrada(s), sem nenhuma dúvida.", icon="✅")
    for position, table in enumerate(tables):
        kind = "tipo não identificado" if table.kind == UNKNOWN else table.kind
        with st.expander(markdown(f"{table.sheet}: {kind}"), expanded=len(tables) <= 3):
            st.caption(markdown(_summary(table)))
            for problem in table.problems:
                st.markdown(markdown(f"🕓 {problem}"))
            for note in table.notes:
                st.caption(markdown(note))
            st.dataframe(_frame(table), hide_index=True, width="stretch", key=f"leitura_{position}")
