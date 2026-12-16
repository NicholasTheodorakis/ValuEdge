"""Gráfico football field do painel."""

import altair as alt
import pandas as pd

from src.interface.formatting import per_share
from src.valuation.results import Valuation

BAR, INK, MUTED, GRID = "#257de0", "#191919", "#666666", "#e7e7e7"


def table(valuation: Valuation) -> pd.DataFrame:
    """Mesmos números do gráfico, em tabela."""
    return pd.DataFrame(
        {
            "Método": [bar.method for bar in valuation.football_field],
            "Mínimo": [per_share(bar.low) for bar in valuation.football_field],
            "Máximo": [per_share(bar.high) for bar in valuation.football_field],
        }
    )


def chart(valuation: Valuation) -> alt.LayerChart:
    """Uma barra por método, do mínimo ao máximo, com a cotação e o DCF como referência."""
    data = table(valuation).rename(columns={"Mínimo": "low_text", "Máximo": "high_text"})
    data["low"] = [bar.low for bar in valuation.football_field]
    data["high"] = [bar.high for bar in valuation.football_field]
    # Barras flutuantes não precisam começar no zero; a folga dá espaço aos rótulos.
    edges = [valuation.per_share, valuation.price or valuation.per_share, *data["low"], *data["high"]]
    room = max((max(edges) - min(edges)) * 0.16, 0.5)
    lower, upper = min(edges) - 1.6 * room, max(edges) + room
    scale = alt.Scale(domain=[lower, upper], nice=False, zero=False)
    x = alt.X(
        "low:Q",
        title=None,
        scale=scale,
        axis=alt.Axis(
            labelExpr="'R$ ' + format(datum.value, '.0f')",
            gridColor=GRID,
            domain=False,
            ticks=False,
            labelColor=MUTED,
            tickCount=6,
        ),
    )
    y = alt.Y(
        "Método:N",
        title=None,
        sort=list(data["Método"]),
        axis=alt.Axis(labelLimit=320, labelColor=INK, domain=False, ticks=False, labelPadding=10),
    )
    tooltip = [
        alt.Tooltip("Método:N"),
        alt.Tooltip("low_text:N", title="Mínimo"),
        alt.Tooltip("high_text:N", title="Máximo"),
    ]
    base = alt.Chart(data).encode(y=y)
    bars = base.mark_bar(size=20, cornerRadius=4, color=BAR).encode(x=x, x2="high:Q", tooltip=tooltip)
    low_text = base.encode(x=x, text="low_text:N")
    high_text = base.encode(x=alt.X("high:Q", scale=scale), text="high_text:N")
    # A cópia com contorno branco mantém o número legível sobre as linhas tracejadas.
    halo = {"stroke": "#ffffff", "strokeWidth": 5, "color": "#ffffff"}
    labels = [
        low_text.mark_text(align="right", dx=-6, **halo),
        high_text.mark_text(align="left", dx=6, **halo),
        low_text.mark_text(align="right", dx=-6, color=INK),
        high_text.mark_text(align="left", dx=6, color=INK),
    ]

    references = _reference(valuation.per_share, "DCF", scale, label_y=-10)
    if valuation.price:
        references += _reference(valuation.price, "Cotação", scale, label_y=-28)
    # A altura inclui os títulos e o eixo (110), para o gráfico não se espremer com poucos métodos.
    return (
        alt.layer(*references, bars, *labels)
        .properties(height=36 * len(data) + 110, padding={"top": 40, "bottom": 5, "left": 0, "right": 8})
        .configure_view(stroke=None)
        .configure_axis(labelFontSize=13)
        .configure_text(fontSize=12)
    )


def _reference(value: float, name: str, scale: alt.Scale, label_y: int) -> list[alt.Chart]:
    """Linha tracejada com nome e valor em cima; cada uma numa altura, para não se cruzarem."""
    data = pd.DataFrame({"x": [value], "label": [f"{name}: {per_share(value)}"]})
    base = alt.Chart(data).encode(x=alt.X("x:Q", scale=scale))
    return [
        base.mark_rule(strokeDash=[6, 4], strokeWidth=1.5, color=MUTED).encode(tooltip="label:N"),
        base.mark_text(color=INK, fontWeight="bold", y=label_y).encode(text="label:N"),
    ]
