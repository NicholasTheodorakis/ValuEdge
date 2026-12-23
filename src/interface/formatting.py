"""Números no padrão brasileiro: ponto para milhar, vírgula para decimal."""


def number(value: float, decimals: int = 0) -> str:
    """1234.5 -> '1.234,5'."""
    text = f"{value:,.{decimals}f}".translate(str.maketrans(",.", ".,"))
    return text.removeprefix("-") if not text.strip("-0.,") else text


def percent(value: float, decimals: int = 1) -> str:
    return f"{number(value * 100, decimals)}%"


def per_share(value: float) -> str:
    return f"R$ {number(value, 2)}"


def thousands_to_text(value: float) -> str:
    """Recebe R$ mil e devolve em mil, milhões ou bilhões: 210273 -> 'R$ 210,3 mi'.

    Até R$ 10 milhões, mantém precisão para empresas pequenas: 'R$ 850 mil', 'R$ 3,25 mi'.
    """
    sign, size = ("−" if value < 0 else ""), abs(value)
    if size >= 1_000_000:
        return f"{sign}R$ {number(size / 1_000_000, 2)} bi"
    if 0 < size < 1_000:
        return f"{sign}R$ {number(size)} mil"
    return f"{sign}R$ {number(size / 1_000, 2 if 0 < size < 10_000 else 1)} mi"


def shown_value(value: float, closed: bool) -> str:
    """Valor por ação na companhia aberta; equity value total na empresa fechada."""
    return thousands_to_text(value) if closed else per_share(value)


def markdown(text: str) -> str:
    """Escapa o cifrão, que o Streamlit interpretaria como fórmula matemática."""
    return text.replace("$", r"\$")


def like_excel(value: object, number_format: str) -> str:
    """Mostra um valor da planilha seguindo o tipo de formato da célula."""
    if value is None or value == "":
        return ""
    if not isinstance(value, (int, float)):
        return str(value)
    if "%" in number_format:
        return percent(value)
    if '"x"' in number_format or 'x"' in number_format:
        return f"{number(value, 1)}x"
    if 'd"' in number_format:
        return f"{number(value)} dias"
    return number(value)
