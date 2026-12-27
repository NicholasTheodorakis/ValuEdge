"""Lê a aba Checagens e decide se o valuation pode ser mostrado."""

from dataclasses import dataclass

from openpyxl.workbook import Workbook

CHECK_ROWS = range(8, 34)
# Sem estes dados o valuation não é calculado, mesmo que a planilha mostre um número.
REQUIRED_CHECKS = {
    2: (
        "Para montar a DFC, falta digitar a D&A (aba DFC, linha 9), o pagamento de arrendamentos (aba DFC, "
        "linha 37), a depreciação de direito de uso (aba DRE, linha 35) ou dizer na ficha de critérios o que são "
        "as perdas da DRE. Se um valor for zero, digite 0. A aba DFCIndireta mostra o que falta (linhas 60 a 65)."
    ),
    7: "Faltam premissas no cenário ativo. Preencha na aba Premissas.",
    13: (
        "Falta preencher o WACC, o valor terminal ou, na companhia aberta, o número de ações "
        "(abas WACC, DCF e Empresa)."
    ),
    14: "Falta a data-base na aba Empresa (célula C11).",
    20: (
        "O balanço está vazio no último exercício ou na data-base (aba BP). "
        "Se a empresa não tiver balanço, desmarque o balanço na ficha de critérios (Empresa!C35 = 0)."
    ),
    21: "Falta o tipo de empresa, o regime tributário ou o desconto de liquidez (ficha de critérios).",
    22: "Falta confirmar a ficha de critérios. Confira os campos na aba Ficha de critérios e confirme.",
    23: (
        "Falta o capital de giro da empresa sem balanço. Preencha o fluxo de caixa (aba FluxoCaixa, com o "
        "caixa de cada ano na aba BP, linha 8) ou, se não houver, os prazos médios na ficha de critérios."
    ),
    24: "Há salários ou impostos em atraso. Escolha na ficha de critérios: capital de giro ou dívida.",
    26: (
        "Responda na ficha de critérios se a DRE inclui SPEs ou outras empresas que não estão no fluxo de caixa. "
        "Elas ficam fora do capital de giro."
    ),
}
# Confirmações manuais do analista: número da checagem -> célula onde se digita 0.
MANUAL_CHECKS = {16: "D23", 17: "D24"}
CASH_TOLERANCE = 1  # R$ mil: abaixo disso é arredondamento
NO_DATA = "SEM DADOS"  # a empresa não tem o documento: a checagem não se aplica
# Sem balanço, estes saldos da aba BP precisam ser digitados; vazios, a planilha os trataria como zero.
CASH_CELLS = ("H8", "H9", "H18")
DEBT_CELLS = ("H32", "H33", "H44", "H45")


@dataclass(frozen=True)
class Check:
    number: int
    name: str
    status: str
    action: str


def read_checks(workbook: Workbook) -> list[Check]:
    """Lê as checagens da cópia recalculada do modelo."""
    sheet = workbook["Checagens"]
    return [
        Check(
            number=sheet[f"B{row}"].value,
            name=sheet[f"C{row}"].value,
            status=sheet[f"F{row}"].value or "ERRO",
            action=sheet[f"G{row}"].value or "",
        )
        for row in CHECK_ROWS
    ]


def blocking_reasons(checks: list[Check]) -> list[str]:
    """Motivos que impedem o valuation: ERRO, status desconhecido ou dado essencial faltando."""
    reasons = [
        f"{check.name}. {check.action}".strip()
        for check in checks
        if check.status not in ("OK", "ALERTA", "PENDENTE", NO_DATA)
    ]
    reasons += [
        REQUIRED_CHECKS[check.number]
        for check in checks
        if check.number in REQUIRED_CHECKS and check.status == "PENDENTE"
    ]
    return reasons


def unexplained_equity(workbook: Workbook) -> list[str]:
    """Na DFC montada pelo programa, diferença de caixa é movimento do PL sem explicação: vira pergunta."""
    if workbook["Empresa"]["C65"].value != "Método indireto":
        return []
    if workbook["Checagens"]["F8"].value == "ERRO":  # o balanço não fecha: a diferença pode vir dele
        return []
    sheet = workbook["DFCIndireta"]
    questions = []
    for column in "DEFGI":
        gap = sheet[f"{column}48"].value
        if not isinstance(gap, (int, float)) or abs(gap) <= CASH_TOLERANCE:
            continue
        year = "No ano corrente" if column == "I" else f"Em {sheet[f'{column}5'].value}"
        where = "aba DFCIndireta, linhas 57 a 59" if column == "I" else "aba BP, linhas 70 a 72"
        amount = f"R$ {abs(gap):,.0f} mil".replace(",", ".")
        moved, question = (
            ("a menos", "dividendos, retirada dos sócios ou ajuste de anos anteriores")
            if gap > 0
            else ("a mais", "aporte dos sócios ou ajuste de anos anteriores")
        )
        questions.append(
            f"{year}, o PL variou {amount} {moved} do que o lucro e os movimentos informados explicam. "
            f"Pergunte à empresa se houve {question} e digite o valor ({where})."
        )
    return questions


def missing_without_balance(workbook: Workbook) -> list[str]:
    """Sem balanço, o que ainda falta digitar para o valuation não usar zero no lugar do dado."""
    if workbook["Empresa"]["C35"].value != 0:
        return []
    sheet = workbook["BP"]
    needed = {
        "o caixa na data-base (BP, coluna H)": CASH_CELLS,
        "a dívida na data-base (BP, coluna H)": DEBT_CELLS,
    }
    return [
        f"Empresa sem balanço: falta digitar {name}. Se for zero, digite 0."
        for name, cells in needed.items()
        if all(sheet[cell].value is None for cell in cells)
    ]
