"""Cria o modelo v1.8 a partir do v1.7. O v1.7 é só lido, nunca alterado.

Uso: uv run python modelo/scripts/criar_v1_8.py

O que muda:
1. Aba Empresa: tipo de empresa, regime tributário e desconto de liquidez. O prêmio de
   risco específico continua no WACC!C13, que já existia.
2. Comps: EV/EBIT, P/VP, dividend yield e EV/EBITDA de meio de ciclo.
3. Empresa fechada: equity value total (R$ mil) no lugar do valor por ação, sem cotação.
4. Premissas: número de anos da média histórica.
"""

import zipfile
from copy import copy
from pathlib import Path

import openpyxl
from criar_v1_7 import CHART_PARTS, add, replace
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formatting.rule import Rule
from openpyxl.styles import PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

FOLDER = Path(__file__).resolve().parent.parent
SOURCE = FOLDER / "Modelo_Padrao_Valuation_IB_v1.7.xlsx"
TARGET = FOLDER / "Modelo_Padrao_Valuation_IB_v1.8.xlsx"

TYPE, REGIME = "Empresa!$C$39", "Empresa!$C$40"
DISCOUNT, DISCOUNT_ON_DEALS = "Empresa!$C$41", "Empresa!$C$42"
CLOSED = f"{TYPE}=2"
# Do equity value para o valor mostrado: tira o desconto e divide pelas ações (ou por 1, na fechada).
TO_SHOWN_VALUE = f"*(1-{DISCOUNT})/DCF!$C$33"
DEALS_TO_SHOWN_VALUE = f"*(1-{DISCOUNT}*{DISCOUNT_ON_DEALS})/DCF!$C$33"
YEAR_COLUMNS = ("X", "Y", "Z", "AA", "AB")  # EBITDA dos pares, um ano por coluna (Comps)
CHART_TITLE = ("Football field — valor por ação (R$)", "Football field — equity value total (R$ mil)")


def by_type(listed: str, closed: str) -> str:
    """Texto que muda conforme o tipo de empresa."""
    return f'=IF({CLOSED},"{closed}","{listed}")'


def label(sheet: Worksheet, address: str, listed: str, closed: str) -> None:
    """Troca um texto fixo pelo texto que depende do tipo de empresa."""
    replace(sheet, address, listed, by_type(listed, closed))


def hide_if_closed(sheet: Worksheet, *addresses: str) -> None:
    """Deixa a fórmula vazia quando a empresa é fechada."""
    for address in addresses:
        formula = sheet[address].value
        if not str(formula).startswith("="):
            raise ValueError(f"{sheet.title}!{address} deveria ter fórmula.")
        sheet[address].value = f'=IF({CLOSED},"",{formula[1:]})'


def swap(sheet: Worksheet, address: str, old: str, new: str) -> None:
    """Troca um trecho que aparece uma única vez na fórmula."""
    formula = sheet[address].value
    if formula.count(old) != 1:
        raise ValueError(f"{sheet.title}!{address} não tem a fórmula esperada do v1.7.")
    sheet[address].value = formula.replace(old, new)


def validate(sheet: Worksheet, cells: str, options: str) -> None:
    rule = DataValidation(type="list", formula1=f'"{options}"', allow_blank=True)
    rule.add(cells)
    sheet.add_data_validation(rule)


# ---------- 1. Aba Empresa ----------

def company_fields(book: openpyxl.Workbook) -> None:
    sheet = book["Empresa"]
    add(sheet, "B38", "Tipo de empresa e tributação", "B26")
    fields = (
        ("Tipo de empresa (1 = aberta, 2 = fechada)", 1, "C14",
         "2 = mostra o equity value total (R$ mil), sem valor por ação e sem cotação."),
        ("Regime tributário", "Lucro Real", "C4",
         "No Presumido e no Simples, digite em C13 a alíquota efetiva sobre o EBIT."),
        ("Desconto de liquidez (% do equity value)", 0, "C13",
         "Padrão 0. Vale para o DCF e os comparáveis. Justifique em LogPremissas."),
        ("Aplicar o desconto às transações precedentes (1 = sim, 0 = não)", 0, "C14",
         "Padrão 0: o preço pago por empresa fechada já reflete a baixa liquidez."),
    )
    for row, (name, value, style, note) in enumerate(fields, start=39):
        add(sheet, f"B{row}", name, "B14")
        add(sheet, f"C{row}", value, style)
        add(sheet, f"D{row}", note, "D14")
    validate(sheet, "C39", "1,2")
    validate(sheet, "C40", "Lucro Real,Lucro Presumido,Simples Nacional")
    validate(sheet, "C42", "0,1")
    percent = DataValidation(type="decimal", operator="between", formula1="0", formula2="0.99")
    percent.error = "Digite um percentual entre 0% e 99%."
    percent.showErrorMessage = True
    percent.add("C41")
    sheet.add_data_validation(percent)
    replace(sheet, "D17", "Cotação de fechamento", "Cotação de fechamento (só companhia aberta)")

    label(sheet, "B27", "Valor por ação — DCF (cenário ativo)", "Equity value total — DCF (R$ mil)")
    label(sheet, "B28", "Upside / downside vs. cotação", "")


# ---------- 2. Comps ----------

def comparable_multiples(book: openpyxl.Workbook) -> None:
    sheet = book["Comps"]
    headers = {
        "U": "EBIT aj. LTM",
        "V": "PL dos controladores",
        "W": "Dividendos e JCP pagos LTM",
        **{
            column: f'="EBITDA aj. "&(Empresa!$C$10-{4 - index})'
            for index, column in enumerate(YEAR_COLUMNS)
        },
        "AC": "EBITDA meio de ciclo",
        "AD": "EV/EBIT",
        "AE": "P/VP",
        "AF": "Dividend yield",
        "AG": "EV/EBITDA meio de ciclo",
    }
    for column, text in headers.items():
        add(sheet, f"{column}6", text, "P6")
        sheet.column_dimensions[column].width = 19 if column == "W" else 14

    add(sheet, "X4", "Anos do ciclo: 1 = entra na média, 0 = fica fora", "B5")
    for column in YEAR_COLUMNS:
        add(sheet, f"{column}5", 1, "M7")
        sheet[f"{column}5"].fill = copy(book["Premissas"]["E8"].fill)  # amarelo de premissa-chave
        sheet[f"{column}5"].number_format = "0"
    validate(sheet, "X5:AB5", "0,1")

    chosen = "$X$5:$AB$5"
    for row in range(7, 17):
        for column in ("U", "V", "W", *YEAR_COLUMNS):
            add(sheet, f"{column}{row}", None, "M7")
        years = f"$X{row}:$AB{row}"
        # Ano escolhido sem EBITDA: a média fica vazia, em vez de usar menos anos sem avisar.
        cycle = (
            f'=IF(OR(SUM({chosen})=0,SUMPRODUCT({chosen}*({years}<>""))<SUM({chosen})),"",'
            f"SUMPRODUCT({chosen},{years})/SUM({chosen}))"
        )
        add(sheet, f"AC{row}", cycle, "K7")
        for column, value, base, style in (
            ("AD", "K", "U", "P7"), ("AE", "G", "V", "P7"), ("AG", "K", "AC", "P7"),
        ):
            top, bottom = f"{value}{row}", f"{base}{row}"
            formula = f'=IFERROR(IF(OR({top}="",{bottom}=""),"",IF({bottom}<=0,"n.s.",{top}/{bottom})),"")'
            add(sheet, f"{column}{row}", formula, style)
        # Dividendo pago vale igual digitado com sinal positivo ou negativo.
        dividend_yield = f'=IFERROR(IF(OR(G{row}="",W{row}=""),"",IF(G{row}<=0,"n.s.",ABS(W{row})/G{row})),"")'
        add(sheet, f"AF{row}", dividend_yield, "S7")

    for column in ("AD", "AE", "AF", "AG"):
        for row in range(18, 24):
            formula = sheet[f"P{row}"].value.replace("P7:P16", f"{column}7:{column}16")
            add(sheet, f"{column}{row}", formula, f"P{row}")
        if column == "AF":
            for row in range(18, 24):
                sheet[f"{column}{row}"].number_format = sheet["S7"].number_format


# ---------- 3. Empresa fechada ----------

def dcf_by_type(sheet: Worksheet) -> None:
    label(
        sheet, "B1",
        "DCF — VALOR TERMINAL, ENTERPRISE VALUE E VALOR POR AÇÃO",
        "DCF — VALOR TERMINAL, ENTERPRISE VALUE E EQUITY VALUE",
    )
    add(sheet, "B31", "Equity value antes do desconto de liquidez", "B30")
    add(sheet, "C31", "=C23+C30", "C30")
    add(sheet, "D31", "Desconto na aba Empresa (padrão 0%).", "D35")
    replace(sheet, "C32", "=C23+C30", f"=C31*(1-{DISCOUNT})")
    label(sheet, "B33", "Número de ações (mil)", "Divisor (1 = empresa inteira)")
    replace(sheet, "C33", "=Empresa!$C$16", f"=IF({CLOSED},1,Empresa!$C$16)")
    label(sheet, "B35", "VALOR POR AÇÃO (R$)", "EQUITY VALUE TOTAL (R$ mil)")
    label(
        sheet, "D35",
        "R$ mil ÷ mil ações = R$ por ação.",
        "Valor de 100% do capital da empresa.",
    )
    for row in (36, 37, 39, 40, 41):
        label(sheet, f"B{row}", sheet[f"B{row}"].value, "")
        hide_if_closed(sheet, f"C{row}")
    label(sheet, "D41", "Quanto o mercado paga hoje.", "")


def values_by_type(book: openpyxl.Workbook) -> None:
    """Sensibilidade, Comps, Transacoes e FootballField no mesmo critério do DCF."""
    table = book["Sensibilidade"]
    label(table, "B1", "SENSIBILIDADE DO VALOR POR AÇÃO (R$)", "SENSIBILIDADE DO EQUITY VALUE TOTAL (R$ mil)")
    for row in (7, 15):
        text = table[f"B{row}"].value
        label(table, f"B{row}", text, text.replace("Valor por ação", "Equity value total"))
    for row in (*range(9, 14), *range(17, 22)):
        for column in "CDEFG":
            swap(table, f"{column}{row}", "/Empresa!$C$16", TO_SHOWN_VALUE)

    for sheet, rows, factor in (
        (book["Comps"], (28, 29, 30), TO_SHOWN_VALUE),
        (book["Transacoes"], (28,), DEALS_TO_SHOWN_VALUE),
    ):
        for column, listed, closed in (("H", "Q1", "Q1"), ("I", "mediana", "med."), ("J", "Q3", "Q3")):
            label(sheet, f"{column}27", f"R$/ação {listed}", f"Equity {closed} (R$ mil)")
            for row in rows:
                swap(sheet, f"{column}{row}", "/Empresa!$C$16", factor)

    field = book["FootballField"]
    label(
        field, "B1",
        "FOOTBALL FIELD — FAIXAS DE VALOR POR AÇÃO (R$)",
        "FOOTBALL FIELD — FAIXAS DE EQUITY VALUE TOTAL (R$ mil)",
    )
    label(field, "B11", "Cotação — mínima e máxima de 52 semanas", "")
    label(field, "F11", "Digite (fonte: B3 ou provedor de mercado)", "")
    replace(field, "E11", "=MAX(D11-C11,0)", f"=IF({CLOSED},0,MAX(D11-C11,0))")
    label(field, "B13", "Preço atual da ação", "")
    hide_if_closed(field, "C13")
    label(field, "B14", "Valor por ação — DCF (cenário ativo)", "Equity value total — DCF (cenário ativo)")
    add(field, "B18", by_type(*CHART_TITLE), "F11")  # título do gráfico, atrás dele

    # Sem ações nem cotação, não há D/E a mercado para servir de referência.
    hide_if_closed(book["WACC"], "D8")


def number_formats(book: openpyxl.Workbook) -> None:
    """Na empresa fechada, os valores aparecem em R$ mil, sem centavos."""
    book.defined_names["EmpresaFechada"] = DefinedName("EmpresaFechada", attr_text=CLOSED)
    # Linha da cotação: some por inteiro, mesmo que tenha ficado algum valor digitado.
    hidden = DifferentialStyle(
        numFmt=NumberFormat(numFmtId=201, formatCode=";;;"),
        fill=PatternFill(bgColor="FFFFFFFF", fill_type="solid"),
    )
    quote = Rule(type="expression", formula=["EmpresaFechada"], dxf=hidden)
    book["FootballField"].conditional_formatting.add("C11:E11", quote)
    thousands = DifferentialStyle(
        numFmt=NumberFormat(numFmtId=200, formatCode='#,##0;\\(#,##0\\);"-"')
    )
    for name, cells in {
        "Empresa": "C27",
        "DCF": "C35",
        "Sensibilidade": "C9:G13 C17:G21",
        "Comps": "H28:J30",
        "Transacoes": "H28:J28",
        "FootballField": "C6:E10 C14",
    }.items():
        rule = Rule(type="expression", formula=["EmpresaFechada"], dxf=thousands)
        book[name].conditional_formatting.add(cells, rule)


# ---------- 4. Premissas ----------

def historical_average(book: openpyxl.Workbook) -> None:
    sheet = book["Premissas"]
    add(sheet, "B4", "Anos usados na média histórica (1 a 5)", "B8")
    add(sheet, "C4", 3, "E8")
    sheet["C4"].number_format = "0"
    add(sheet, "K4", "Se faltar um ano, usa os que houver. Crescimento: no máximo 4.", "B3")
    validate(sheet, "C4", "1,2,3,4,5")
    replace(
        sheet, "C5", "Média hist. (3 anos)",
        '=IF($C$4="","Média hist. (preencher)","Média hist. ("&$C$4&IF($C$4=1," ano)"," anos)"))',
    )

    def average(source: str, row: int) -> str:
        return f"AVERAGE(INDEX({source}!$C{row}:$G{row},1,6-$C$4):{source}!$G{row})"

    post = "Empresa!$C$14=1"
    formulas = {
        7: average("DRE", 46),
        13: f"IF({post},{average('DRE', 48)},{average('DRE', 49)})",
        19: f"IF({post},{average('Indicadores', 19)},{average('Indicadores', 20)})",
        25: average("Indicadores", 17),
        31: average("CapGiro", 34),
        37: average("CapGiro", 28),
        43: average("CapGiro", 29),
        49: average("CapGiro", 30),
        55: average("CapGiro", 33),
        # D&A total menos D&A sem direito de uso = depreciação do direito de uso.
        61: f"{average('Indicadores', 19)}-{average('Indicadores', 20)}",
        67: average("DRE", 52),
    }
    for row, formula in formulas.items():
        if not str(sheet[f"C{row}"].value).startswith("=IFERROR("):
            raise ValueError(f"Premissas!C{row} não tem a fórmula esperada do v1.7.")
        sheet[f"C{row}"].value = f"=IFERROR({formula},0)"


# ---------- Checagens e textos ----------

def checks(sheet: Worksheet) -> None:
    sheet["D14"].value += "+COUNTBLANK(Premissas!$C$4)"
    replace(
        sheet, "C20",
        "WACC, valor terminal e número de ações preenchidos",
        "WACC, valor terminal e, na companhia aberta, número de ações preenchidos",
    )
    swap(sheet, "D20", "+COUNTBLANK(Empresa!C16)", f"+IF({CLOSED},0,COUNTBLANK(Empresa!C16))")
    replace(
        sheet, "G20",
        "Preencher as células amarelas das abas WACC e DCF e o número de ações na aba Empresa. "
        "Se algo for zero, digite 0.",
        "Preencher as células amarelas das abas WACC e DCF e, na companhia aberta, o número de "
        "ações na aba Empresa. Se algo for zero, digite 0.",
    )
    replace(
        sheet, "C25",
        "Centro das tabelas de sensibilidade = DCF (Gordon e múltiplo, R$ por ação)",
        "Centro das tabelas de sensibilidade = DCF (Gordon e múltiplo de saída)",
    )
    formula = sheet["D25"].value
    if formula.count("+DCF!$C$30)/DCF!$C$33") != 2:
        raise ValueError("Checagens!D25 não tem a fórmula esperada do v1.7.")
    sheet["D25"].value = formula.replace("+DCF!$C$30)/DCF!$C$33", f"+DCF!$C$30){TO_SHOWN_VALUE}")

    new = (
        21,
        "Tipo de empresa, regime tributário e desconto de liquidez preenchidos",
        f"=COUNTBLANK(Empresa!$C$40:$C$42)+IF(OR({TYPE}=1,{TYPE}=2),0,1)",
        0,
        f'=IF(D28>0,"PENDENTE",IF({REGIME}="Lucro Real","OK","ALERTA"))',
        "Presumido e Simples: o imposto vem da receita e os juros não o reduzem. Conferir a "
        "alíquota (Empresa!C13) e o benefício fiscal da dívida no WACC.",
    )
    for column, value in zip("BCDEFG", new):
        add(sheet, f"{column}28", value, f"{column}22")
    sheet.row_dimensions[28].height = 24
    replace(sheet, "D4", '=COUNTIF(F8:F27,"ERRO")', '=COUNTIF(F8:F28,"ERRO")')
    replace(sheet, "D5", '=COUNTIF(F8:F27,"ALERTA")', '=COUNTIF(F8:F28,"ALERTA")')

    colors = [rule for rules in sheet.conditional_formatting._cf_rules.values() for rule in rules]
    sheet.conditional_formatting = ConditionalFormattingList()
    for rule in colors:
        sheet.conditional_formatting.add("F8:F28", rule)


def texts(book: openpyxl.Workbook) -> None:
    readme, slides = book["LEIAME"], book["Pitchbook"]
    replace(readme, "C30", "v1.7 — dezembro/2026.", "v1.8 — dezembro/2026.")
    replace(
        readme, "C43",
        "Valor terminal, Enterprise Value, ponte até o Equity Value e valor por ação",
        "Valor terminal, Enterprise Value, ponte até o Equity Value e valor por ação "
        "(na empresa fechada, equity value total)",
    )
    replace(
        slides, "D15",
        "FCFF projetado, valor terminal, ponte EV → Equity, valor por ação",
        "FCFF projetado, valor terminal, ponte EV → Equity, valor por ação (aberta) ou equity value total (fechada)",
    )
    replace(
        slides, "D17",
        "Faixas de valor por método e cotação atual",
        "Faixas de valor por método e, na companhia aberta, cotação atual",
    )


def write_chart(original: Path, target: Path) -> None:
    """Mantém o gráfico do v1.7; mudam só o título, ligado à célula B18, e o formato do eixo."""
    title, axis = CHART_TITLE[0], 'formatCode="&quot;R$ &quot;#,##0.00" sourceLinked="0"'
    old_title = (
        "<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr>"
        f"<a:r><a:t>{title}</a:t></a:r></a:p></c:rich></c:tx>"
    )
    new_title = (
        "<c:tx><c:strRef><c:f>FootballField!$B$18</c:f><c:strCache><c:ptCount val=\"1\"/>"
        f'<c:pt idx="0"><c:v>{title}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
    )
    # O eixo não traz "R$": a unidade (R$ ou R$ mil) está no título e muda com o tipo de empresa.
    new_axis = 'formatCode="[&gt;=1000]#,##0;[=0]0;#,##0.00" sourceLinked="0"'
    with zipfile.ZipFile(original) as source:
        parts = {name: source.read(name).decode("utf-8") for name in CHART_PARTS}
    chart = parts[CHART_PARTS[0]]
    if chart.count(old_title) != 1 or chart.count(axis) != 1:
        raise ValueError("O gráfico do football field não é o esperado do v1.7.")
    parts[CHART_PARTS[0]] = chart.replace(old_title, new_title).replace(axis, new_axis)
    with zipfile.ZipFile(target) as saved:
        content = [(item.filename, saved.read(item.filename)) for item in saved.infolist()]
    if not set(CHART_PARTS) <= {name for name, _ in content}:
        raise ValueError("O arquivo novo perdeu o gráfico do football field.")
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as output:
        for name, data in content:
            output.writestr(name, parts.get(name, data))


def main() -> None:
    book = openpyxl.load_workbook(SOURCE)
    company_fields(book)
    comparable_multiples(book)
    dcf_by_type(book["DCF"])
    values_by_type(book)
    number_formats(book)
    historical_average(book)
    checks(book["Checagens"])
    texts(book)
    book.save(TARGET)
    write_chart(SOURCE, TARGET)
    print(f"Gravado: {TARGET.name}")


if __name__ == "__main__":
    main()
