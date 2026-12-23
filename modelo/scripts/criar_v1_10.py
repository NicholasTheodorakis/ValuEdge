"""Cria o modelo v1.10 a partir do v1.9. O v1.9 é só lido, nunca alterado.

Uso: uv run python modelo/scripts/criar_v1_10.py

O que muda:
1. Aba Empresa: campos da ficha de critérios que ainda não existiam (finalidade,
   confidencialidade, critério do EBITDA, período dos múltiplos, documentos e confirmação).
2. Critério do EBITDA: no reportado, os ajustes de itens não recorrentes não são somados.
3. Período dos múltiplos: LTM ou último exercício, em Comps, Transacoes e DCF.
4. Checagem 22: a ficha está completa e confirmada.
"""

from pathlib import Path

import openpyxl
from criar_v1_7 import add, replace, restore_chart
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

FOLDER = Path(__file__).resolve().parent.parent
SOURCE = FOLDER / "Modelo_Padrao_Valuation_IB_v1.9.xlsx"
TARGET = FOLDER / "Modelo_Padrao_Valuation_IB_v1.10.xlsx"

ADJUSTED, LTM = "Empresa!$C$47", "Empresa!$C$48"
INCOME_STATEMENT, FORECAST = "Empresa!$C$51", "Empresa!$C$53"
# Só o zero digitado muda o critério; o campo vazio fica no padrão e a checagem 22 avisa.
REPORTED = f"AND(ISNUMBER({ADJUSTED}),{ADJUSTED}=0)"
LAST_YEAR = f"AND(ISNUMBER({LTM}),{LTM}=0)"


def validate(sheet: Worksheet, cells: str, options: str) -> None:
    rule = DataValidation(type="list", formula1=f'"{options}"', allow_blank=True)
    rule.add(cells)
    sheet.add_data_validation(rule)


def form_fields(sheet: Worksheet) -> None:
    """Campos novos no fim da aba Empresa: nenhuma célula existente muda de lugar."""
    rows = {
        44: ("Ficha de critérios", None, None, None),
        45: ("Finalidade", None, "C4", "Treino, Demo ou Cliente."),
        46: ("Confidencial (1 = sim, 0 = não)", None, "C14",
             "1 = some do modo demonstração. Valuation de cliente é sempre confidencial."),
        47: ("Critério do EBITDA (1 = ajustado, 0 = reportado)", 1, "C14",
             "1 = soma os ajustes de itens não recorrentes (DRE, linha 37) · 0 = ignora os ajustes."),
        48: ("Período dos múltiplos (1 = LTM, 0 = último exercício)", 1, "C14",
             "Receita, EBITDA e lucro que os múltiplos usam. Os pares e as transações precisam estar no mesmo período."),
        49: ("Ficha confirmada em", None, "C11",
             "Data em que o analista confirmou a ficha. Sem ela, a checagem 22 fica PENDENTE."),
        50: ("Outros documentos disponíveis", None, None, None),
        51: ("DRE disponível (1 = sim, 0 = não)", 1, "C14",
             "O mínimo para o valuation é a DRE de um ano ou a projeção da gestão."),
        52: ("Fluxo de caixa disponível (1 = sim, 0 = não)", 0, "C14",
             "Controle de entradas e saídas da empresa. É diferente da DFC."),
        53: ("Projeção da gestão disponível (1 = sim, 0 = não)", 0, "C14",
             "Orçamento ou plano de negócios feito pela empresa."),
        54: ("Realizado do ano corrente disponível (1 = sim, 0 = não)", 1, "C14",
             "0 = o LTM é o último exercício completo: deixe as colunas I e J vazias."),
    }
    for row, (name, value, style, note) in rows.items():
        if style is None:
            add(sheet, f"B{row}", name, "B26")
            continue
        add(sheet, f"B{row}", name, "B14")
        add(sheet, f"C{row}", value, style)
        add(sheet, f"D{row}", note, "D14")
    validate(sheet, "C45", "Treino,Demo,Cliente")
    validate(sheet, "C46:C48", "0,1")
    validate(sheet, "C51:C54", "0,1")


def ebitda_criterion(book: openpyxl.Workbook) -> None:
    """No critério reportado, os ajustes da linha 37 continuam na DRE, mas não entram na soma."""
    income = book["DRE"]
    for column in "CDEFGHIJ":
        adjustment = f"IF({REPORTED},0,{column}37)"
        replace(income, f"{column}38", f"={column}36+{column}37", f"={column}36+{adjustment}")
        replace(
            income, f"{column}41", f"={column}18-{column}17+{column}37",
            f"={column}18-{column}17+{adjustment}",
        )
    # O nome da linha acompanha o critério, para ninguém ler "ajustado" num número reportado.
    for sheet, rows in {
        "DRE": (38, 40, 41, 48, 49, 50),
        "DivLiquida": (25, 26, 27),
        "Indicadores": (10, 11, 15, 21, 22, 24),
        "Premissas": (13,),
        "Projecao": (10,),
    }.items():
        for row in rows:
            cell = book[sheet][f"B{row}"]
            adjusted = cell.value
            reported = (
                adjusted.replace("ajustada", "reportada").replace("ajustado", "reportado")
                .replace("EBITDA aj.", "EBITDA rep.").replace(", com ajustes", "")
            )
            if adjusted.startswith("=") or reported == adjusted or '"' in adjusted:
                raise ValueError(f"{sheet}!B{row} não tem o texto esperado do v1.9.")
            cell.value = f'=IF({REPORTED},"{reported}","{adjusted}")'


def multiples_period(book: openpyxl.Workbook) -> None:
    """Receita, EBITDA e lucro da empresa avaliada no período escolhido na ficha."""

    def by_period(last_year: str, ltm: str) -> str:
        return f"IF({LAST_YEAR},{last_year},{ltm})"

    comps, deals, dcf = book["Comps"], book["Transacoes"], book["DCF"]
    replace(comps, "D28", "=DRE!H8", f"={by_period('DRE!G8', 'DRE!H8')}")
    replace(comps, "D29", "=DivLiquida!H25", f"={by_period('DivLiquida!G25', 'DivLiquida!H25')}")
    replace(comps, "D30", "=DRE!H30", f"={by_period('DRE!G30', 'DRE!H30')}")
    replace(deals, "D28", "=DivLiquida!H25", f"={by_period('DivLiquida!G25', 'DivLiquida!H25')}")
    for row in (41, 42):
        formula = dcf[f"C{row}"].value
        if formula.count("DivLiquida!H25") != 1:
            raise ValueError(f"DCF!C{row} não tem a fórmula esperada do v1.9.")
        dcf[f"C{row}"].value = formula.replace(
            "DivLiquida!H25", by_period("DivLiquida!G25", "DivLiquida!H25")
        )

    year = '"&Empresa!$C$10&"'  # ano do último exercício no meio do texto
    for sheet, address in (
        *((comps, cell) for cell in ("L6", "M6", "N6", "U6", "W6", "D27")),
        *((deals, cell) for cell in ("D27",)),
        (dcf, "B42"),
    ):
        text = sheet[address].value
        if text.startswith("=") or text.count("LTM") != 1:
            raise ValueError(f"{sheet.title}!{address} não tem o texto esperado do v1.9.")
        sheet[address].value = f'=IF({LAST_YEAR},"{text.replace("LTM", year)}","{text}")'
    # As transações são de anos diferentes: o período é o do último exercício de cada alvo.
    for address in ("H6", "I6"):
        text = deals[address].value
        last_year = text.replace("LTM", "último exerc.")
        replace(deals, address, text, f'=IF({LAST_YEAR},"{last_year}","{text}")')
    replace(
        dcf, "B41",
        '=IF(Empresa!$C$39=2,"","EV/EBITDA LTM de mercado")',
        f'=IF(Empresa!$C$39=2,"",IF({LAST_YEAR},"EV/EBITDA {year} de mercado","EV/EBITDA LTM de mercado"))',
    )
    replace(
        comps, "B3",
        "R$ mil (exceto preço). Use o MESMO critério de IFRS 16 e o mesmo período (LTM) para "
        "todos os pares e para a empresa avaliada.",
        "R$ mil (exceto preço). Use o MESMO critério de IFRS 16, o mesmo critério de EBITDA e o mesmo "
        "período (Empresa!C48) para todos os pares e para a empresa avaliada.",
    )


def form_check(sheet: Worksheet) -> None:
    """Checagem 22: campo vazio na ficha, ou ficha sem confirmação, fica PENDENTE."""
    blank = "+".join(
        f"COUNTBLANK(Empresa!{cells})"
        for cells in (
            "$C$4", "$C$7", "$C$10:$C$11", "$C$13:$C$15", "$C$19:$C$21", "$C$35:$C$36",
            "$C$39:$C$42", "$C$45:$C$49", "$C$51:$C$54",
        )
    )
    no_numbers = (
        f"IF(AND(ISNUMBER({INCOME_STATEMENT}),{INCOME_STATEMENT}=0,"
        f"ISNUMBER({FORECAST}),{FORECAST}=0),1,0)"
    )
    values = (
        22,
        "Ficha de critérios completa e confirmada pelo analista",
        f"={blank}+{no_numbers}",
        0,
        '=IF(D29<=E29,"OK","PENDENTE")',
        "Preencher os campos vazios da ficha (aba Empresa) e a data em C49. É preciso ter a DRE "
        "ou a projeção da gestão.",
    )
    for column, value in zip("BCDEFG", values):
        add(sheet, f"{column}29", value, f"{column}22")
    sheet.row_dimensions[29].height = 24
    replace(sheet, "D4", '=COUNTIF(F8:F28,"ERRO")', '=COUNTIF(F8:F29,"ERRO")')
    replace(sheet, "D5", '=COUNTIF(F8:F28,"ALERTA")', '=COUNTIF(F8:F29,"ALERTA")')

    colors = [rule for rules in sheet.conditional_formatting._cf_rules.values() for rule in rules]
    sheet.conditional_formatting = ConditionalFormattingList()
    for rule in colors:
        sheet.conditional_formatting.add("F8:F29", rule)


def readme(sheet: Worksheet) -> None:
    replace(sheet, "C30", "v1.9 — dezembro/2026.", "v1.10 — dezembro/2026.")
    replace(
        sheet, "C3",
        "Preencha os dados gerais, a data-base, a cotação, o critério de IFRS 16 e o cenário ativo.",
        "Preencha os dados gerais, a data-base, a cotação e a ficha de critérios (até a linha 54). "
        "No fim, digite a data em 'Ficha confirmada em'.",
    )


def main() -> None:
    book = openpyxl.load_workbook(SOURCE)
    form_fields(book["Empresa"])
    ebitda_criterion(book)
    multiples_period(book)
    form_check(book["Checagens"])
    readme(book["LEIAME"])
    book.save(TARGET)
    restore_chart(SOURCE, TARGET)
    print(f"Gravado: {TARGET.name}")


if __name__ == "__main__":
    main()
