"""Cria o modelo v1.7 a partir do v1.6. O v1.6 é só lido, nunca alterado.

Uso: uv run python modelo/scripts/criar_v1_7.py

O que muda:
1. EV/EBITDA mostra "n.s." com EBITDA zero ou negativo (Comps e Transacoes).
2. Checagem 18: o centro de cada tabela de sensibilidade é igual ao DCF.
3. Checagem 19: alerta quando o valor terminal passa de 75% do EV.
4. Campos "Balanço disponível" e "DFC disponível", status SEM DADOS e checagem 20.
"""

import zipfile
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

FOLDER = Path(__file__).resolve().parent.parent
SOURCE = FOLDER / "Modelo_Padrao_Valuation_IB_v1.6.xlsx"
TARGET = FOLDER / "Modelo_Padrao_Valuation_IB_v1.7.xlsx"

BALANCE, CASH_FLOW = "Empresa!$C$35", "Empresa!$C$36"
# Célula vazia não conta como "não tem": só o zero digitado.
NO_BALANCE = f"AND(ISNUMBER({BALANCE}),{BALANCE}=0)"
NO_CASH_FLOW = f"AND(ISNUMBER({CASH_FLOW}),{CASH_FLOW}=0)"

# O openpyxl regrava o gráfico com perdas; estas partes voltam idênticas às do v1.6.
CHART_PARTS = ("xl/charts/chart1.xml", "xl/drawings/drawing1.xml")


def replace(sheet: Worksheet, address: str, old: str, new: str) -> None:
    """Troca o conteúdo de uma célula, conferindo antes o que estava nela."""
    if sheet[address].value != old:
        raise ValueError(f"{sheet.title}!{address} não tem o conteúdo esperado do v1.6.")
    sheet[address].value = new


def add(sheet: Worksheet, address: str, value: object, style_from: str) -> None:
    """Preenche uma célula vazia com o formato de outra."""
    cell = sheet[address]
    if cell.value is not None:
        raise ValueError(f"{sheet.title}!{address} já está ocupada.")
    cell.value = value
    cell._style = copy(sheet[style_from]._style)


def not_significant_multiples(book: openpyxl.Workbook) -> None:
    """EV/EBITDA vira "n.s." com EBITDA zero ou negativo; sem EBITDA, continua vazio."""
    for name, multiple, value, ebitda in (("Comps", "P", "K", "M"), ("Transacoes", "K", "G", "I")):
        for row in range(7, 17):
            ev, base = f"{value}{row}", f"{ebitda}{row}"
            replace(
                book[name],
                f"{multiple}{row}",
                f'=IFERROR(IF({ev}="","",{ev}/{base}),"")',
                f'=IFERROR(IF(OR({ev}="",{base}=""),"",IF({base}<=0,"n.s.",{ev}/{base})),"")',
            )


def available_documents(book: openpyxl.Workbook) -> None:
    """Campos novos na aba Empresa, abaixo do resumo: nenhuma célula existente muda de lugar."""
    sheet = book["Empresa"]
    add(sheet, "B34", "Documentos disponíveis", "B26")
    add(sheet, "B35", "Balanço disponível (1 = sim, 0 = não)", "B14")
    add(sheet, "C35", 1, "C14")
    add(
        sheet,
        "D35",
        "0 = checagens do balanço ficam SEM DADOS. Digite na aba BP ao menos caixa, dívida e giro.",
        "D14",
    )
    add(sheet, "B36", "DFC disponível (1 = sim, 0 = não)", "B14")
    add(sheet, "C36", 1, "C14")
    add(sheet, "D36", "0 = a checagem do caixa final fica SEM DADOS.", "D14")
    validation = DataValidation(type="list", formula1='"0,1"', allow_blank=True)
    validation.add("C35:C36")
    sheet.add_data_validation(validation)


def checks_without_document(sheet: Worksheet) -> None:
    """Checagens 1, 2, 3 e 5 mostram SEM DADOS quando falta o documento de que dependem."""
    no_document = {
        8: NO_BALANCE,
        9: f"OR({NO_BALANCE},{NO_CASH_FLOW})",
        10: NO_BALANCE,
        12: NO_BALANCE,
    }
    for row, condition in no_document.items():
        difference, status = sheet[f"D{row}"].value, sheet[f"F{row}"].value
        if not status.startswith(f"=IF(D{row}<="):
            raise ValueError(f"Checagens!F{row} não tem a fórmula esperada do v1.6.")
        sheet[f"D{row}"].value = f'=IF({condition},"",{difference[1:]})'
        sheet[f"F{row}"].value = f'=IF(D{row}="","SEM DADOS",{status[1:]})'


def new_checks(sheet: Worksheet) -> None:
    """Checagens 18 a 20, depois das confirmações manuais para não renumerar nada."""
    gordon = "(DCF!$C$10+DCF!$C$13*DCF!$C$16+DCF!$C$30)/DCF!$C$33"
    multiple = "(DCF!$C$10+DCF!$C$14*DCF!$C$17+DCF!$C$30)/DCF!$C$33"
    gordon_center, multiple_center = "Sensibilidade!$E$11", "Sensibilidade!$E$19"
    center_gap = (
        f'=IF(OR(NOT(ISNUMBER({gordon_center})),AND(DCF!$C$6<>"",NOT(ISNUMBER({multiple_center})))),"",'
        f'ABS({gordon_center}-{gordon})+IF(DCF!$C$6="",0,ABS({multiple_center}-{multiple})))'
    )
    rows = {
        25: (
            18,
            "Centro das tabelas de sensibilidade = DCF (Gordon e múltiplo, R$ por ação)",
            center_gap,
            0.01,
            '=IF(D25="","PENDENTE",IF(D25<=E25,"OK","ERRO"))',
            "As tabelas e o DCF usam contas diferentes: conferir as fórmulas da aba Sensibilidade.",
        ),
        26: (
            19,
            "Valor terminal ≤ 75% do EV",
            '=IF(DCF!$C$21="",0,MAX(0,DCF!$C$21-0.75))',
            0,
            '=IF(D26<=E26,"OK","ALERTA")',
            "Boa parte do valor vem da perpetuidade: justifique o g e as margens do ano 5. "
            "Acima de 85%, a checagem 9 também acende.",
        ),
        27: (
            20,
            "Balanço preenchido no último exercício e na data-base",
            f'=IF(OR({BALANCE}="",{NO_BALANCE}),"",IF(BP!$G$27=0,1,0)+IF(BP!$H$27=0,1,0))',
            0,
            f'=IF({NO_BALANCE},"SEM DADOS",IF(D27="","PENDENTE",IF(D27<=E27,"OK","PENDENTE")))',
            "Preencher a aba BP ou, se a empresa não tiver balanço, digitar 0 em "
            "'Balanço disponível' na aba Empresa.",
        ),
    }
    for row, values in rows.items():
        for column, value in zip("BCDEFG", values):
            add(sheet, f"{column}{row}", value, f"{column}22")
        sheet.row_dimensions[row].height = 24
    sheet["D25"].number_format = sheet["E25"].number_format = "0.00"
    sheet["D26"].number_format = "0.0%"

    replace(sheet, "D4", '=COUNTIF(F8:F24,"ERRO")', '=COUNTIF(F8:F27,"ERRO")')
    replace(sheet, "D5", '=COUNTIF(F8:F24,"ALERTA")', '=COUNTIF(F8:F27,"ALERTA")')
    replace(
        sheet,
        "B3",
        "ERRO = corrigir antes de usar. ALERTA = revisar e justificar. OK = consistente.",
        "ERRO = corrigir antes de usar. ALERTA = revisar e justificar. OK = consistente. "
        "PENDENTE = falta preencher. SEM DADOS = a empresa não tem o documento.",
    )


def status_colors(sheet: Worksheet) -> None:
    """Estende as cores de status às linhas novas e cria a do SEM DADOS."""
    old = [rule for rules in sheet.conditional_formatting._cf_rules.values() for rule in rules]
    if len(old) != 4:
        raise ValueError("Checagens: a formatação condicional não é a esperada do v1.6.")
    sheet.conditional_formatting = ConditionalFormattingList()
    for rule in old:
        sheet.conditional_formatting.add("F8:F27", rule)
    sheet.conditional_formatting.add(
        "F8:F27",
        CellIsRule(
            operator="equal",
            formula=['"SEM DADOS"'],
            font=Font(color="FF4B5563"),
            fill=PatternFill(bgColor="FFE5E7EB"),
        ),
    )


def readme(sheet: Worksheet) -> None:
    replace(sheet, "C30", "v1.6 — dezembro/2026.", "v1.7 — dezembro/2026.")
    replace(
        sheet,
        "C48",
        "Conferências automáticas (OK / ALERTA / ERRO)",
        "Conferências automáticas (OK / ALERTA / ERRO / PENDENTE / SEM DADOS)",
    )
    sheet["C6"].value += " SEM DADOS = a empresa não tem o documento (campos no fim da aba Empresa)."


def restore_chart(original: Path, target: Path) -> None:
    """Devolve ao arquivo novo o gráfico e a posição dele exatamente como no original."""
    with zipfile.ZipFile(original) as source:
        parts = {name: source.read(name) for name in CHART_PARTS}
    with zipfile.ZipFile(target) as saved:
        content = [(item, saved.read(item.filename)) for item in saved.infolist()]
    if not set(CHART_PARTS) <= {item.filename for item, _ in content}:
        raise ValueError("O arquivo novo perdeu o gráfico do football field.")
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as output:
        for item, data in content:
            output.writestr(item.filename, parts.get(item.filename, data))


def main() -> None:
    book = openpyxl.load_workbook(SOURCE)
    not_significant_multiples(book)
    available_documents(book)
    checks_without_document(book["Checagens"])
    new_checks(book["Checagens"])
    status_colors(book["Checagens"])
    readme(book["LEIAME"])
    book.save(TARGET)
    restore_chart(SOURCE, TARGET)
    print(f"Gravado: {TARGET.name}")


if __name__ == "__main__":
    main()
