"""Cria o modelo v1.13 a partir do v1.12. O v1.12 é só lido, nunca alterado.

Uso: uv run python modelo/scripts/criar_v1_13.py

O que muda na DFC montada pelo método indireto, depois da comparação com a DFC publicada de WEG e Renner:
1. BP, linha 66 (memo): dividendos a pagar no longo prazo. Saem do caixa operacional e entram na linha de dividendos.
2. Empresa, linha 69: as perdas da DRE (linha 15) são crédito de clientes ou baixa de ativos?
   Só a baixa de ativos mexe no capex; a perda com clientes já está na variação de contas a receber.
3. Depreciação de direito de uso em branco, com direito de uso no balanço, vira PENDENTE. Antes contava como zero.

O que muda para a empresa sem balanço (aba FluxoCaixa):
4. Empresa, linhas 67 e 68: um prazo normal para salários (60 dias) e outro para impostos (30 dias).
   Em "dívida", só o que passa do prazo normal vai para a dívida líquida; o nível normal fica no giro.
"""

from copy import copy
from pathlib import Path

import openpyxl
from criar_v1_7 import add, replace, restore_chart
from criar_v1_10 import validate
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.worksheet import Worksheet

FOLDER = Path(__file__).resolve().parent.parent
SOURCE = FOLDER / "Modelo_Padrao_Valuation_IB_v1.12.xlsx"
TARGET = FOLDER / "Modelo_Padrao_Valuation_IB_v1.13.xlsx"

PERIODS = {"D": ("D", "C"), "E": ("E", "D"), "F": ("F", "E"), "G": ("G", "F"), "I": ("H", "G")}
PAYROLL_DAYS, TAX_DAYS, LOSSES = "Empresa!$C$67", "Empresa!$C$68", "Empresa!$C$69"
FROM_CASH = 'Empresa!$C$63="Fluxo de caixa"'
LONG_DIVIDENDS = 66  # linha da aba BP
NO_LEASE_DEPRECIATION, NO_LOSS_KIND = 64, 65  # linhas da aba DFCIndireta
NORMAL_PAYROLL, LATE_PAYROLL, NORMAL_TAX, LATE_TAX, LATE_TAX_SHARE = 67, 68, 69, 70, 71  # linhas da aba FluxoCaixa


def swap(sheet: Worksheet, address: str, old: str, new: str) -> None:
    """Troca um trecho que aparece uma única vez na fórmula."""
    cell = sheet[address]
    if cell.value.count(old) != 1:
        raise ValueError(f"{sheet.title}!{address} não tem o conteúdo esperado do v1.12: {old}")
    cell.value = cell.value.replace(old, new)


def company_fields(sheet: Worksheet) -> None:
    rows = {
        67: ("Prazo normal para pagar salários (dias)", 60, "C57",
             "Só com a aba FluxoCaixa. Até este prazo, o saldo é capital de giro."),
        68: ("Prazo normal para pagar impostos (dias)", 30, "C57",
             "Só com a aba FluxoCaixa. Até este prazo, o saldo é capital de giro."),
        69: ("Perdas da DRE, linha 15 (1 = crédito de clientes, 0 = baixa de ativos)", None, "C62",
             "Só na DFC montada pelo programa. Perda com clientes já está em contas a receber; baixa de ativos não é capex."),
    }
    for row, (text, value, style, note) in rows.items():
        add(sheet, f"B{row}", text, "B62")
        add(sheet, f"C{row}", value, style)
        add(sheet, f"D{row}", note, "D62")
    validate(sheet, "C69", "0,1")
    for row, name, limit in ((61, "salários", 67), (62, "impostos", 68)):
        replace(
            sheet, f"D{row}",
            f"Só se a aba FluxoCaixa mostrar {name} acima do prazo normal. 0 = o saldo inteiro vai para a dívida líquida.",
            f"Só se a aba FluxoCaixa mostrar {name} acima do prazo normal (linha {limit}). "
            "0 = a parte acima do prazo vai para a dívida líquida; o nível normal fica no giro.",
        )


def long_term_dividends(book: openpyxl.Workbook) -> None:
    """Dividendo declarado e não pago é financiamento, mesmo quando vence depois de um ano."""
    sheet, row = book["BP"], LONG_DIVIDENDS
    add(sheet, f"B{row}", "Dividendos e JCP a pagar no longo prazo, incluídos em outros passivos não circulantes", "B65")
    for column in "CDEFGH":
        add(sheet, f"{column}{row}", None, f"{column}65")
    add(sheet, f"L{row}", "DIVLP", "L65")

    catalog, last = book["Catalogo"], 91
    values = ("DIVLP", sheet[f"B{row}"].value, "BP", None, "Nota de dividendos. É só o detalhe: o valor continua em OPNC")
    for column, value in zip("BCDEF", values):
        add(catalog, f"{column}{last + 1}", value, f"{column}{last}")
    book.defined_names["CodigosCatalogo"] = DefinedName("CodigosCatalogo", attr_text=f"Catalogo!$B$6:$B${last + 1}")
    mapping = book["Mapeamento"]
    for line in range(7, 507):
        swap(mapping, f"I{line}", f"Catalogo!$C$6:$C${last}", f"Catalogo!$C$6:$C${last + 1}")
        swap(mapping, f"I{line}", f"Catalogo!$B$6:$B${last}", f"Catalogo!$B$6:$B${last + 1}")

    for column, (end, start) in PERIODS.items():
        change = f"BP!{end}{row}-BP!{start}{row}"
        other = f"BP!{end}49-BP!{start}49"
        swap(book["DFCIndireta"], f"{column}18", other, f"{other}-({change})")
        short = f"BP!{end}38-BP!{start}38"
        swap(book["DFCIndireta"], f"{column}38", short, f"{short}+{change}")


def losses_and_leases(book: openpyxl.Workbook) -> None:
    sheet = book["DFCIndireta"]
    texts = {
        NO_LEASE_DEPRECIATION: "Falta a depreciação de direito de uso (aba DRE, linha 35)",
        NO_LOSS_KIND: "Falta dizer o que são as perdas da DRE (aba Empresa, linha 69)",
    }
    for row, text in texts.items():
        add(sheet, f"B{row}", text, "B61")
    for column, (end, start) in PERIODS.items():
        for row in (14, 24):
            swap(sheet, f"{column}{row}", f"-DRE!{column}15", f"-IF({LOSSES}=1,0,DRE!{column}15)")
        ready = f"{column}$56=1"
        add(
            sheet, f"{column}{NO_LEASE_DEPRECIATION}",
            f'=IF(AND({ready},SUM(BP!{end}24,BP!{start}24)<>0,DRE!{column}35=""),1,0)', f"{column}61",
        )
        add(
            sheet, f"{column}{NO_LOSS_KIND}",
            f'=IF(AND({ready},DRE!{column}15<>0,{LOSSES}=""),1,0)', f"{column}61",
        )
    replace(sheet, "C62", "=SUM(D60:I61)", f"=SUM(D60:I61)+SUM(D{NO_LEASE_DEPRECIATION}:I{NO_LOSS_KIND})")
    swap(
        sheet, "B3", "D&A e arrendamentos: digite na aba DFC.",
        "D&A e pagamento de arrendamentos: digite na aba DFC. Depreciação de direito de uso: aba DRE, linha 35.",
    )


def normal_level_and_late_part(book: openpyxl.Workbook) -> None:
    """Separa o saldo de salários e de impostos entre o nível normal e o que passou do prazo."""
    sheet = book["FluxoCaixa"]
    note = sheet["D9"].value
    replace(sheet, "B9", "Prazo normal para pagar salários e impostos (dias)", "Prazo normal para pagar salários (dias)")
    replace(sheet, "C9", 60, f"={PAYROLL_DAYS}")
    sheet["C9"]._style = copy(sheet["C53"]._style)  # verde: vínculo com outra aba
    sheet["C9"].number_format = "General"
    replace(sheet, "D9", note, "Vem da aba Empresa. Saldo acima deste prazo vira pergunta na ficha: capital de giro ou dívida?")
    add(sheet, "B10", "Prazo normal para pagar impostos (dias)", "B9")
    add(sheet, "C10", f"={TAX_DAYS}", "C9")
    add(sheet, "D10", "Vem da aba Empresa.", "D9")

    lines = {
        66: "SALÁRIOS E IMPOSTOS A PAGAR: NÍVEL NORMAL E PARTE EM ATRASO (positivo = a empresa deve)",
        NORMAL_PAYROLL: "Salários e encargos: até o prazo normal (capital de giro)",
        LATE_PAYROLL: "Salários e encargos: acima do prazo",
        NORMAL_TAX: "Impostos, com IR/CSLL: até o prazo normal (capital de giro)",
        LATE_TAX: "Impostos, com IR/CSLL: acima do prazo",
        LATE_TAX_SHARE: "Parte dos impostos a pagar que está acima do prazo",
    }
    for row, text in lines.items():
        add(sheet, f"B{row}", text, "B42" if row == 66 else "B43")
    for column in "CDEFGH":
        add(sheet, f"{column}66", None, f"{column}42")
        year = "G" if column == "H" else column  # na data-base, a despesa é a do último exercício, como nas linhas 43 e 44
        owed = f"(-MIN({column}34,0)-MIN({column}39,0))"
        formulas = {
            NORMAL_PAYROLL: f"=MIN(-MIN({column}37,0),MAX(-{year}15,0)/Empresa!$C$21*$C$9)",
            LATE_PAYROLL: f"=-MIN({column}37,0)-{column}{NORMAL_PAYROLL}",
            NORMAL_TAX: f"=MIN({owed},MAX(-({year}13+{year}21-{year}22),0)/Empresa!$C$21*$C$10)",
            LATE_TAX: f"={owed}-{column}{NORMAL_TAX}",
            LATE_TAX_SHARE: f"=IF({owed}=0,0,{column}{LATE_TAX}/{owed})",
        }
        for row, formula in formulas.items():
            add(sheet, f"{column}{row}", formula, f"{column}33")
        sheet[f"{column}{LATE_TAX_SHARE}"].number_format = "0.0%"

    def as_debt(cell: str) -> str:
        return f"AND({FROM_CASH},ISNUMBER({cell}),{cell}=0)"

    payroll, tax = as_debt("Empresa!$C$61"), as_debt("Empresa!$C$62")
    for column in "CDEFGH":
        book_giro = book["CapGiro"]
        swap(
            book_giro, f"{column}17", f"IF({payroll},0,-MIN(FluxoCaixa!{column}37,0))",
            f"-MIN(FluxoCaixa!{column}37,0)-IF({payroll},FluxoCaixa!{column}{LATE_PAYROLL},0)",
        )
        for row, source in ((18, 34), (19, 39)):
            swap(
                book_giro, f"{column}{row}", f"IF({tax},0,-MIN(FluxoCaixa!{column}{source},0))",
                f"-MIN(FluxoCaixa!{column}{source},0)*(1-IF({tax},FluxoCaixa!{column}{LATE_TAX_SHARE},0))",
            )
        debt = book["DivLiquida"]
        swap(debt, f"{column}13", f"-MIN(FluxoCaixa!{column}37,0)", f"FluxoCaixa!{column}{LATE_PAYROLL}")
        swap(
            debt, f"{column}13", f"-MIN(FluxoCaixa!{column}34,0)-MIN(FluxoCaixa!{column}39,0)",
            f"FluxoCaixa!{column}{LATE_TAX}",
        )
    swap(book["Checagens"], "D31", "FluxoCaixa!$H$44>FluxoCaixa!$C$9", "FluxoCaixa!$H$44>FluxoCaixa!$C$10")


def main() -> None:
    book = openpyxl.load_workbook(SOURCE)
    company_fields(book["Empresa"])
    long_term_dividends(book)
    losses_and_leases(book)
    normal_level_and_late_part(book)
    replace(book["LEIAME"], "C30", "v1.12 — dezembro/2026.", "v1.13 — dezembro/2026.")
    book.save(TARGET)
    restore_chart(SOURCE, TARGET)
    print(f"Gravado: {TARGET.name}")


if __name__ == "__main__":
    main()
