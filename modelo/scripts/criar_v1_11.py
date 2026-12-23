"""Cria o modelo v1.11 a partir do v1.10. O v1.10 é só lido, nunca alterado.

Uso: uv run python modelo/scripts/criar_v1_11.py

O que muda, tudo para a empresa que não tem balanço:
1. Aba nova FluxoCaixa: o capital de giro é reconstruído conta a conta por competência (DRE)
   menos caixa (fluxo de caixa), acumulado. A prova é a DFC fechar com o caixa em todos os anos.
2. Aba Empresa: prazos médios (quando também não há fluxo de caixa), salários e impostos em
   atraso (giro ou dívida), origem do capital de giro e aviso de informação reduzida.
3. CapGiro, Projecao e DivLiquida leem o giro da origem certa. Com balanço, nada muda.
4. Checagens 23 a 25.
"""

from copy import copy
from pathlib import Path

import openpyxl
from criar_v1_7 import add, replace, restore_chart
from criar_v1_10 import validate
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.worksheet import Worksheet

FOLDER = Path(__file__).resolve().parent.parent
SOURCE = FOLDER / "Modelo_Padrao_Valuation_IB_v1.10.xlsx"
TARGET = FOLDER / "Modelo_Padrao_Valuation_IB_v1.11.xlsx"

YEARS = "CDEFG"
FLOWS = YEARS + "I"  # anos completos e o acumulado do ano corrente
BALANCES = YEARS + "H"  # anos completos e a data-base

BALANCE_SHEET, CASH_FLOW, CASH_BOOK = "Empresa!$C$35", "Empresa!$C$36", "Empresa!$C$52"
INCOME_STATEMENT, CURRENT_YEAR = "Empresa!$C$51", "Empresa!$C$54"
DAYS = "Empresa!$C$21"
RECEIVABLE_DAYS, INVENTORY_DAYS, PAYABLE_DAYS, OTHER_SHARE = (f"Empresa!$C${row}" for row in range(57, 61))
PAYROLL_CHOICE, TAX_CHOICE = "Empresa!$C$61", "Empresa!$C$62"
ORIGIN, INFORMATION = "Empresa!$C$63", "Empresa!$C$64"
FROM_CASH, FROM_DAYS = f'{ORIGIN}="Fluxo de caixa"', f'{ORIGIN}="Prazos médios"'
PAYROLL_IS_DEBT = f"AND({FROM_CASH},ISNUMBER({PAYROLL_CHOICE}),{PAYROLL_CHOICE}=0)"
TAX_IS_DEBT = f"AND({FROM_CASH},ISNUMBER({TAX_CHOICE}),{TAX_CHOICE}=0)"
ASK_CASH = "informar o caixa"


def is_zero(cell: str) -> str:
    """Só o zero digitado vale como 'não'; célula vazia continua pendente."""
    return f"AND(ISNUMBER({cell}),{cell}=0)"


def company_fields(sheet: Worksheet) -> None:
    rows = {
        56: ("Capital de giro sem balanço", None, None, None),
        57: ("Prazo médio de recebimento (dias)", None, "C21",
             "Linhas 57 a 60: só para empresa sem balanço e sem fluxo de caixa. Giro = prazo × receita (ou CPV) ÷ dias."),
        58: ("Prazo médio de estocagem (dias)", None, "C21", "Sobre o CPV. Se não houver estoque, digite 0."),
        59: ("Prazo médio de pagamento (dias)", None, "C21", "Sobre o CPV."),
        60: ("Outros itens de capital de giro (% da receita)", None, "C13",
             "Salários, impostos e outros, líquidos. Negativo = a empresa deve mais do que tem a receber."),
        61: ("Salários em atraso (1 = capital de giro, 0 = dívida)", None, "C14",
             "Só se a aba FluxoCaixa mostrar salários acima do prazo normal. 0 = o saldo inteiro vai para a dívida líquida."),
        62: ("Impostos em atraso (1 = capital de giro, 0 = dívida)", None, "C14",
             "Só se a aba FluxoCaixa mostrar impostos acima do prazo normal. 0 = o saldo inteiro vai para a dívida líquida."),
    }
    for row, (name, value, style, note) in rows.items():
        if style is None:
            add(sheet, f"B{row}", name, "B26")
            continue
        add(sheet, f"B{row}", name, "B14")
        sheet[f"C{row}"]._style = copy(sheet[style]._style)
        sheet[f"C{row}"].value = value
        add(sheet, f"D{row}", note, "D14")
    validate(sheet, "C61:C62", "0,1")

    calculated = {
        63: ("Origem do capital de giro",
             f'=IF(NOT(ISNUMBER({BALANCE_SHEET})),"",IF({BALANCE_SHEET}<>0,"Balanço",'
             f'IF(AND(ISNUMBER({CASH_BOOK}),{CASH_BOOK}=1),"Fluxo de caixa",'
             f'IF(COUNT(Empresa!$C$57:$C$60)>0,"Prazos médios","Saldos digitados"))))',
             "Calculada. Sem balanço: aba FluxoCaixa; senão, prazos médios; senão, saldos digitados na aba BP."),
        64: ("Informação completa ou reduzida", '=IF(D64="","Completa","Reduzida")',
             f'=IF({is_zero(INCOME_STATEMENT)},"Sem DRE: só a projeção da gestão. ","")'
             f'&IF({is_zero(BALANCE_SHEET)},"Sem balanço: caixa e dívida digitados pelo analista; capital de giro "'
             f'&IF({FROM_CASH},"reconstruído por DRE − caixa",IF({FROM_DAYS},"por prazos médios","digitado pelo analista"))&". ","")'
             f'&IF({is_zero(CASH_FLOW)},"Sem DFC. ","")'
             f'&IF(AND({is_zero(CURRENT_YEAR)},Empresa!$C$11>DATE(Empresa!$C$10,12,31)),'
             f'"Sem o realizado do ano: LTM = último exercício completo. ","")'),
    }
    for row, (name, formula, note) in calculated.items():
        add(sheet, f"B{row}", name, "B14")
        add(sheet, f"C{row}", formula, "C31")
        sheet[f"C{row}"].font = copy(sheet["B14"].font)
        sheet[f"C{row}"].number_format = "General"
        add(sheet, f"D{row}", note, "D14")
    sheet["D35"].value = (
        "0 = checagens do balanço ficam SEM DADOS. Digite o caixa e a dívida na aba BP; "
        "o giro vem da aba FluxoCaixa ou das linhas 57 a 60."
    )
    sheet["D52"].value = "Controle de entradas e saídas da empresa (aba FluxoCaixa). É diferente da DFC."


def cash_book(book: openpyxl.Workbook) -> None:
    """Aba nova, com a largura, os cabeçalhos e os formatos da DFC."""
    model = book["DFC"]
    sheet = book.copy_worksheet(model)
    sheet.title = "FluxoCaixa"
    book.move_sheet(sheet, offset=book.sheetnames.index("DFC") + 1 - book.sheetnames.index("FluxoCaixa"))
    for row in sheet.iter_rows(min_row=6):
        for cell in row:
            cell.value, cell._style = None, copy(model["K9"]._style)
    sheet.freeze_panes = "C6"
    sheet.sheet_properties.tabColor = copy(model.sheet_properties.tabColor)
    for name, dimension in model.column_dimensions.items():
        sheet.column_dimensions[name].width = dimension.width
    sheet["B1"] = "FLUXO DE CAIXA DA EMPRESA E CAPITAL DE GIRO RECONSTRUÍDO"
    sheet["B3"] = (
        "Para empresa sem balanço. Saldo de cada conta = competência (DRE) − caixa (fluxo de caixa), "
        "acumulado. Receitas e recebimentos positivos; custos e pagamentos negativos."
    )
    sheet["H5"], sheet["I4"], sheet["J4"] = "Data-base", None, None
    sheet["J5"] = '="Saldo em "&(Empresa!$C$10-5)'

    styles = {"input": "C9", "link": "C8", "formula": "H9", "total": "C21", "check": "C48"}

    def title(row: int, text: str) -> None:
        for column in "BCDEFGHIJ":
            sheet[f"{column}{row}"]._style = copy(model["B7" if column == "B" else "C7"]._style)
        sheet[f"B{row}"] = text

    def line(row: int, text: str, kind: str, cells: dict[str, str | None]) -> None:
        sheet[f"B{row}"] = text
        sheet[f"B{row}"]._style = copy(model["B21" if kind == "total" else "B9"]._style)
        for column, value in cells.items():
            sheet[f"{column}{row}"] = value
            sheet[f"{column}{row}"]._style = copy(model[styles[kind]]._style)

    def fill(columns: str, template: str) -> dict[str, str]:
        """{c} = a própria coluna; {p} = a coluna do período anterior."""
        before = dict(zip("DEFGHI", "CDEFGG"))
        return {c: template.format(c=c, p=before.get(c, "")) for c in columns}

    empty = {column: None for column in FLOWS}

    title(7, "PARÂMETROS")
    line(8, "O fluxo de caixa cobre a empresa desde o início? (1 = sim, 0 = não)", "input", {"C": None})
    line(9, "Prazo normal para pagar salários e impostos (dias)", "input", {"C": 60})
    for row in (8, 9):
        sheet[f"C{row}"]._style = copy(book["Empresa"]["C14"]._style)
    validate(sheet, "C8", "0,1")
    note = copy(model["J4"]._style)
    sheet["D8"], sheet["D8"]._style = "0 = digite na coluna J os saldos do fim do ano anterior ao primeiro da tabela.", note
    sheet["D9"], sheet["D9"]._style = "Saldo acima deste prazo vira pergunta na ficha: capital de giro ou dívida?", note

    title(11, "COMPETÊNCIA (DRE DA EMPRESA, SEM DEPRECIAÇÃO)")
    for row, text in {
        12: "Vendas e serviços (receita bruta)",
        13: "(−) Impostos sobre vendas e outros tributos, sem IR/CSLL",
        14: "(−) Fornecedores: custos e despesas, sem salários",
        15: "(−) Salários e encargos",
        16: "(±) Outras receitas e despesas operacionais",
        17: "(±) Linhas da DRE que não passam pelo fluxo de caixa (SPEs, outras empresas, provisões)",
    }.items():
        line(row, text, "input", empty)
    line(18, "EBITDA pela competência", "total", fill(FLOWS, "=SUM({c}12:{c}17)"))
    line(19, "EBITDA da DRE", "link", fill(FLOWS, "=DRE!{c}36"))
    line(20, "Checagem: competência − DRE → deve ser zero", "check",
         fill(FLOWS, '=IF(COUNT({c}12:{c}16,{c}24:{c}29)=0,"",{c}18-{c}19)'))
    line(21, "(−) IR/CSLL corrente (DRE)", "link", fill(FLOWS, "=DRE!{c}25"))

    title(23, "CAIXA (RECEBIMENTOS E PAGAMENTOS DA EMPRESA)")
    for row, text in {
        24: "(+) Recebimentos de clientes",
        25: "(−) Impostos sobre vendas e outros tributos pagos",
        26: "(−) Pagamentos a fornecedores",
        27: "(−) Salários e encargos pagos",
        28: "(±) Outros recebimentos e pagamentos operacionais",
        29: "(−) IR/CSLL pagos",
    }.items():
        line(row, text, "input", empty)
    line(30, "Caixa das operações", "total", fill(FLOWS, "=SUM({c}24:{c}29)"))

    title(32, "SALDOS RECONSTRUÍDOS (a receber +, a pagar −)")
    accounts = {  # linha do saldo: (nome, linha da competência, linha do caixa)
        33: ("Clientes", 12, 24),
        34: ("Impostos sobre vendas e outros tributos", 13, 25),
        35: ("Fornecedores, líquidos dos estoques", 14, 26),
        37: ("Salários e encargos", 15, 27),
        38: ("Outros", 16, 28),
        39: ("IR/CSLL", 21, 29),
    }
    for row, (text, accrual, cash) in accounts.items():
        cells = {"C": f"=IF({is_zero('$C$8')},$J{row},0)+C{accrual}-C{cash}"}
        cells |= fill("DEFG", f"={{p}}{row}+{{c}}{accrual}-{{c}}{cash}")
        cells["H"] = f"=G{row}+I{accrual}-I{cash}"
        line(row, text, "formula", cells)
        sheet[f"J{row}"]._style = copy(model["C9"]._style)
    line(36, "   Estoques contados pela empresa, se houver (separa estoque de fornecedor)", "input",
         {column: None for column in BALANCES})
    line(40, "Capital de giro reconstruído", "total",
         fill(BALANCES + "J", "=SUM({c}33:{c}35)+SUM({c}37:{c}39)"))

    title(42, "SALÁRIOS E IMPOSTOS EM ABERTO NA DATA-BASE (dias da despesa do último exercício)")
    line(43, "Salários e encargos", "formula",
         {"H": f"=IF(ROUND(H37,2)>=0,0,IFERROR(H37/G15*{DAYS},999))"})
    taxes = "(MIN(H34,0)+MIN(H39,0))"
    line(44, "Impostos, com IR/CSLL", "formula",
         {"H": f"=IF(ROUND({taxes},2)>=0,0,IFERROR({taxes}/(G13+G21)*{DAYS},999))"})

    title(46, "PROVA: A DFC FECHA COM O CAIXA EM TODOS OS ANOS")
    line(47, "EBITDA da DRE", "formula", fill(FLOWS, "={c}19"))
    line(48, "(−) Linhas que não passam pelo fluxo de caixa", "formula", fill(FLOWS, "=-{c}17"))
    line(49, "(−) IR/CSLL corrente", "formula", fill(FLOWS, "={c}21"))
    line(50, "(±) Variação do capital de giro (aumento = consumo de caixa)", "formula",
         {"C": f"=-(C40-IF({is_zero('$C$8')},J40,0))", **fill("DEFG", "=-({c}40-{p}40)"), "I": "=-(H40-G40)"})
    line(51, "Caixa das operações (método indireto)", "total", fill(FLOWS, "=SUM({c}47:{c}50)"))
    line(52, "(+) Receitas financeiras recebidas", "input", empty)
    line(53, "(−) Juros pagos no operacional (aba DFC, linha 19)", "link", fill(FLOWS, "=DFC!{c}19"))
    line(54, "(±) Investimentos: digite na aba DFC, linhas 24 a 30", "link", fill(FLOWS, "=DFC!{c}31"))
    line(55, "(±) Financiamentos e câmbio: digite na aba DFC, linhas 34 a 44", "link",
         fill(FLOWS, "=DFC!{c}41+DFC!{c}44"))
    line(56, "Aumento (redução) do caixa", "total", fill(FLOWS, "=SUM({c}51:{c}55)"))
    line(57, "Caixa no início (primeiro ano: aba DFC, linha 46)", "link",
         {"C": "=DFC!C46", **fill("DEFGI", "=BP!{p}8")})
    line(58, "Caixa no fim, calculado", "total", fill(FLOWS, "={c}57+{c}56"))
    line(59, "Caixa no fim, informado (aba BP, linha 8)", "link", {**fill(YEARS, "=BP!{c}8"), "I": "=BP!H8"})
    informed = {**{c: f"BP!{c}8" for c in YEARS}, "I": "BP!H8"}
    line(60, "Checagem: calculado − informado → deve ser zero", "check", {
        c: f'=IF(COUNT({c}12:{c}16,{c}24:{c}29)=0,"",IF({informed[c]}="","{ASK_CASH}",{c}58-{c}59))'
        for c in FLOWS
    })

    title(62, "CONFERÊNCIA (usada na checagem 23)")
    opening = "COUNT(J33:J35,J37:J39)"
    line(63, "Itens que faltam preencher", "formula", {"C": (
        f"=IF(ISNUMBER(C8),0,1)+IF(AND({is_zero('C8')},{opening}=0),1,0)"
        f"+IF(AND(ISNUMBER(C8),C8=1,{opening}>0),1,0)"
        "+IF(COUNT(G12:G16,G24:G29)=0,1,0)"
        f"+IF(AND({CURRENT_YEAR}=1,Empresa!$C$11>DATE(Empresa!$C$10,12,31),COUNT(I12:I16,I24:I29)=0),1,0)"
        f'+COUNTIF(C60:I60,"{ASK_CASH}")'
    )})
    line(64, "Soma das diferenças (R$ mil)", "formula", {"C": (
        '=SUMIF(C20:I20,">0")-SUMIF(C20:I20,"<0")+SUMIF(C60:I60,">0")-SUMIF(C60:I60,"<0")'
    )})


def working_capital(book: openpyxl.Workbook) -> None:
    """Cada linha do giro vem da origem escolhida; com balanço, da aba BP, como antes."""
    giro, forecast, debt = book["CapGiro"], book["Projecao"], book["DivLiquida"]
    for c in "CDEFGH":
        cash = {row: f"FluxoCaixa!{c}{row}" for row in range(33, 40)}
        revenue, costs = f"DRE!{c}8", f"-DRE!{c}9"
        inventory = f"IF(ISNUMBER({cash[36]}),{cash[36]},MAX({cash[35]},0))"
        sources = {  # linha: (pelo fluxo de caixa, por prazos médios)
            8: (f"MAX({cash[33]},0)", f"{revenue}*{RECEIVABLE_DAYS}/{DAYS}"),
            9: (inventory, f"{costs}*{INVENTORY_DAYS}/{DAYS}"),
            10: (f"MAX({cash[34]},0)+MAX({cash[39]},0)", "0"),
            11: ("0", "0"),
            12: (f"MAX({cash[37]},0)+MAX({cash[38]},0)+MAX({cash[35]}-{inventory},0)", f"MAX({revenue}*{OTHER_SHARE},0)"),
            15: (f"MAX({inventory}-{cash[35]},0)", f"{costs}*{PAYABLE_DAYS}/{DAYS}"),
            17: (f"IF({PAYROLL_IS_DEBT},0,-MIN({cash[37]},0))", "0"),
            18: (f"IF({TAX_IS_DEBT},0,-MIN({cash[34]},0))", "0"),
            19: (f"IF({TAX_IS_DEBT},0,-MIN({cash[39]},0))", "0"),
            20: (f"-MIN({cash[33]},0)", "0"),
            21: (f"-MIN({cash[38]},0)", f"-MIN({revenue}*{OTHER_SHARE},0)"),
        }
        balance_rows = dict(zip(sources, (10, 11, 12, 13, 14, 30, 35, 36, 37, 39, 40)))
        for row, (from_cash, from_days) in sources.items():
            old = f"BP!{c}{balance_rows[row]}"
            replace(giro, f"{c}{row}", f"={old}", f"=IF({FROM_CASH},{from_cash},IF({FROM_DAYS},{from_days},{old}))")
        replace(
            debt, f"{c}13", f"=SUM({c}8:{c}12)",
            f"=SUM({c}8:{c}12)+IF({PAYROLL_IS_DEBT},-MIN({cash[37]},0),0)"
            f"+IF({TAX_IS_DEBT},-MIN({cash[34]},0)-MIN({cash[39]},0),0)",
        )
    replace(
        debt, "B13", "Dívida bruta sem arrendamentos",
        f'=IF(OR({PAYROLL_IS_DEBT},{TAX_IS_DEBT}),"Dívida bruta sem arrendamentos, com salários ou impostos em atraso",'
        '"Dívida bruta sem arrendamentos")',
    )
    replace(forecast, "C23", "=BP!G10", "=CapGiro!G8")
    replace(forecast, "C24", "=BP!G11", "=CapGiro!G9")
    replace(forecast, "C25", "=-BP!G30", "=-CapGiro!G15")
    replace(
        giro, "B3",
        "Sem caixa, aplicações e dívida. O risco sacado fica fora (vai para a dívida, se escolhido na aba Empresa).",
        f'="Sem caixa, aplicações e dívida. O risco sacado fica fora (vai para a dívida, se escolhido na aba Empresa)."'
        f'&IF(OR({ORIGIN}="Balanço",{ORIGIN}=""),""," Origem dos saldos: "&LOWER({ORIGIN})&".")',
    )


def differences_without_document(book: openpyxl.Workbook) -> None:
    """Sem o documento, a linha de diferença do balanço ou da DFC fica vazia, em vez de um número sem sentido."""
    no_balance = is_zero(BALANCE_SHEET)
    no_cash_flow = f"OR({no_balance},{is_zero(CASH_FLOW)})"
    for name, row, columns, absent in (
        ("BP", 62, "CDEFGH", no_balance), ("BP", 74, "DEFG", no_balance), ("DFC", 48, "CDEFGH", no_cash_flow),
    ):
        for column in columns:
            cell = book[name][f"{column}{row}"]
            if not str(cell.value).startswith("="):
                raise ValueError(f"{name}!{column}{row} não tem a fórmula esperada do v1.10.")
            cell.value = f'=IF({absent},"",{cell.value[1:]})'


def reduced_information(book: openpyxl.Workbook) -> None:
    """O aviso aparece no subtítulo das abas de resultado; a lista fica em Empresa!D64."""
    subtitle = '=Empresa!$C$4&"  ·  "&Empresa!$C$12'
    for name in ("Projecao", "DCF", "Sensibilidade", "Comps", "Transacoes", "FootballField", "Pitchbook"):
        replace(
            book[name], "B2", subtitle,
            f'{subtitle}&IF({INFORMATION}="Reduzida","  ·  INFORMAÇÃO REDUZIDA (ver aba Empresa, linha 64)","")',
        )


def checks(sheet: Worksheet) -> None:
    overdue = "FluxoCaixa!$C$9"
    rows = {
        30: (
            23,
            "Capital de giro com origem definida e, sem balanço, DFC fechando com o caixa em todos os anos",
            f"=IF({FROM_CASH},FluxoCaixa!$C$64,IF({FROM_DAYS},COUNTBLANK(Empresa!$C$57:$C$60),"
            f'IF({ORIGIN}="Saldos digitados",IF(COUNT(BP!$G$10,BP!$G$11,BP!$G$30)=0,1,0),0)))',
            5,
            f'=IF({FROM_CASH},IF(FluxoCaixa!$C$63>0,"PENDENTE",IF(D30<=E30,"OK","ERRO")),IF(D30=0,"OK","PENDENTE"))',
            "Aba FluxoCaixa: conferir as linhas 20 e 60. A competência precisa somar o EBITDA da DRE, e o caixa "
            "calculado precisa bater com o informado. Sem fluxo de caixa, preencher os prazos médios na ficha.",
        ),
        31: (
            24,
            "Salários e impostos em atraso classificados: capital de giro ou dívida",
            f"=IF({FROM_CASH},IF(AND(FluxoCaixa!$H$43>{overdue},{PAYROLL_CHOICE}=\"\"),1,0)"
            f"+IF(AND(FluxoCaixa!$H$44>{overdue},{TAX_CHOICE}=\"\"),1,0),0)",
            0,
            '=IF(D31<=E31,"OK","PENDENTE")',
            "O saldo a pagar passa do prazo normal. Definir na ficha se é capital de giro ou dívida.",
        ),
        32: (
            25,
            "Informação completa: nenhum documento faltou",
            f'=IF({INFORMATION}="Reduzida",1,0)',
            0,
            '=IF(D32<=E32,"OK","ALERTA")',
            "O valuation sai com o aviso de informação reduzida. A lista do que foi suprido está em Empresa!D64.",
        ),
    }
    for row, values in rows.items():
        for column, value in zip("BCDEFG", values):
            add(sheet, f"{column}{row}", value, f"{column}22")
        sheet.row_dimensions[row].height = 24
    replace(sheet, "D4", '=COUNTIF(F8:F29,"ERRO")', '=COUNTIF(F8:F32,"ERRO")')
    replace(sheet, "D5", '=COUNTIF(F8:F29,"ALERTA")', '=COUNTIF(F8:F32,"ALERTA")')
    colors = [rule for rules in sheet.conditional_formatting._cf_rules.values() for rule in rules]
    sheet.conditional_formatting = ConditionalFormattingList()
    for rule in colors:
        sheet.conditional_formatting.add("F8:F32", rule)


def readme(sheet: Worksheet) -> None:
    replace(sheet, "C30", "v1.10 — dezembro/2026.", "v1.11 — dezembro/2026.")
    for column, text in {
        "B": "FluxoCaixa",
        "C": "Empresa sem balanço: fluxo de caixa da empresa e capital de giro reconstruído (competência − caixa)",
    }.items():
        add(sheet, f"{column}54", text, f"{column}53")


def main() -> None:
    book = openpyxl.load_workbook(SOURCE)
    company_fields(book["Empresa"])
    cash_book(book)
    working_capital(book)
    differences_without_document(book)
    reduced_information(book)
    checks(book["Checagens"])
    readme(book["LEIAME"])
    book.save(TARGET)
    restore_chart(SOURCE, TARGET)
    print(f"Gravado: {TARGET.name}")


if __name__ == "__main__":
    main()
