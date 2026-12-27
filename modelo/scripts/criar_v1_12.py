"""Cria o modelo v1.12 a partir do v1.11. O v1.11 é só lido, nunca alterado.

Uso: uv run python modelo/scripts/criar_v1_12.py

O que muda para a empresa que tem balanço e não tem DFC:
1. Aba nova DFCIndireta: a DFC montada pelo método indireto, com dois balanços e a DRE.
   Mesmas linhas da aba DFC. A diferença de caixa é o movimento do PL que ninguém explicou.
2. Aba Empresa: origem da DFC (linha 65).
3. Indicadores, Projecao e a checagem 2 leem a DFC da origem certa. Com DFC, nada muda.

O que muda para a empresa sem balanço (aba FluxoCaixa):
4. IR/CSLL de SPEs e outras empresas em linha própria (22), fora do capital de giro. Regra: a DRE e o
   caixa usam o mesmo perímetro; o que não passa pelo caixa enviado pela empresa fica fora dos dois lados.
5. Pergunta na aba Empresa (linha 66) e checagem 26: a DRE inclui SPEs e nenhuma linha foi marcada.
"""

from copy import copy
from pathlib import Path

import openpyxl
from criar_v1_7 import add, replace, restore_chart
from criar_v1_10 import validate
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.worksheet import Worksheet

FOLDER = Path(__file__).resolve().parent.parent
SOURCE = FOLDER / "Modelo_Padrao_Valuation_IB_v1.11.xlsx"
TARGET = FOLDER / "Modelo_Padrao_Valuation_IB_v1.12.xlsx"

NAME = "DFCIndireta"
ORIGIN = "Empresa!$C$65"
INDIRECT = f'{ORIGIN}="Método indireto"'
SUPPLIER_FINANCE_IS_DEBT = "Empresa!$C$15=1"
YEAR_END = "DATE(Empresa!$C$10,12,31)"
HAS_CURRENT_YEAR = f"AND(Empresa!$C$54=1,Empresa!$C$11>{YEAR_END})"

# Coluna do fluxo: (balanço do fim, balanço do início).
PERIODS = {"D": ("D", "C"), "E": ("E", "D"), "F": ("F", "E"), "G": ("G", "F"), "I": ("H", "G")}
READY, DIVIDENDS, CAPITAL, OTHER_EQUITY = 56, 57, 58, 59
NO_DEPRECIATION, NO_LEASES, MISSING, DIFFERENCE = 60, 61, 62, 63


def company_fields(sheet: Worksheet) -> None:
    add(sheet, "B65", "Origem da DFC", "B64")
    add(
        sheet, "C65",
        '=IF(NOT(ISNUMBER(Empresa!$C$36)),"",IF(Empresa!$C$36<>0,"DFC da empresa",'
        'IF(Empresa!$C$63="Balanço",IF(AND(BP!$F$27<>0,BP!$G$27<>0),"Método indireto","Sem DFC"),'
        'IF(Empresa!$C$63="Fluxo de caixa","Fluxo de caixa","Sem DFC"))))',
        "C64",
    )
    add(
        sheet, "D65",
        "Calculada. Sem DFC e com dois balanços: o modelo monta a DFC na aba DFCIndireta.",
        "D63",
    )
    sheet["D36"].value = (
        "0 = com dois balanços, o modelo monta a DFC pelo método indireto (aba DFCIndireta). "
        "Sem eles, a checagem do caixa final fica SEM DADOS."
    )
    old = 'IF(AND(ISNUMBER(Empresa!$C$36),Empresa!$C$36=0),"Sem DFC. ","")'
    if old not in sheet["D64"].value:
        raise ValueError("Empresa!D64 não tem o conteúdo esperado do v1.11.")
    sheet["D64"].value = sheet["D64"].value.replace(old, (
        f'IF(AND(ISNUMBER(Empresa!$C$36),Empresa!$C$36=0),IF({INDIRECT},'
        '"DFC montada pelo programa: dois balanços e a DRE. ","Sem DFC. "),"")'
    ))


def indirect_cash_flow(book: openpyxl.Workbook) -> None:
    """Copia a aba DFC (mesmas linhas, larguras e formatos) e troca o que era digitado por fórmulas."""
    model = book["DFC"]
    sheet = book.copy_worksheet(model)
    sheet.title = NAME
    book.move_sheet(sheet, offset=book.sheetnames.index("DFC") + 1 - book.sheetnames.index(NAME))
    sheet.freeze_panes = "C6"
    for name, dimension in model.column_dimensions.items():
        sheet.column_dimensions[name].width = dimension.width

    sheet["B1"] = "DFC MONTADA PELO MÉTODO INDIRETO"
    sheet["B3"] = (
        "Para empresa com balanço e sem DFC. Cada linha sai da DRE e da variação entre dois balanços. "
        "O primeiro ano fica vazio, porque falta o balanço anterior. D&A e arrendamentos: digite na aba DFC."
    )
    for address in ("H6", "I4", "J4", "J5"):
        sheet[address] = None
    for row in range(8, 54):
        for column in "CDEFGHIJ":
            sheet[f"{column}{row}"] = None

    names = {
        9: "(+) Depreciação e amortização (digite na aba DFC, linha 9)",
        11: "(±) Resultado na venda de ativos (sem separação: fica no capex)",
        13: "(+) Despesas financeiras, somadas de volta",
        14: "(±) Provisões, impairment e outros movimentos do PL sem efeito no caixa",
        18: "(±) Variação de outros ativos e passivos operacionais, com o IR corrente somado de volta",
        19: "(−) Despesas financeiras pagas, sem os juros de arrendamento",
        20: "(−) IR/CSLL pagos (despesa corrente e variação do saldo a pagar)",
        24: "(−) Capex: imobilizado e intangível, líquido de vendas",
        25: "(−) Intangível (somado na linha acima)",
        26: "(−) Aquisições de empresas (sem separação)",
        27: "(+) Venda de ativos (somada no capex)",
        29: "(±) Coligadas: dividendos recebidos menos aportes",
        34: "(±) Empréstimos e debêntures: captação menos amortização",
        35: "(−) Amortização (somada na linha acima)",
        36: "(−) Juros pagos (somados no operacional, linha 19)",
        37: "(−) Pagamento de arrendamentos (digite na aba DFC, linha 37)",
        38: "(−) Dividendos e JCP pagos (declarados e variação do saldo a pagar)",
        39: "(±) Aumento ou redução de capital",
        40: "(±) Risco sacado, quando entra na dívida",
        44: "(±) Variação cambial sobre o caixa (sem separação)",
        53: "Despesas financeiras pagas",
    }
    for row, text in names.items():
        sheet[f"B{row}"] = text

    def style(column: str, row: int, model_cell: str) -> None:
        sheet[f"{column}{row}"]._style = copy(model[model_cell]._style)

    links = {8, 9, 10, 12, 13, 37, 46}  # só trazem um número de outra aba
    totals = {21, 31, 41, 45, 47, 48, 51, 52, 53}
    for column, (end, start) in PERIODS.items():
        def change(*rows: int) -> str:
            return "(" + "+".join(f"BP!{end}{row}-BP!{start}{row}" for row in rows) + ")"

        dre = lambda row: f"DRE!{column}{row}"  # noqa: E731
        depreciation, lease_paid = f"DFC!{column}9", f"DFC!{column}37"
        equity = {70: DIVIDENDS, 71: CAPITAL, 72: OTHER_EQUITY}
        moved = lambda row: f"{column}{equity[row]}" if column == "I" else f"BP!{column}{row}"  # noqa: E731
        # Pagamento = principal + juros. O que não é explicado por contratos novos e pelo saldo é juro.
        lease_interest = f"({change(34, 46)}-{lease_paid}-{change(24)}-{dre(35)})"
        formulas = {
            8: dre(29),
            9: depreciation,
            10: f"-{dre(17)}",
            12: f"-{dre(26)}",
            13: f"-{dre(22)}",
            14: f"{change(48)}-{dre(15)}+{moved(72)}",
            15: f"-{change(10)}",
            16: f"-{change(11)}",
            17: f"{change(30)}+IF({SUPPLIER_FINANCE_IS_DEBT},0,{change(31)})",
            18: f"-{dre(25)}-{change(12, 13, 14, 20, 21)}+{change(35, 36, 39, 40, 49)}"
                f"-{change(19)}+{change(47)}+{dre(26)}",
            19: f"{dre(22)}+{lease_interest}",
            20: f"{dre(25)}+{change(37)}",
            21: f"SUM({column}8:{column}20)",
            24: f"-({change(23, 25)}+{depreciation}-{dre(35)}-{dre(15)})",
            28: f"-{change(9, 18)}",
            29: f"-{change(22)}+{dre(17)}",
            31: f"SUM({column}24:{column}30)",
            34: change(32, 33, 44, 45),
            37: lease_paid,
            38: f"{moved(70)}+{change(38)}",
            39: moved(71),
            40: f"IF({SUPPLIER_FINANCE_IS_DEBT},{change(31)},0)",
            41: f"SUM({column}34:{column}40)",
            45: f"{column}21+{column}31+{column}41",
            46: f"BP!{start}8",
            47: f"{column}46+{column}45",
            48: f"{column}47-BP!{end}8",
            51: f"{column}24",
            52: f"{column}21+{column}51",
            53: f"{column}19",
        }
        for row, formula in formulas.items():
            sheet[f"{column}{row}"] = f'=IF({column}${READY}=1,{formula},"")'
            if row not in totals:
                style(column, row, "C8" if row in links else "H9")
        for row in totals:  # a coluna I da DFC não tem todas as linhas de fechamento
            style(column, row, f"G{row}")
    for row in formulas:
        sheet[f"C{row}"] = '=""'  # vazio de propósito: célula sem nada viraria zero nos indicadores
        sheet[f"H{row}"] = f'=IF(H${READY}=1,G{row},"")'
    for row in (11, 25, 26, 27, 30, 35, 36, 44):  # sem número: não fica azul, para ninguém digitar aqui
        for column in "DEFGI":
            style(column, row, "H9")
    for row in range(8, 54):
        for column in "CJ":
            style(column, row, "K9")

    for column in "BCDEFGHIJ":
        style(column, 55, "B7" if column == "B" else "C7")
    sheet["B55"] = "CONFERÊNCIA E MOVIMENTOS DO PL NO ANO CORRENTE"
    lines = {
        READY: "Há dois balanços para montar o período? (1 = sim)",
        DIVIDENDS: "(−) Dividendos e JCP declarados no ano corrente (digite, negativo)",
        CAPITAL: "(±) Aumento ou redução de capital no ano corrente (digite)",
        OTHER_EQUITY: "(±) Outros movimentos do PL no ano corrente (digite)",
        NO_DEPRECIATION: "Falta a D&A (aba DFC, linha 9)",
        NO_LEASES: "Falta o pagamento de arrendamentos (aba DFC, linha 37)",
        MISSING: "Itens que faltam preencher",
        DIFFERENCE: "Soma das diferenças de caixa (R$ mil)",
    }
    for row, text in lines.items():
        sheet[f"B{row}"] = text
        style("B", row, "B9")
    for column, (end, start) in PERIODS.items():
        both = f"{INDIRECT},BP!{start}27<>0,BP!{end}27<>0"
        if column == "I":
            both += f",{HAS_CURRENT_YEAR}"
        leases = f"BP!{end}24,BP!{end}34,BP!{end}46,BP!{start}24,BP!{start}34,BP!{start}46"
        cells = {
            READY: f"=IF(AND({both}),1,0)",
            NO_DEPRECIATION: f'=IF(AND({column}{READY}=1,DFC!{column}9=""),1,0)',
            NO_LEASES: f'=IF(AND({column}{READY}=1,SUM({leases})<>0,DFC!{column}37=""),1,0)',
        }
        for row, formula in cells.items():
            sheet[f"{column}{row}"] = formula
            style(column, row, "H9")
    for row in (DIVIDENDS, CAPITAL, OTHER_EQUITY):
        style("I", row, "C9")
    # LTM: só quando ele é o próprio último exercício. Com ano corrente, faltaria o balanço de um ano antes.
    sheet[f"H{READY}"] = f"=IF(AND(G{READY}=1,NOT({HAS_CURRENT_YEAR})),1,0)"
    sheet[f"C{MISSING}"] = f"=SUM(D{NO_DEPRECIATION}:I{NO_LEASES})"
    sheet[f"C{DIFFERENCE}"] = '=SUMIF(D48:G48,">0")-SUMIF(D48:G48,"<0")+SUMIF(I48,">0")-SUMIF(I48,"<0")'
    for address in (("H", READY), ("C", MISSING), ("C", DIFFERENCE)):
        style(*address, "H9")


def readers(book: openpyxl.Workbook) -> None:
    """Quem usa a DFC passa a ler a que existe. Sem nenhuma, o indicador fica vazio, em vez de zero."""
    ratios = book["Indicadores"]
    for column in "CDEFGH":
        operations = f"FluxoCaixa!{column}51" if column != "H" else '""'
        for row, source in ((17, 51), (18, 51), (21, 51), (22, 21), (26, 38)):
            cell, old = ratios[f"{column}{row}"], f"DFC!{column}{source}"
            if cell.value.count(old) != 1:
                raise ValueError(f"Indicadores!{column}{row} não tem o conteúdo esperado do v1.11.")
            from_cash = operations if row == 22 else old
            cell.value = cell.value.replace(old, (
                f'IF({ORIGIN}="Sem DFC","",IF({INDIRECT},{NAME}!{column}{source},'
                f'IF({ORIGIN}="Fluxo de caixa",{from_cash},{old})))'
                if row == 22
                else f'IF({ORIGIN}="Sem DFC","",IF({INDIRECT},{NAME}!{column}{source},{old}))'
            ))
    replace(book["Projecao"], "C18", "=DFC!G51", f"=IF({INDIRECT},{NAME}!G51,DFC!G51)")
    text = "R$ mil · demonstrações consolidadas · células azuis = dados digitados"
    replace(
        book["DFC"], "B3", text,
        f'="{text}"&IF({INDIRECT},"  ·  EMPRESA SEM DFC: veja a aba DFCIndireta. '
        'Aqui, digite só a D&A (linha 9) e os arrendamentos (linha 37).","")',
    )

    checks = book["Checagens"]
    old = checks["D9"].value
    checks["D9"].value = f"=IF({INDIRECT},{NAME}!$C${DIFFERENCE},{old[1:]})"
    replace(
        checks, "F9", '=IF(D9="","SEM DADOS",IF(D9<=E9,"OK","ERRO"))',
        f'=IF(AND({INDIRECT},{NAME}!$C${MISSING}>0),"PENDENTE",IF(D9="","SEM DADOS",IF(D9<=E9,"OK","ERRO")))',
    )
    replace(
        checks, "G9", "Conferir o caixa inicial, a variação cambial e se o caixa da DFC inclui aplicações.",
        "Conferir o caixa inicial, a variação cambial e se o caixa da DFC inclui aplicações. Na DFC montada pelo "
        "programa, a diferença é movimento do PL sem explicação: dividendos, aportes ou ajustes (BP, linhas 70 a 72).",
    )


def other_companies(book: openpyxl.Workbook) -> None:
    """O imposto das SPEs sai do giro: estava na DRE consolidada e não no fluxo de caixa da empresa."""
    sheet = book["FluxoCaixa"]
    replace(
        sheet, "B3",
        "Para empresa sem balanço. Saldo de cada conta = competência (DRE) − caixa (fluxo de caixa), "
        "acumulado. Receitas e recebimentos positivos; custos e pagamentos negativos.",
        "Para empresa sem balanço. Saldo de cada conta = competência (DRE) − caixa (fluxo de caixa), acumulado. "
        "Receitas positivas; custos e pagamentos negativos. SPEs e outras empresas ficam fora dos dois lados: "
        "linhas 17 e 22.",
    )
    add(sheet, "B22", "   do qual: IR/CSLL de SPEs e outras empresas, fora do fluxo de caixa (digite, negativo)", "B17")
    balance = {**{column: column for column in "CDEFG"}, "I": "H"}
    for column, end in balance.items():
        sheet[f"{column}22"]._style = copy(sheet[f"{column}17"]._style)
        cell, old = sheet[f"{end}39"], f"{column}21-{column}29"
        if cell.value.count(old) != 1:
            raise ValueError(f"FluxoCaixa!{end}39 não tem o conteúdo esperado do v1.11.")
        cell.value = cell.value.replace(old, f"{column}21-{column}22-{column}29")
        replace(sheet, f"{column}49", f"={column}21", f"={column}21-{column}22")
    if sheet["H44"].value.count("(G13+G21)") != 1:
        raise ValueError("FluxoCaixa!H44 não tem o conteúdo esperado do v1.11.")
    sheet["H44"].value = sheet["H44"].value.replace("(G13+G21)", "(G13+G21-G22)")
    replace(sheet, "B49", "(−) IR/CSLL corrente", "(−) IR/CSLL corrente, sem SPEs e outras empresas")

    company = book["Empresa"]
    add(company, "B66", "DRE inclui SPEs ou outras empresas fora do fluxo de caixa (1 = sim, 0 = não)", "B62")
    company["C66"]._style = copy(company["C62"]._style)
    add(
        company, "D66",
        "Só com a aba FluxoCaixa. 1 = digite nela o resultado dessas empresas (linha 17) e o IR/CSLL delas (linha 22).",
        "D62",
    )
    validate(company, "C66", "0,1")

    checks = book["Checagens"]
    from_cash, answer = 'Empresa!$C$63="Fluxo de caixa"', "Empresa!$C$66"
    result, tax = "FluxoCaixa!$C$17:$I$17", "FluxoCaixa!$C$22:$I$22"
    values = (
        26,
        "SPEs e outras empresas fora do capital de giro: mesmo perímetro na DRE e no caixa",
        # Sem nenhuma linha, 1. Com o resultado e sem o imposto, a quantidade de anos em que falta o imposto.
        f"=IF(AND({from_cash},ISNUMBER({answer}),{answer}=1),"
        f'IF(COUNT({result},{tax})=0,1,SUMPRODUCT(({result}<>0)*({tax}=""))),0)',
        0,
        f'=IF(AND({from_cash},{answer}=""),"PENDENTE",IF(D33<=E33,"OK","ALERTA"))',
        "A DRE inclui SPEs ou outras empresas. Digite na aba FluxoCaixa o resultado delas (linha 17) e o IR/CSLL "
        "delas (linha 22; sem imposto, digite 0). Sem isso, elas entram no capital de giro.",
    )
    for column, value in zip("BCDEFG", values):
        add(checks, f"{column}33", value, f"{column}32")
    checks.row_dimensions[33].height = checks.row_dimensions[32].height
    replace(checks, "D4", '=COUNTIF(F8:F32,"ERRO")', '=COUNTIF(F8:F33,"ERRO")')
    replace(checks, "D5", '=COUNTIF(F8:F32,"ALERTA")', '=COUNTIF(F8:F33,"ALERTA")')
    colors = [rule for rules in checks.conditional_formatting._cf_rules.values() for rule in rules]
    checks.conditional_formatting = ConditionalFormattingList()
    for rule in colors:
        checks.conditional_formatting.add("F8:F33", rule)


def readme(sheet: Worksheet) -> None:
    replace(sheet, "C30", "v1.11 — dezembro/2026.", "v1.12 — dezembro/2026.")
    for column, text in {
        "B": NAME,
        "C": "Empresa com balanço e sem DFC: DFC montada pelo método indireto (dois balanços e a DRE)",
    }.items():
        add(sheet, f"{column}55", text, f"{column}54")


def main() -> None:
    book = openpyxl.load_workbook(SOURCE)
    company_fields(book["Empresa"])
    indirect_cash_flow(book)
    readers(book)
    other_companies(book)
    readme(book["LEIAME"])
    book.save(TARGET)
    restore_chart(SOURCE, TARGET)
    print(f"Gravado: {TARGET.name}")


if __name__ == "__main__":
    main()
