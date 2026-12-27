"""Empresa Fictícia S.A.: números inventados e redondos, para conferir à mão (R$ mil).

Cada linha da DRE e da DFC é um valor-base vezes o fator do período:
2021 = 1,0; 2022 = 1,1; 2023 = 1,2; 2024 = 1,3; 2025 = 1,4;
9M26 = 1,20; 9M25 = 1,05; logo LTM = 1,4 + 1,20 − 1,05 = 1,55.
Contas a receber, estoques, fornecedores e salários seguem o fator do fim do período.
"""

from datetime import date

from src.excel.writer import Inputs

YEARS = "CDEFG"
FLOW_FACTOR = {"C": 1.0, "D": 1.1, "E": 1.2, "F": 1.3, "G": 1.4, "I": 1.2, "J": 1.05}
# Variação do fator de capital de giro dentro do período (2021 parte de 0,9).
FACTOR_CHANGE = {"C": 0.1, "D": 0.1, "E": 0.1, "F": 0.1, "G": 0.1, "I": 0.15, "J": 0.075}

INCOME_STATEMENT = {
    8: 100_000,  # receita líquida
    9: -60_000,  # CPV
    13: -10_000,  # vendas
    14: -8_000,  # G&A
    17: 500,  # equivalência patrimonial
    21: 1_000,  # receitas financeiras
    22: -3_500,  # despesas financeiras
    25: -6_000,  # IR corrente
    26: -800,  # IR diferido
    30: 13_000,  # lucro dos controladores (total: 13.200)
    35: 1_000,  # depreciação de direito de uso
    37: 2_000,  # ajuste não recorrente
    42: 120_000,  # receita bruta
    43: -20_000,  # deduções
}
CASH_FLOW = {
    9: 6_000,  # D&A
    12: 800,  # IR diferido
    13: 3_500,  # juros não pagos (somados de volta)
    18: 6_000,  # IR corrente somado de volta (+ variação de salários)
    20: -6_000,  # IR pago
    24: -7_000,  # capex
    29: 500,  # dividendos recebidos
    36: -3_300,  # juros pagos
    37: -1_200,  # arrendamentos
    38: -6_600,  # dividendos pagos
}
WORKING_CAPITAL = {15: -15_000, 16: -10_000, 17: 8_000, 18: 2_000}

# Colunas C a G (2021 a 2025) e H (data-base, 30/09/2026).
BALANCE_SHEET = {
    8: [20_000, 24_440, 29_420, 34_940, 41_000, 45_230],  # caixa
    10: [15_000, 16_500, 18_000, 19_500, 21_000, 23_250],  # contas a receber
    11: [10_000, 11_000, 12_000, 13_000, 14_000, 15_500],  # estoques
    22: [3_000] * 6,  # coligadas
    23: [40_000, 42_200, 44_600, 47_200, 50_000, 52_400],  # imobilizado
    24: [5_000] * 6,  # direito de uso
    25: [54_000] * 6,  # intangível
    30: [8_000, 8_800, 9_600, 10_400, 11_200, 12_400],  # fornecedores
    32: [5_000] * 6,  # empréstimos CP
    34: [1_000] * 6,  # arrendamentos CP
    35: [2_000, 2_200, 2_400, 2_600, 2_800, 3_100],  # salários
    44: [15_000] * 6,  # empréstimos LP
    45: [60_000] * 6,  # debêntures LP
    46: [4_000] * 6,  # arrendamentos LP
    47: [2_000, 2_880, 3_840, 4_880, 6_000, 6_960],  # IR diferido passivo
    53: [30_000] * 6,  # capital social
    54: [19_000, 26_040, 33_720, 42_040, 51_000, 58_680],  # reservas
    59: [1_000, 1_220, 1_460, 1_720, 2_000, 2_240],  # não controladores
}

# Linha do cenário base; otimista e pessimista ficam nas duas linhas seguintes.
ASSUMPTIONS = {
    8: (0.10, 0.12, 0.05),  # crescimento
    14: (0.30, 0.32, 0.27),  # margem EBITDA
    20: (0.06, 0.06, 0.06),  # D&A
    26: (0.07, 0.07, 0.07),  # capex
    32: (0.60, 0.58, 0.63),  # CPV
    38: (54, 54, 60),  # PMR
    44: (60, 60, 65),  # PME
    50: (48, 48, 45),  # PMP
    56: (-0.02, -0.02, -0.02),  # outros itens de giro
    62: (0.01, 0.01, 0.01),  # novos arrendamentos
}

COMPARABLES = [  # nome, ticker, preço, ações, dív. líquida, receita, EBITDA, lucro, beta
    ("Par Um S.A.", "PARU3", 10.0, 20_000, 100_000, 300_000, 60_000, 20_000, 1.1),
    ("Par Dois S.A.", "PARD3", 20.0, 15_000, 60_000, 400_000, 60_000, 25_000, 1.0),
    ("Par Três S.A.", "PART3", 8.0, 50_000, 160_000, 500_000, 80_000, 40_000, 1.3),
    ("Par Quatro S.A.", "PARQ3", 25.0, 10_000, 70_000, 250_000, 40_000, 20_000, 0.9),
]
TRANSACTIONS = [  # data, alvo, EV, receita, EBITDA
    ("03/2025", "Alvo Um Ltda.", 180_000, 200_000, 30_000),
    ("08/2025", "Alvo Dois Ltda.", 350_000, 400_000, 50_000),
    ("02/2026", "Alvo Três Ltda.", 240_000, 300_000, 30_000),
]


# Só para a versão sem balanço. Competência e caixa do mesmo período; a diferença vira saldo.
ACCRUALS = {12: 120_000, 13: -20_000, 14: -52_000, 15: -20_000}  # somam o EBITDA de 28.000
SUPPLIED_WORKING_CAPITAL = {24: 15_000, 26: 10_000 - 8_000, 27: -2_000}  # saldo criado por fator
OPENING_BALANCES = {"J33": 13_500, "J35": 9_000 - 7_200, "J37": -1_800}  # fim de 2020 (fator 0,9)


def build_inputs_without_balance() -> Inputs:
    """A mesma empresa, fechada e sem balanço nem DFC: só DRE, fluxo de caixa, caixa e dívida.

    O giro reconstruído precisa dar o mesmo saldo do balanço que ficou de fora.
    """
    inputs = build_inputs()
    company = {**inputs["Empresa"], "C4": "Empresa Fictícia Fechada Ltda.", "C39": 2, "C35": 0, "C36": 0, "C52": 1}
    company["C66"] = 0  # nenhuma SPE na DRE
    for cell in ("C5", "C16", "C17"):
        del company[cell]
    # Caixa de todos os anos; dívida, arrendamentos, coligadas e minoritários informados pelo analista.
    kept_balance = {8, 22, 32, 34, 44, 45, 46, 59}
    balance = {cell: value for cell, value in inputs["BP"].items() if int(cell[1:]) in kept_balance}
    # Da DFC ficam a D&A (que está na DRE da empresa), os investimentos e os financiamentos.
    cash_flow = {
        cell: value for cell, value in inputs["DFC"].items() if int(cell[1:]) == 9 or int(cell[1:]) >= 24
    }
    book: dict[str, float] = {"C8": 0, **OPENING_BALANCES}
    for col, factor in FLOW_FACTOR.items():
        if col == "J":  # a coluna J da aba FluxoCaixa é a dos saldos iniciais
            continue
        for row, base in ACCRUALS.items():
            book[f"{col}{row}"] = round(base * factor, 2)
            paid = base * factor - SUPPLIED_WORKING_CAPITAL.get(row + 12, 0) * FACTOR_CHANGE[col]
            book[f"{col}{row + 12}"] = round(paid, 2)
        book[f"{col}29"] = round(INCOME_STATEMENT[25] * factor, 2)  # IR pago no próprio período
        book[f"{col}52"] = round(INCOME_STATEMENT[21] * factor, 2)
    for col, inventory in zip("CDEFGH", BALANCE_SHEET[11]):
        book[f"{col}36"] = inventory
    kept = {name: cells for name, cells in inputs.items() if name != "FootballField"}
    return kept | {"Empresa": company, "BP": balance, "DFC": cash_flow, "FluxoCaixa": book}


def build_inputs_without_cash_flow() -> Inputs:
    """A mesma empresa, fechada, com balanço e sem DFC: só a D&A e os arrendamentos foram informados.

    A DFC montada pelo método indireto precisa dar os mesmos fluxos da DFC que ficou de fora.
    """
    inputs = build_inputs()
    company = {**inputs["Empresa"], "C4": "Empresa Fictícia sem DFC Ltda.", "C39": 2, "C36": 0}
    for cell in ("C5", "C16", "C17"):
        del company[cell]
    informed = {cell: value for cell, value in inputs["DFC"].items() if int(cell[1:]) in (9, 37)}
    dividends = round(CASH_FLOW[38] * FLOW_FACTOR["I"], 2)  # declarados e pagos no ano corrente
    kept = {name: cells for name, cells in inputs.items() if name != "FootballField"}
    return kept | {"Empresa": company, "DFC": informed, "DFCIndireta": {"I57": dividends}}


def build_inputs() -> Inputs:
    """Monta todas as entradas da empresa fictícia no formato de `write_inputs`."""
    income = {
        f"{col}{row}": round(base * factor, 2)
        for row, base in INCOME_STATEMENT.items()
        for col, factor in FLOW_FACTOR.items()
    }
    cash: dict[str, float] = {}
    for col, factor in FLOW_FACTOR.items():
        for row, base in CASH_FLOW.items():
            cash[f"{col}{row}"] = base * factor
        for row, base in WORKING_CAPITAL.items():
            address = f"{col}{row}"
            cash[address] = cash.get(address, 0) + base * FACTOR_CHANGE[col]
        cash[f"{col}34"], cash[f"{col}35"] = 5_000, -5_000
    cash = {address: round(value, 2) for address, value in cash.items()}
    # 2021: caixa inicial = 20.000 − (5.400 × 1,0 − 15.000 × 0,1). LTM: caixa de 30/09/2025.
    cash["C46"], cash["H46"] = 16_100, 39_485

    balance = {
        f"{col}{row}": value
        for row, values in BALANCE_SHEET.items()
        for col, value in zip("CDEFGH", values)
    }
    for col in "DEFG":
        balance[f"{col}70"] = round(-6_600 * FLOW_FACTOR[col], 2)

    assumptions = {
        f"{col}{row + offset}": value
        for row, scenarios in ASSUMPTIONS.items()
        for offset, value in enumerate(scenarios)
        for col in "EFGHI"
    }
    comps: dict[str, str | float] = {}
    for row, company in enumerate(COMPARABLES, start=7):
        comps |= {f"{col}{row}": value for col, value in zip("BCEFHLMNR", company)}
    deals: dict[str, str | float] = {}
    for row, deal in enumerate(TRANSACTIONS, start=7):
        deals |= {f"{col}{row}": value for col, value in zip("BCGHI", deal)}

    return {
        "Empresa": {
            "C4": "Empresa Fictícia S.A.",
            "C5": "FICT3",
            "C7": "Consumo Cíclico › Utilidades Domésticas",
            "C9": "Dados fictícios para teste",
            "C11": date(2026, 9, 30),
            "C16": 10_000,
            "C17": 15.0,
            "C45": "Demo",
            "C46": 0,
            "C49": date(2026, 12, 22),  # ficha já confirmada: o exemplo abre com o resultado
        },
        "DRE": income,
        "DFC": cash,
        "BP": balance,
        "DivLiquida": {"C35": 5_000, "D35": 15_000, "F36": 60_000, "C37": 1_000, "D37": 4_000},
        "Premissas": assumptions,
        "WACC": {"C6": 0.10, "C7": 1.0, "C8": 0.25, "C11": 0.06, "C12": 0.02, "C15": 0.12},
        "DCF": {"C5": 0.05, "C6": 5.0},
        "Comps": comps,
        "Transacoes": deals,
        "FootballField": {"C11": 11.0, "D11": 18.0},
    }
