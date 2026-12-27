"""De-para determinístico das contas da CVM para os códigos do Catalogo do modelo.

Contas de código fixo são classificadas pelo código. Nas demais, a empresa escolhe o código
e pode mudá-lo de um ano para o outro; por isso a classificação usa a descrição.
"""

import re
from dataclasses import dataclass, field

import pandas as pd

SKIP = "IGNORAR"  # totais e itens que o modelo calcula sozinho
PROFIT, EQUITY_METHOD = "LUCRO_BASE", "EQUIVALENCIA"
INCOME_TAX = "IR_TOTAL"  # imposto da DRE somado de volta numa linha só, corrente e diferido juntos
TOLERANCE = 5.0  # R$ mil, arredondamento

ROOTS = {
    "BPA": ("1",),
    "BPP": ("2",),
    "DRE": ("3.01", "3.02", "3.04", "3.06", "3.08", "3.10", "3.11"),
    "DFC": ("6.01", "6.02", "6.03", "6.04"),
}

# (código da conta, trecho da descrição, código padrão). Vale a primeira regra que casar.
# Sem código padrão (None), a conta mistura itens e vai para o que sobra do grupo, com revisão do analista.
RULES: dict[str, tuple[tuple[str, str, str | None], ...]] = {
    "BPA": (
        (r"1\.01\.01", "", "CX"),
        (r"1\.01\.02", "", "APF"),
        (r"1\.01\.03", "", "CR"),
        (r"1\.01\.04", "", "EST"),
        (r"1\.01\.06", "", "IREC"),
        (r"1\.01\.07", "", "DANT"),
        (r"1\.01\.0[58]", "", "OAC"),
        (r"1\.02\.01\..*", r"aplica[cç][oõ]es financeiras", "APFLP"),
        (r"1\.02\.01\..*", r"diferidos", "IRDA"),
        (r"1\.02\.01\..*", r"dep[oó]sitos judiciais", "DJ"),
        (r"1\.02\.02", "", "INV"),
        (r"1\.02\.03\..*", r"direito de uso", "DU"),
        (r"1\.02\.04", "", "INT"),
    ),
    "BPP": (
        (r"2\.01\.01", "", "SAL"),
        (r"2\.01\.02\..*", r"risco sacado|conv[eê]nio|confirming", "RSAC"),
        (r"2\.01\.03\..*", r"imposto de renda", "IRP"),
        (r"2\.01\.04\..*", r"deb[eê]ntures", "DEBCP"),
        (r"2\.01\.04\..*", r"arrendamento", "ARRCP"),
        (r"2\.01\.05\..*", r"dividendo|jcp|juros sobre (o )?capital", "DIVP"),
        (r"2\.01\.05\..*", r"adiantamentos? de clientes?|receitas? diferidas?|entrega futura", "ADC"),
        (r"2\.01\.05\..*", r"participa[cç][aã]o nos (lucros|resultados)", "SAL"),
        (r"2\.01\.05\..*", r"arrendamento", "ARRCP"),
        (r"2\.02\.01\..*", r"deb[eê]ntures", "DEBLP"),
        (r"2\.02\.0[12]\..*", r"arrendamento", "ARRLP"),
        (r"2\.02\.03", "", "IRDP"),
        (r"2\.02\.04", "", "PROV"),
        (r"2\.02\.0[56]", "", "OPNC"),
        (r"2\.03\.01", "", "CAP"),
        (r"2\.03\.0[24]\..*", r"tesouraria", "TES"),
        (r"2\.03\.05", "", "LACC"),
        (r"2\.03\.0[3678]", "", "AAP"),
        (r"2\.03\.09", "", "NC"),
    ),
    "DRE": (
        (r"3\.01", "", "RL"),
        (r"3\.02", "", "CPV"),
        (r"3\.04\.01", "", "DV"),
        (r"3\.04\.02", "", "DGA"),
        (r"3\.04\.03", "", "PERD"),
        (r"3\.04\.0[45]", "", "OROD"),
        (r"3\.04\.06", "", "EQP"),
        (r"3\.06\.01", "", "RF"),
        (r"3\.06\.02", "", "DF"),
        (r"3\.08\.01", "", "IRC"),
        (r"3\.08\.02", "", "IRD"),
        (r"3\.10", "", "LLDESC"),
        (r"3\.11\.01", "", "LLCONT"),
        (r"3\.11\.02", "", SKIP),
    ),
    "DFC": (
        (r"6\.01\.01\..*", r"^(lucro|preju[ií]zo|resultado).*(antes|l[ií]quido|per[ií]odo)", PROFIT),
        (r"6\.01\..*", r"equival[eê]ncia patrimonial", EQUITY_METHOD),
        (r"6\.01\.01\..*", r"deprecia[cç]([aã]o|[oõ]es)", "DDA"),
        (r"6\.01\.01\..*", r"aliena[cç][aã]o|venda de", "DGAN"),
        (r"6\.01\.01\..*", r"imposto.*diferido|diferido.*imposto", "DIRD"),
        (r"6\.01\.01\..*", r"^imposto de renda e contribui[cç][aã]o social$", INCOME_TAX),
        (r"6\.01\.01\..*", r"juros|rendimento|derivativos|varia[cç][aã]o cambial", "DJUR"),
        (r"6\.01\.02\..*", r"adiantamentos? de clientes|outras contas", "DOCG"),
        (r"6\.01\.02\..*", r"clientes|contas a receber", "DCR"),
        (r"6\.01\.02\..*", r"estoques", "DEST"),
        (r"6\.01\.02\..*", r"fornecedores", "DFORN"),
        (r"6\.01\..*", r"imposto de renda.*pag|pagamento.*imposto de renda", "DIRP"),
        (r"6\.01\..*", r"juros pagos", "DJP"),
        (r"6\.02\..*", r"vendas? (de|do)", "VDA"),
        (r"6\.02\..*", r"combina[cç][aã]o|aquisi[cç][aã]o de (empresa|participa|controlada)", "AQ"),
        (r"6\.02\..*", r"aplica[cç]([aã]o|[oõ]es) financeiras?", "APL"),
        (r"6\.02\..*", r"dividendos", "DIVREC"),
        (r"6\.02\..*", r"imobilizado", "CAPEXI"),
        (r"6\.02\..*", r"intang[ií]vel", "CAPEXN"),
        (r"6\.03\..*", r"dividendos", "DIVPG"),
        (r"6\.03\..*", r"arrendamento", "ARRP"),
        (r"6\.03\..*", r"juros pagos", "JPF"),
        (r"6\.03\..*", r"capta.*amortiza", None),  # líquido: não dá para separar
        (r"6\.03\..*", r"capta[cç]([aã]o|[oõ]es)", "CAPT"),
        (r"6\.03\..*", r"pagamento de empr[eé]stimos|amortiza[cç][aã]o", "AMORT"),
        (r"6\.03\..*", r"tesouraria|(emiss[aã]o|recompra) de a[cç][oõ]es|aumento d[eo] capital", "ACOES"),
        (r"6\.04", "", "VCX"),
    ),
}

# Passivo com cara de dívida que a empresa publica fora dos empréstimos: o analista decide o tratamento.
DEBT_LIKE = r"administradoras? de cart|cess[aã]o de cr[eé]dito|antecipa[cç][aã]o de receb"

# Destino do que sobra em cada grupo, só para contas sem filhas: (código, código padrão, revisar?).
REMAINDER: dict[str, tuple[tuple[str, str, bool], ...]] = {
    "BPA": ((r"1\.02\.01\..*", "ORLP", False), (r"1\.02\.03.*", "IMOB", False)),
    "BPP": (
        (r"2\.01\.02.*", "FORN", False),
        (r"2\.01\.03.*", "IMPR", False),
        (r"2\.01\.04.*", "EMPCP", False),
        (r"2\.01\.0[56].*", "OPC", False),
        (r"2\.01\.07.*", "OPC", True),
        (r"2\.02\.01.*", "EMPLP", False),
        (r"2\.02\.02.*", "OPNC", False),
        (r"2\.03\.0[24].*", "RES", False),
    ),
    "DRE": (),
    "DFC": (
        (r"6\.01\.01.*", "DPRO", False),
        # Nomes genéricos, como "contas a pagar", podem juntar fornecedores e outras contas.
        (r"6\.01\.0[23].*", "DOCG", False),
        (r"6\.02.*", "OFCI", True),
        (r"6\.03.*", "OFCF", True),
    ),
}


@dataclass
class Line:
    """Valor de uma linha padrão num período, com as contas que o formaram."""

    value: float = 0.0
    accounts: list[str] = field(default_factory=list)
    review: list[str] = field(default_factory=list)

    def add(self, value: float, account: str) -> None:
        self.value += value
        if account not in self.accounts:
            self.accounts.append(account)


def _rule(statement: str, code: str, name: str) -> str | None:
    for code_pattern, name_pattern, standard in RULES[statement]:
        if re.fullmatch(code_pattern, code) and re.search(name_pattern, name.strip(), re.IGNORECASE):
            return standard
    return None


def _remainder(statement: str, code: str) -> tuple[str, bool] | None:
    for pattern, standard, review in REMAINDER[statement]:
        if re.fullmatch(pattern, code):
            return standard, review
    return None


def classify(statement: str, accounts: pd.DataFrame) -> tuple[dict[str, Line], list[str]]:
    """Soma as contas (colunas code, name, value) por código padrão.

    Desce do total até a primeira conta com regra, e assim nenhum valor entra duas vezes.
    Devolve também os problemas: contas sem destino e grupos que não somam com as filhas.
    """
    table = {row.code: (row.name_, row.value) for row in accounts.itertuples()}
    children: dict[str, list[str]] = {}
    for code in table:
        children.setdefault(code.rpartition(".")[0], []).append(code)
    lines: dict[str, Line] = {}
    problems: list[str] = []

    def visit(code: str) -> None:
        name, value = table[code]
        standard, review = _rule(statement, code, name), False
        below = [child for child in children.get(code, []) if table[child][1]]
        if standard is None and below:
            gap = value - sum(table[child][1] for child in below)
            if abs(gap) > TOLERANCE:
                problems.append(f"{code} {name}: as contas abaixo não somam o total (diferença {gap:,.0f}).")
            for child in below:
                visit(child)
            return
        if not value:
            return
        if standard is None:
            found = _remainder(statement, code)
            if found is None:
                problems.append(f"{code} {name}: conta sem classificação ({value:,.0f}).")
                return
            standard, review = found
            review = review or (statement == "BPP" and bool(re.search(DEBT_LIKE, name, re.IGNORECASE)))
        line = lines.setdefault(standard, Line())
        line.add(value, code)
        if review:
            line.review.append(f"{code} {name}")

    for root in ROOTS[statement]:
        if root in table:
            visit(root)
    return lines, problems


def long_term_dividends(accounts: pd.DataFrame) -> Line | None:
    """Dividendos e JCP a pagar no passivo não circulante: detalhe de uma linha que já está em OPNC."""
    found = accounts[
        accounts["code"].str.startswith("2.02.")
        & accounts["name_"].str.contains(r"dividendo|jcp|juros sobre (?:o )?capital", case=False)
    ]
    line = Line()
    for row in found.itertuples():
        inside = any(row.code.startswith(f"{code}.") for code in found["code"])
        if row.value and not inside:
            line.add(row.value, row.code)
    return line if line.accounts else None


def equity_movements(accounts: pd.DataFrame) -> dict[str, Line]:
    """Movimentos do PL consolidado (DMPL) para a reconciliação do modelo, sem usar diferenças."""
    lines: dict[str, Line] = {}
    skipped = r"5\.0[1-7]|5\.05\.0[12]"  # saldos, subtotais e o lucro, que vem da DRE
    for row in accounts.itertuples():
        if re.fullmatch(skipped, row.code) and row.code not in ("5.02", "5.05.02") or not row.value:
            continue
        if row.code.startswith("5.05.02.") or row.code.count(".") > 2:
            continue  # já está no total de outros resultados abrangentes
        if re.search(r"dividendos|juros sobre (o )?capital", row.name_, re.IGNORECASE):
            standard = "PLDIV"
        elif row.code.startswith("5.04"):
            standard = "PLCAP"
        else:
            standard = "PLORA"
        lines.setdefault(standard, Line()).add(row.value, row.code)
    return lines
