"""Campos da ficha de critérios (parte A), com a sugestão de cada um e a origem dela."""

import csv
from collections.abc import Callable
from dataclasses import dataclass
from datetime import date
from functools import lru_cache

from openpyxl.workbook import Workbook

from src.config import ROOT
from src.excel.writer import CellValue, Inputs

SHEET = "Empresa"
CONFIRMED_CELL = "C49"
SECTORS_FILE = ROOT / "config" / "setores.csv"

OPEN, CLOSED = 1, 2
REAL, PRESUMIDO, SIMPLES = "Lucro Real", "Lucro Presumido", "Simples Nacional"
PURPOSES = ("Treino", "Demo", "Cliente")
YES_NO = {1: "Sim", 0: "Não"}
STANDARD_TAX_RATE = 0.34

# De onde veio cada sugestão. Aparece embaixo do campo e vai para a LogPremissas.
MODEL_DEFAULT = "padrão do modelo"
FROM_FILE = "planilha"
FROM_CVM = "CVM"
SECTOR_DEFAULT = "padrão do setor"
EMPTY = "(vazio)"
MISSING = "sem sugestão: o analista precisa preencher"

Values = dict[str, CellValue]


@dataclass(frozen=True)
class Suggestion:
    value: CellValue
    origin: str


@dataclass(frozen=True)
class Field:
    """Um campo da ficha e a célula da aba Empresa em que ele é gravado."""

    key: str
    cell: str
    label: str
    options: dict[CellValue, str] | None = None  # valor na planilha -> texto na tela
    criterion: bool = True  # False = identificação da empresa: não vai para a LogPremissas
    required: bool = True
    percent: bool = False
    days: bool = False
    can_be_negative: bool = False
    unused: CellValue = None  # o que fica na planilha quando o campo não se aplica
    applies: Callable[[Values], bool] = lambda values: True
    help: str | None = None

    def text(self, value: CellValue) -> str:
        """Valor como o analista lê: 1 vira 'Pós-IFRS 16', 0,34 vira '34%'."""
        if value in (None, ""):
            return EMPTY
        if self.options:
            return self.options.get(value, str(value))
        if isinstance(value, date):
            return f"{value:%d/%m/%Y}"
        if self.days:
            return f"{value:g} dias".replace(".", ",")
        if self.percent:
            return f"{value * 100:.2f}".rstrip("0").rstrip(".").replace(".", ",") + "%"
        return str(value)


def _is_closed(values: Values) -> bool:
    return values.get("kind") == CLOSED


def _is_open(values: Values) -> bool:
    return values.get("kind") == OPEN


def _has_discount(values: Values) -> bool:
    """Empresa fechada, ou aberta com um desconto já digitado: nunca some sem o analista ver."""
    return _is_closed(values) or bool(values.get("liquidity_discount"))


def _without_balance(values: Values) -> bool:
    return values.get("has_balance") == 0


def builds_cash_flow(values: Values) -> bool:
    """Com dois balanços e sem DFC, o modelo monta a DFC pelo método indireto."""
    return values.get("has_balance") == 1 and values.get("has_cash_flow") == 0 and bool(values.get("two_balances"))


def _uses_days(values: Values) -> bool:
    """Sem balanço, sem fluxo de caixa e sem saldos digitados na aba BP: o giro sai dos prazos médios."""
    return _without_balance(values) and values.get("has_cash_book") == 0 and not values.get("typed_balances")


def _uses_cash_book(values: Values) -> bool:
    return _without_balance(values) and values.get("has_cash_book") == 1


def is_overdue(values: Values, name: str) -> bool:
    """Saldo reconstruído acima do prazo normal escolhido na ficha."""
    return (values.get(f"{name}_days") or 0) > (values.get(f"{name}_normal_days") or 0)


def _overdue(name: str) -> Callable[[Values], bool]:
    """Com atraso, o analista diz se a parte acima do prazo normal é giro ou dívida."""
    return lambda values: _uses_cash_book(values) and is_overdue(values, name)


def _has_losses(values: Values) -> bool:
    return builds_cash_flow(values) and bool(values.get("has_losses"))


COMPANY_FIELDS = (
    Field("name", "C4", "Nome da empresa", criterion=False),
    Field("cnpj", "C6", "CNPJ", criterion=False, required=False),
    Field("kind", "C39", "Tipo de empresa", {OPEN: "Aberta", CLOSED: "Fechada"}),
    Field("ticker", "C5", "Ticker", criterion=False, required=False, applies=_is_open),
    Field("sector", "C7", "Setor de atuação"),
    Field("last_year", "C10", "Último exercício completo"),
    Field(
        "reference", "C11", "Data-base",
        help="Data do balanço mais recente. O valuation é trazido até ela.",
    ),
    Field("purpose", "C45", "Finalidade", {name: name for name in PURPOSES}),
    Field(
        "confidential", "C46", "Confidencial", YES_NO,
        help="Empresa confidencial some do modo demonstração. Valuation de cliente é sempre confidencial.",
    ),
)
DOCUMENT_FIELDS = (
    Field("has_income", "C51", "DRE", YES_NO),
    Field("has_balance", "C35", "Balanço", YES_NO),
    Field("has_cash_flow", "C36", "DFC", YES_NO),
    Field("has_cash_book", "C52", "Fluxo de caixa", YES_NO),
    Field("has_forecast", "C53", "Projeção da gestão", YES_NO),
    Field("has_current_year", "C54", "Realizado do ano corrente", YES_NO),
)
GIRO_OR_DEBT = {1: "Capital de giro", 0: "Dívida"}
DEBT_HELP = (
    "Em Dívida, só a parte acima do prazo normal sai do capital de giro e entra na dívida líquida. Nesse caso, tire "
    "da projeção as parcelas que pagam esse atraso, para não contar duas vezes, e revise 'Outros itens de giro' "
    "nas Premissas."
)
PAYROLL_NORMAL_DAYS, TAXES_NORMAL_DAYS = 60, 30  # escolha do Nicholas em 27/12/2026
# Pergunta sobre a DFC montada pelo programa.
LOSSES = Field(
    "losses_kind", "C69", "Perdas da DRE", {1: "Crédito de clientes", 0: "Baixa de ativos"}, applies=_has_losses,
    help="Linha 15 da DRE. A perda com clientes já está na variação de contas a receber. "
    "A baixa de ativos reduz o imobilizado sem ser venda nem capex.",
)
# Fato que o analista informa, não uma premissa: não pede justificativa nem traz sugestão do programa.
OTHER_COMPANIES = Field(
    "other_companies", "C66", "A DRE inclui SPEs ou outras empresas que não estão no fluxo de caixa?", YES_NO,
    applies=_uses_cash_book,
    help="Regra: a DRE e o caixa usam o mesmo perímetro. O que não passa pelo caixa enviado pela empresa "
    "fica fora do capital de giro.",
)
WORKING_CAPITAL_FIELDS = (
    OTHER_COMPANIES,
    Field(
        "receivable_days", "C57", "Prazo médio de recebimento (dias)", days=True, applies=_uses_days,
        help="Contas a receber = receita × prazo ÷ dias do ano.",
    ),
    Field(
        "inventory_days", "C58", "Prazo médio de estocagem (dias)", days=True, applies=_uses_days,
        help="Sobre o CPV. Se a empresa não tiver estoque, digite 0.",
    ),
    Field("payable_days", "C59", "Prazo médio de pagamento (dias)", days=True, applies=_uses_days, help="Sobre o CPV."),
    Field(
        "other_share", "C60", "Outros itens de giro sobre a receita", percent=True, can_be_negative=True,
        applies=_uses_days, help="Salários, impostos e outros, líquidos. Negativo = deve mais do que tem a receber.",
    ),
    Field(
        "payroll_normal_days", "C67", "Prazo normal dos salários (dias)", days=True, applies=_uses_cash_book,
        unused=PAYROLL_NORMAL_DAYS, help="Até este prazo, o saldo a pagar é capital de giro.",
    ),
    Field(
        "taxes_normal_days", "C68", "Prazo normal dos impostos (dias)", days=True, applies=_uses_cash_book,
        unused=TAXES_NORMAL_DAYS, help="Até este prazo, o saldo a pagar é capital de giro.",
    ),
    Field(
        "payroll_overdue_as", "C61", "Salários em atraso", GIRO_OR_DEBT, applies=_overdue("payroll"),
        help=DEBT_HELP,
    ),
    Field(
        "taxes_overdue_as", "C62", "Impostos em atraso", GIRO_OR_DEBT, applies=_overdue("taxes"),
        help=DEBT_HELP,
    ),
)
# Prazos já escolhidos para o ano 1 das Premissas, no cenário base.
_FORECAST_CELLS = {"receivable_days": "E38", "inventory_days": "E44", "payable_days": "E50", "other_share": "E56"}
CRITERIA_FIELDS = (
    Field("regime", "C40", "Regime tributário", {name: name for name in (REAL, PRESUMIDO, SIMPLES)}),
    Field(
        "tax_rate", "C13", "Alíquota de IR/CSLL de longo prazo", percent=True,
        help="Sobre o EBIT. No Presumido e no Simples, use a alíquota efetiva: imposto ÷ EBIT.",
    ),
    Field("ebitda", "C47", "Critério do EBITDA", {1: "Ajustado", 0: "Reportado"}),
    Field(
        "ifrs16", "C14", "IFRS 16", {1: "Pós-IFRS 16", 0: "Pré-IFRS 16"},
        help="Ao trocar, revise a margem EBITDA e a D&A nas Premissas: elas precisam estar no mesmo critério.",
    ),
    Field("supplier_finance", "C15", "Risco sacado entra na dívida", YES_NO),
    Field("multiples_period", "C48", "Período dos múltiplos", {1: "LTM", 0: "Último exercício"}),
    Field("mid_period", "C20", "Convenção de meio de período", YES_NO),
    Field("days", "C21", "Dias do ano", {360: "360", 365: "365"}),
    Field(
        "scenario", "C19", "Cenário do Excel entregue", {1: "Base", 2: "Otimista", 3: "Pessimista"},
        help="O botão no alto do painel muda só o que você vê na tela.",
    ),
    Field("liquidity_discount", "C41", "Desconto de liquidez", percent=True, applies=_has_discount),
    Field(
        "discount_on_deals", "C42", "Aplicar o desconto às transações", YES_NO, applies=_has_discount,
        help="O preço pago por empresa fechada já reflete a baixa liquidez.",
    ),
)
FIELDS = COMPANY_FIELDS + DOCUMENT_FIELDS + (LOSSES,) + WORKING_CAPITAL_FIELDS + CRITERIA_FIELDS
# O que muda a cada valuation vem dos arquivos, nunca da ficha anterior.
_NEVER_REMEMBERED = {"last_year", "reference", *(field.key for field in DOCUMENT_FIELDS)}


@lru_cache(maxsize=1)
def sectors() -> dict[str, int]:
    """Setores do arquivo editável, com o critério de IFRS 16 sugerido (1 = pós, 0 = pré)."""
    with SECTORS_FILE.open(encoding="utf-8-sig", newline="") as file:
        rows = list(csv.DictReader(file, delimiter=";"))
    return {
        f"{row['setor']} › {row['subsetor']}": 0 if row["ifrs16_sugerido"] == "pre" else 1 for row in rows
    }


def read_values(workbook: Workbook) -> Values:
    """O que está hoje nas células da ficha."""
    values: Values = {field.key: workbook[SHEET][field.cell].value for field in FIELDS}
    if hasattr(values["reference"], "date"):  # o openpyxl devolve datetime
        values["reference"] = values["reference"].date()
    return values


def confirmed_on(workbook: Workbook) -> date | None:
    value = workbook[SHEET][CONFIRMED_CELL].value
    return value.date() if hasattr(value, "date") else value


def found_documents(workbook: Workbook) -> Values:
    """Que demonstrações têm número digitado na planilha."""

    def typed(sheet: str, columns: str, rows: range) -> bool:
        return any(
            isinstance(workbook[sheet][f"{column}{row}"].value, (int, float))
            for column in columns
            for row in rows
        )

    declared_absent = workbook[SHEET]["C35"].value == 0  # saldos soltos não são um balanço
    return {
        "has_income": int(typed("DRE", "CDEFG", range(8, 31))),
        # Caixa e dívida são digitados mesmo sem balanço; o que mostra que ele existe é o PL.
        "has_balance": int(not declared_absent and typed("BP", "GH", range(53, 58))),
        # Investimentos e financiamentos também servem ao fluxo de caixa; a DFC tem as variações do giro.
        "has_cash_flow": int(workbook[SHEET]["C36"].value != 0 and typed("DFC", "CDEFG", range(15, 19))),
        "has_cash_book": int(typed("FluxoCaixa", "CDEFGI", range(12, 30))),
        "has_current_year": int(typed("DRE", "I", range(8, 31))),
    }


def sheet_facts(workbook: Workbook, recalculated: Workbook) -> Values:
    """O que a planilha já mostra e decide quais perguntas e avisos aparecem na ficha."""
    typed = any(workbook["BP"][cell].value is not None for cell in ("G10", "G11", "G30"))
    by_days = any(workbook[SHEET][f"C{row}"].value is not None for row in range(57, 61))
    cash_book = recalculated["FluxoCaixa"]
    facts: Values = {"typed_balances": typed and not by_days}
    facts["has_losses"] = any(recalculated["DRE"][f"{column}15"].value for column in "DEFGI")
    facts["two_balances"] = all(recalculated["BP"][cell].value for cell in ("F27", "G27"))
    for name, days, normal, late in (("payroll", "H43", "H67", "H68"), ("taxes", "H44", "H69", "H70")):
        open_days, parts = cash_book[days].value, [cash_book[cell].value or 0 for cell in (normal, late)]
        facts[f"{name}_days"] = open_days if isinstance(open_days, (int, float)) else 0
        facts[f"{name}_owed"] = sum(part for part in parts if isinstance(part, (int, float)))
    return facts


class Suggester:
    """Sugere o valor de cada campo a partir do arquivo, da última ficha e dos padrões."""

    def __init__(
        self,
        workbook: Workbook,
        defaults: Values,
        from_cvm: bool = False,
        recall: Callable[[str | None, str | None], tuple[Values, date] | None] = lambda cnpj, name: None,
        facts: Values | None = None,
    ) -> None:
        self.facts = facts or {}
        self.stored = read_values(workbook) | self.facts
        self.forecast = {key: workbook["Premissas"][cell].value for key, cell in _FORECAST_CELLS.items()}
        self.confirmed = confirmed_on(workbook)
        self.documents = found_documents(workbook)
        self.defaults = defaults
        self.from_cvm = from_cvm
        self.recall = recall

    def suggest(self, field: Field, current: Values) -> Suggestion:
        """`current` traz o que já está escolhido nos campos anteriores."""
        stored = self.stored[field.key]
        if self.confirmed:
            return Suggestion(stored, f"ficha confirmada em {self.confirmed:%d/%m/%Y}")
        if field.key not in _NEVER_REMEMBERED and field.key not in ("name", "cnpj"):
            remembered = self.recall(current.get("cnpj"), current.get("name"))
            if remembered and remembered[0].get(field.key) is not None:
                return Suggestion(
                    remembered[0][field.key], f"última ficha desta empresa, de {remembered[1]:%d/%m/%Y}"
                )
        if field.key == "sector" and self.from_cvm and stored:
            return Suggestion(stored, "cadastro do programa, pela classificação da B3")
        if field in COMPANY_FIELDS:
            return self._company(field, stored, current)
        if field in DOCUMENT_FIELDS:
            if field.key in self.documents:
                return Suggestion(self.documents[field.key], FROM_CVM if self.from_cvm else FROM_FILE)
            return Suggestion(stored, MODEL_DEFAULT)
        if field == LOSSES and stored is None:
            return Suggestion(1, "padrão do programa: em empresa operacional, a linha costuma ser de clientes")
        if field in WORKING_CAPITAL_FIELDS:
            if field.unused is not None and stored == field.unused:
                return Suggestion(stored, MODEL_DEFAULT)
            if stored is None and self.forecast.get(field.key) is not None:
                return Suggestion(self.forecast[field.key], "ano 1 das Premissas, cenário base")
            return Suggestion(stored, MISSING if stored is None else FROM_FILE)
        return self._criterion(field, stored, current)

    def _company(self, field: Field, stored: CellValue, current: Values) -> Suggestion:
        if field.key == "purpose":
            return Suggestion(stored or PURPOSES[0], FROM_FILE if stored else "padrão do programa")
        if field.key == "confidential":
            if current.get("purpose") == "Cliente":
                return Suggestion(1, "valuation de cliente é confidencial")
            return Suggestion(0 if stored is None else stored, "padrão do programa")
        if field.key == "kind" and self.from_cvm:
            return Suggestion(OPEN, FROM_CVM)
        if stored in (None, ""):
            return Suggestion(None, MISSING)
        if stored == self.defaults.get(field.key):
            return Suggestion(stored, MODEL_DEFAULT)
        return Suggestion(stored, FROM_CVM if self.from_cvm else FROM_FILE)

    def _criterion(self, field: Field, stored: CellValue, current: Values) -> Suggestion:
        typed = stored is not None and stored != self.defaults.get(field.key)
        if field.key == "regime" and not typed:
            # Na fechada, o regime é pergunta obrigatória: o padrão do modelo não serve de resposta.
            if current.get("kind") == CLOSED:
                return Suggestion(None, MISSING)
            return Suggestion(REAL, "padrão de companhia aberta")
        if field.key == "tax_rate" and not typed:
            if current.get("regime") == REAL:
                return Suggestion(STANDARD_TAX_RATE, "IR de 25% + CSLL de 9% no Lucro Real")
            return Suggestion(None, MISSING)
        if field.key == "ifrs16" and not typed and current.get("sector") in sectors():
            return Suggestion(sectors()[current["sector"]], SECTOR_DEFAULT)
        return Suggestion(stored, FROM_FILE if typed else MODEL_DEFAULT)


def problems(values: Values) -> dict[str, str]:
    """O que falta ou está errado, campo a campo. Vazio = a ficha pode ser confirmada."""
    found = {
        field.key: "Falta preencher."
        for field in FIELDS
        if field.required and field.applies(values) and values.get(field.key) in (None, "")
    }
    year, reference = values.get("last_year"), values.get("reference")
    if year and reference and not date(year, 12, 31) <= reference < date(year + 1, 12, 31):
        found["reference"] = f"A data-base precisa ficar entre 31/12/{year} e 30/12/{year + 1}."
    if values.get("has_income") == 0 and values.get("has_forecast") == 0:
        found["has_income"] = "É preciso ter pelo menos a DRE de um ano ou a projeção da gestão."
    if values.get("purpose") == "Cliente" and values.get("confidential") == 0:
        found["confidential"] = "Valuation de cliente é sempre confidencial."
    return found


def to_inputs(values: Values, today: date) -> Inputs:
    """Células da aba Empresa com a ficha confirmada. Campo que não se aplica volta ao padrão."""
    cells: dict[str, CellValue] = {}
    for field in FIELDS:
        if field.applies(values):
            value = values.get(field.key)
            cells[field.cell] = value.strip().lstrip("=").strip() if isinstance(value, str) else value
    optional = (LOSSES, *WORKING_CAPITAL_FIELDS)
    cells |= {field.cell: field.unused for field in optional if not field.applies(values)}
    if not _has_discount(values):
        cells |= {"C41": 0, "C42": 0}
    if not _is_open(values):
        cells["C5"] = None
    return {SHEET: cells | {CONFIRMED_CELL: today}}


def split_by_term(values: Values, name: str) -> tuple[float, float]:
    """Saldo a pagar dividido pelo prazo normal: (capital de giro, parte em atraso)."""
    owed, days = values.get(f"{name}_owed") or 0, values.get(f"{name}_days") or 0
    normal = owed * min(1, (values.get(f"{name}_normal_days") or 0) / days) if days else owed
    return normal, owed - normal


def needs_reason(field: Field, suggestion: Suggestion) -> bool:
    """Setor ou regime sem sugestão é um fato que o analista informa; alíquota e giro são premissas."""
    premise = field.key == "tax_rate" or (field in WORKING_CAPITAL_FIELDS and field != OTHER_COMPANIES)
    return field.criterion and (premise or suggestion.value not in (None, ""))


def criteria_entries(
    before: Values | None, after: Values, suggestions: dict[str, Suggestion], reason: str
) -> list[tuple[str, str, str, str]]:
    """Linhas para a LogPremissas: (critério, valor, justificativa, fonte).

    Na primeira confirmação entram todos os critérios; depois, só os que mudaram.
    Mudança sem motivo fica PENDENTE: o programa não inventa a justificativa.
    """
    entries = []
    for field in FIELDS:
        if not field.criterion or not field.applies(after):
            continue
        value = after.get(field.key)
        if before is not None and before.get(field.key) == value:
            continue
        suggestion = suggestions[field.key]
        if before is None and value == suggestion.value:
            why, source = "Sugestão confirmada pelo analista", suggestion.origin
        elif before is None and not needs_reason(field, suggestion):
            why, source = "Informado pelo analista", "Ficha de critérios"
        else:
            why, source = reason.strip() or "PENDENTE", "Ficha de critérios"
        name = f"{field.label} disponível" if field in DOCUMENT_FIELDS else field.label
        entries.append((name, field.text(value), why, source))
    known = supplied(before) if before else []
    return entries + [entry for entry in supplied(after) if entry not in known]


def supplied(values: Values) -> list[tuple[str, str, str, str]]:
    """O que foi suprido por falta de documento, no formato das linhas da LogPremissas."""
    entries = []
    if _without_balance(values):
        if values.get("has_cash_book") == 1:
            origin = ("Reconstruído: competência (DRE) − caixa, acumulado", "Aba FluxoCaixa")
        elif _uses_days(values):
            origin = ("Calculado pelos prazos médios", "Ficha de critérios")
        else:
            origin = ("Saldos digitados pelo analista", "Aba BP")
        entries += [
            ("Capital de giro do último exercício", origin[0], "Empresa sem balanço", origin[1]),
            ("Caixa e dívida na data-base", "Informados pelo analista", "Empresa sem balanço", "Aba BP"),
        ]
    if builds_cash_flow(values):
        entries.append(("DFC", "Montada: dois balanços e a DRE", "Empresa sem DFC", "Aba DFCIndireta"))
    year, reference = values.get("last_year"), values.get("reference")
    if values.get("has_current_year") == 0 and year and reference and reference > date(year, 12, 31):
        entries.append(("LTM", "Último exercício completo", "Sem o realizado do ano corrente", "Aba DRE"))
    return entries
