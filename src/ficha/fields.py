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
    applies: Callable[[Values], bool] = lambda values: True
    help: str | None = None

    def text(self, value: CellValue) -> str:
        """Valor como o analista lê: 1 vira 'Pós-IFRS 16', 0,34 vira '34%'."""
        if value in (None, ""):
            return "(vazio)"
        if self.options:
            return self.options.get(value, str(value))
        if isinstance(value, date):
            return f"{value:%d/%m/%Y}"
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
FIELDS = COMPANY_FIELDS + DOCUMENT_FIELDS + CRITERIA_FIELDS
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
        "has_balance": int(not declared_absent and typed("BP", "GH", range(8, 60))),
        "has_cash_flow": int(workbook[SHEET]["C36"].value != 0 and typed("DFC", "CDEFG", range(9, 41))),
        "has_current_year": int(typed("DRE", "I", range(8, 31))),
    }


class Suggester:
    """Sugere o valor de cada campo a partir do arquivo, da última ficha e dos padrões."""

    def __init__(
        self,
        workbook: Workbook,
        defaults: Values,
        from_cvm: bool = False,
        recall: Callable[[str | None, str | None], tuple[Values, date] | None] = lambda cnpj, name: None,
    ) -> None:
        self.stored = read_values(workbook)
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
    if not _has_discount(values):
        cells |= {"C41": 0, "C42": 0}
    if not _is_open(values):
        cells["C5"] = None
    return {SHEET: cells | {CONFIRMED_CELL: today}}


def needs_reason(field: Field, suggestion: Suggestion) -> bool:
    """Setor ou regime sem sugestão é um fato que o analista informa; a alíquota é uma premissa."""
    return field.criterion and (suggestion.value not in (None, "") or field.key == "tax_rate")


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
    return entries
