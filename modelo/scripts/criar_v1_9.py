"""Cria o modelo v1.9 a partir do v1.8. O v1.8 é só lido, nunca alterado.

Uso: uv run python modelo/scripts/criar_v1_9.py

O que muda:
1. WACC: no Lucro Presumido e no Simples, os juros não reduzem o imposto. O custo da dívida e
   o beta realavancado saem sem o benefício fiscal.
2. Comps: a alíquota dos pares vira um campo próprio. Eles são companhias abertas no Lucro
   Real, e a alíquota da empresa avaliada distorceria o beta desalavancado deles.
"""

from copy import copy
from pathlib import Path

import openpyxl
from criar_v1_7 import add, replace, restore_chart
from openpyxl.worksheet.datavalidation import DataValidation

FOLDER = Path(__file__).resolve().parent.parent
SOURCE = FOLDER / "Modelo_Padrao_Valuation_IB_v1.8.xlsx"
TARGET = FOLDER / "Modelo_Padrao_Valuation_IB_v1.9.xlsx"


def tax_shield(book: openpyxl.Workbook) -> None:
    """Benefício fiscal da dívida só no Lucro Real."""
    sheet = book["WACC"]
    replace(sheet, "B9", "Alíquota de IR/CSLL", "Alíquota de IR/CSLL que os juros reduzem")
    replace(sheet, "C9", "=Empresa!$C$13", '=IF(Empresa!$C$40="Lucro Real",Empresa!$C$13,0)')
    replace(
        sheet, "E9",
        "Vem da aba Empresa.",
        "Lucro Real: a da aba Empresa. Presumido e Simples: 0%, porque os juros não reduzem o imposto.",
    )
    replace(
        sheet, "E16",
        "Benefício fiscal dos juros.",
        "Benefício fiscal dos juros (só no Lucro Real).",
    )

    company = book["Empresa"]
    replace(
        company, "D13",
        "34% = IR 25% + CSLL 9% (regra geral). Vale para o ano 5, a perpetuidade e o WACC.",
        "34% = IR 25% + CSLL 9% (regra geral). Vale para o ano 5, a perpetuidade e, no Lucro Real, o WACC.",
    )
    replace(
        company, "D40",
        "No Presumido e no Simples, digite em C13 a alíquota efetiva sobre o EBIT.",
        "Presumido e Simples: digite em C13 a alíquota efetiva sobre o EBIT. "
        "O WACC sai sem o benefício fiscal da dívida.",
    )
    replace(
        book["Checagens"], "G28",
        "Presumido e Simples: o imposto vem da receita e os juros não o reduzem. Conferir a "
        "alíquota (Empresa!C13) e o benefício fiscal da dívida no WACC.",
        "Presumido e Simples: conferir se Empresa!C13 traz a alíquota efetiva sobre o EBIT. "
        "O WACC já sai sem o benefício fiscal da dívida.",
    )


def peers_tax_rate(book: openpyxl.Workbook) -> None:
    """Desalavanca o beta dos pares pela alíquota deles, não pela da empresa avaliada."""
    sheet = book["Comps"]
    add(sheet, "T4", "Alíquota de IR/CSLL dos pares", "B5")
    add(sheet, "T5", 0.34, "X5")
    sheet["T5"].number_format = sheet["S7"].number_format
    sheet["T5"].alignment = copy(sheet["S7"].alignment)
    percent = DataValidation(type="decimal", operator="between", formula1="0", formula2="0.99")
    percent.error = "Digite um percentual entre 0% e 99%."
    percent.showErrorMessage = True
    percent.add("T5")
    sheet.add_data_validation(percent)
    for row in range(7, 17):
        beta, debt = f"R{row}", f"S{row}"
        replace(
            sheet, f"T{row}",
            f'=IFERROR(IF(OR({beta}="",{debt}=""),"",{beta}/(1+(1-Empresa!$C$13)*{debt})),"")',
            f'=IFERROR(IF(OR({beta}="",{debt}="",$T$5=""),"",{beta}/(1+(1-$T$5)*{debt})),"")',
        )


def main() -> None:
    book = openpyxl.load_workbook(SOURCE)
    tax_shield(book)
    peers_tax_rate(book)
    replace(book["LEIAME"], "C30", "v1.8 — dezembro/2026.", "v1.9 — dezembro/2026.")
    book.save(TARGET)
    restore_chart(SOURCE, TARGET)
    print(f"Gravado: {TARGET.name}")


if __name__ == "__main__":
    main()
