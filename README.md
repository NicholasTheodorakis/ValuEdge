# Valuedge

Copiloto do analista de Investment Banking para empresas brasileiras não financeiras.

O programa faz o trabalho mecânico: ler as demonstrações financeiras, preencher um modelo padrão de Excel, conferir os números e montar o material. O analista faz o julgamento: premissas, revisão e conclusões.

> **Aviso:** este projeto é educacional e não é recomendação de investimento. Usa apenas dados públicos ou fictícios.

## Situação atual

Em desenvolvimento. MVP previsto para fevereiro de 2027.

| Etapa | Situação |
|---|---|
| Modelo padrão de Excel (DRE, BP, DFC, WACC, DCF, comparáveis, transações, football field, checagens) | Pronto, v1.13 |
| Preencher o modelo sem sobrescrever fórmulas | Pronto |
| Recalcular o modelo e ler os resultados | Pronto |
| Ler dados abertos da CVM (DFP e ITR) | Pronto para duas empresas (WEG e Lojas Renner) |
| Padronizar contas da CVM | Pronto para duas empresas (WEG e Lojas Renner) |
| Painel: anexar planilha no formato do modelo, mudar premissas, ver resultado e checagens, baixar o Excel | Primeira versão pronta |
| Ficha de critérios: o analista confirma as escolhas antes do cálculo | Parte A pronta |
| Empresa sem balanço: capital de giro reconstruído por DRE − caixa ou por prazos médios | Pronto, testado só com empresa fictícia |
| Empresa sem DFC: DFC montada pelo método indireto, com dois balanços e a DRE | Pronto, comparado com a DFC publicada de WEG e Lojas Renner |
| Ler o Excel de uma empresa fechada, em qualquer formato: tabelas, anos, unidade, totais e dúvidas | Leitura pronta; falta classificar as contas |
| Estrutura do pitchbook | A fazer |

## Como os números são conferidos

- Os cálculos ficam no Excel, em fórmulas abertas, e não escondidos no código.
- Uma empresa fictícia passa pelo modelo inteiro, e os resultados são comparados com contas feitas fora da planilha.
- Um balanço que não fecha precisa aparecer como ERRO na aba Checagens.

## Como rodar

Requisitos: [uv](https://docs.astral.sh/uv/) e [LibreOffice](https://www.libreoffice.org/).

1. Copie `.env.example` para `.env` e preencha `LIBREOFFICE_PATH`.
2. Abra o painel com dois cliques em `Abrir_Valuedge.bat` ou com `uv run streamlit run app.py`.
3. Rode os testes com `uv run pytest`.
