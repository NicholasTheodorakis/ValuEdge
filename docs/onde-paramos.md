# Onde paramos

Atualizado em 22/12/2026, ao fim da ficha de critérios (parte A).

## Pronto

- **Ficha de critérios, parte A:** primeira aba do painel. O valuation só roda depois de confirmada.
- **Modelo v1.10** (`modelo/Modelo_Padrao_Valuation_IB_v1.10.xlsx`), feito por script a partir da v1.9. As versões antigas continuam intactas.
  - Parte A (v1.7): EV/EBITDA "n.s.", checagens 18 a 20 e documentos disponíveis.
  - Parte B (v1.8): empresa fechada, regime tributário, desconto de liquidez, quatro múltiplos novos em Comps e anos da média histórica.
  - v1.9: no Presumido e no Simples, o WACC sai sem o benefício fiscal da dívida; a alíquota dos pares tem campo próprio.
  - v1.10: campos da ficha, EBITDA ajustado ou reportado, múltiplos por LTM ou último exercício e checagem 22.
- **Painel** (`Abrir_Valuedge.bat`): empresa fictícia, companhia aberta pela CVM (WEG) ou planilha anexada. Na empresa fechada, mostra o equity value total, sem ações nem cotação.
- **Arquivos para experimentar** (em `saidas/`, fora do Git): `Para_Experimentar_v1.9_aberta.xlsx` e `Para_Experimentar_v1.9_fechada.xlsx`.

## Pela metade

- **Múltiplos novos (EV/EBIT, P/VP, dividend yield, EV/EBITDA de meio de ciclo):** calculados para os pares, com quartis e mediana. Ainda não geram valor implícito nem barra no football field.
- **Lucro Presumido e Simples Nacional:** o WACC já segue o regime, mas o imposto do fluxo continua sendo uma alíquota sobre o EBIT, digitada pelo analista.
- **Ficha de critérios, parte B** (itens da dívida, ajustes do EBITDA, contas duvidosas, normalização do dono): Fase 3, com a leitura dos arquivos pela IA.
- **Setores** (`config/setores.csv`): falta conferir os nomes no site da B3.

## Decisões do Nicholas em aberto

Nenhuma.

## Próxima etapa

Capital de giro sem balanço (DRE − caixa), pedido pelo Nicholas em 22/12/2026. O imposto pela receita e os múltiplos no football field ficam na Fase 4.

## Para retomar

- Testes: `uv run pytest`. Todos passavam no fechamento desta etapa.
- **Atenção ao espaço em disco:** em 22/12/2026 o disco C: ficou com menos de 300 MB livres (depois, cerca de 1,2 GB). Com o disco cheio, o LibreOffice não consegue gravar e o painel mostra "O LibreOffice não recalculou".
