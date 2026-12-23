# Onde paramos

Atualizado em 22/12/2026, ao fim do capital de giro sem balanço.

## Pronto

- **Ficha de critérios, parte A:** primeira aba do painel. O valuation só roda depois de confirmada.
- **Capital de giro sem balanço:** reconstruído por DRE − caixa (aba FluxoCaixa) ou por prazos médios, com o aviso de informação reduzida.
- **Modelo v1.11** (`modelo/Modelo_Padrao_Valuation_IB_v1.11.xlsx`), feito por script a partir da v1.10. As versões antigas continuam intactas.
  - Parte A (v1.7): EV/EBITDA "n.s.", checagens 18 a 20 e documentos disponíveis.
  - Parte B (v1.8): empresa fechada, regime tributário, desconto de liquidez, quatro múltiplos novos em Comps e anos da média histórica.
  - v1.9: no Presumido e no Simples, o WACC sai sem o benefício fiscal da dívida; a alíquota dos pares tem campo próprio.
  - v1.10: campos da ficha, EBITDA ajustado ou reportado, múltiplos por LTM ou último exercício e checagem 22.
  - v1.11: aba FluxoCaixa, prazos médios, salários e impostos em atraso, checagens 23 a 25.
- **Painel** (`Abrir_Valuedge.bat`): empresa fictícia, companhia aberta pela CVM (WEG) ou planilha anexada. Na empresa fechada, mostra o equity value total, sem ações nem cotação.
- **Arquivos para experimentar** (em `saidas/`, fora do Git): `Para_Experimentar_v1.11_aberta.xlsx`, `Para_Experimentar_v1.11_sem_balanco.xlsx` e `Para_Experimentar_v1.11_salarios_em_atraso.xlsx`.

## Pela metade

- **Múltiplos novos (EV/EBIT, P/VP, dividend yield, EV/EBITDA de meio de ciclo):** calculados para os pares, com quartis e mediana. Ainda não geram valor implícito nem barra no football field.
- **Lucro Presumido e Simples Nacional:** o WACC já segue o regime, mas o imposto do fluxo continua sendo uma alíquota sobre o EBIT, digitada pelo analista.
- **Ficha de critérios, parte B** (itens da dívida, ajustes do EBITDA, contas duvidosas, normalização do dono): Fase 3, com a leitura dos arquivos pela IA.
- **Aba FluxoCaixa** é digitada no Excel. A leitura automática entra com o Excel do cliente (Fase 3). Falta testar com um caso real.
- **Setores** (`config/setores.csv`): falta conferir os nomes no site da B3.

## Decisões do Nicholas em aberto

Nenhuma.

## Próxima etapa

A confirmar com o Nicholas. Sugestão: montar a DFC pelo método indireto a partir de dois balanços e da DRE, para a empresa que tem balanço e não tem DFC. É regra do CLAUDE.md, ainda não foi feita e combina com a Fase 2 do roteiro (DRE, BP, DFC e LTM). O imposto pela receita e os múltiplos no football field ficam na Fase 4.

## Para retomar

- Testes: `uv run pytest`. Todos passavam no fechamento desta etapa.
- **Atenção ao espaço em disco:** em 22/12/2026 o disco C: tinha cerca de 1,1 GB livres, e "uv cache clean" não mudou isso. Com o disco cheio, o LibreOffice não consegue gravar e o painel mostra "O LibreOffice não recalculou".
- **LibreOffice bloqueado:** às vezes o Windows recusa abri-lo por alguns segundos ("Acesso negado"), talvez pelo antivírus 360. Espere e tente de novo. Nos testes, rode no máximo dois grupos ao mesmo tempo.
