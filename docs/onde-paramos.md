# Onde paramos

Atualizado em 27/12/2026, no fechamento da Fase 2.

## Pronto

- **Fases 1 e 2 do roteiro fechadas.** A Fase 2 foi fechada pelo Nicholas em 27/12/2026, com três empresas: WEG, Lojas Renner e uma empresa fechada.
- **Ficha de critérios, parte A:** primeira aba do painel. O valuation só roda depois de confirmada.
- **Capital de giro sem balanço:** reconstruído por DRE − caixa (aba FluxoCaixa) ou por prazos médios, com o aviso de informação reduzida.
- **DFC pelo método indireto:** montada com dois balanços e a DRE (aba DFCIndireta), para a empresa sem DFC. O que não fecha vira pergunta para a empresa.
- **Modelo v1.12** (`modelo/Modelo_Padrao_Valuation_IB_v1.12.xlsx`), feito por script a partir da v1.11. As versões antigas continuam intactas.
  - Parte A (v1.7): EV/EBITDA "n.s.", checagens 18 a 20 e documentos disponíveis.
  - Parte B (v1.8): empresa fechada, regime tributário, desconto de liquidez, quatro múltiplos novos em Comps e anos da média histórica.
  - v1.9: no Presumido e no Simples, o WACC sai sem o benefício fiscal da dívida; a alíquota dos pares tem campo próprio.
  - v1.10: campos da ficha, EBITDA ajustado ou reportado, múltiplos por LTM ou último exercício e checagem 22.
  - v1.11: aba FluxoCaixa, prazos médios, salários e impostos em atraso, checagens 23 a 25.
  - v1.12: aba DFCIndireta, origem da DFC em `Empresa!C65`, SPEs fora do giro (linha 22 da FluxoCaixa e checagem 26).
- **Painel** (`Abrir_Valuedge.bat`): empresa fictícia, companhia aberta pela CVM (WEG e Lojas Renner) ou planilha anexada. Na empresa fechada, mostra o equity value total, sem ações nem cotação.
- **Arquivos para experimentar** (em `saidas/`, fora do Git): `Para_Experimentar_v1.12_sem_dfc.xlsx` e `Para_Experimentar_v1.12_sem_balanco.xlsx`. Os arquivos da v1.11 são da versão anterior do modelo.

- **LTM com os trimestres da CVM:** testado com a WEG (30/09/2026) e com a Renner (31/03, 30/06 e 30/09/2026).
- **Lojas Renner:** demonstrações de 2021 a 2025 e trimestres de 2026, com as checagens de origem OK. Sem cotação, WACC nem premissas.

## Pela metade

- **Múltiplos novos (EV/EBIT, P/VP, dividend yield, EV/EBITDA de meio de ciclo):** calculados para os pares, com quartis e mediana. Ainda não geram valor implícito nem barra no football field.
- **Lucro Presumido e Simples Nacional:** o WACC já segue o regime, mas o imposto do fluxo continua sendo uma alíquota sobre o EBIT, digitada pelo analista.
- **Ficha de critérios, parte B** (itens da dívida, ajustes do EBITDA, contas duvidosas, normalização do dono): Fase 3, com a leitura dos arquivos pela IA.
- **Aba FluxoCaixa** é digitada no Excel. A leitura automática entra com o Excel do cliente (Fase 3).
- **Setores** (`config/setores.csv`): falta conferir os nomes no site da B3.

## Decisões do Nicholas em aberto

Nenhuma.

## Próxima etapa

Fase 3: leitura do Excel do cliente, com o de-para proposto pela IA e aprovado pelo Nicholas, e a parte B da ficha. Precisa da chave da API da Anthropic no `.env`. Antes, se fizer sentido, comparar a DFC montada com a publicada pela WEG e pela Renner. O imposto pela receita e os múltiplos no football field ficam na Fase 4.

## Para retomar

- Testes: `uv run pytest`. Todos passavam no fechamento desta etapa.
- **Atenção ao espaço em disco:** em 27/12/2026 o disco C: tinha cerca de 0,3 GB livres. Com o disco cheio, o LibreOffice não consegue gravar e o painel mostra "O LibreOffice não recalculou".
- **LibreOffice bloqueado:** às vezes o Windows recusa abri-lo por alguns segundos ("Acesso negado"), talvez pelo antivírus 360. Espere e tente de novo. Nos testes, rode no máximo dois grupos ao mesmo tempo.
