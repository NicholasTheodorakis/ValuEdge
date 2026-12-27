# Onde paramos

Atualizado em 27/12/2026, na primeira parte da Fase 3.

## Pronto

- **Fases 1 e 2 do roteiro fechadas.** A Fase 2 foi fechada pelo Nicholas em 27/12/2026, com três empresas: WEG, Lojas Renner e uma empresa fechada.
- **Ficha de critérios, parte A:** primeira aba do painel. O valuation só roda depois de confirmada.
- **Capital de giro sem balanço:** reconstruído por DRE − caixa (aba FluxoCaixa) ou por prazos médios, com o aviso de informação reduzida.
- **DFC pelo método indireto:** montada com dois balanços e a DRE (aba DFCIndireta), para a empresa sem DFC. O que não fecha vira pergunta para a empresa.
- **DFC montada comparada com a publicada** (WEG e Renner, 2022 a 9M26): `saidas/Comparacao_DFC_montada_x_publicada.xlsx`, fora do Git. Três falhas do método corrigidas na v1.13.
- **Leitura do Excel da empresa, sem IA:** opção "Ler o Excel da empresa" no painel. Ainda não leva nada para o modelo. Exemplo: `saidas/Excel_de_empresa_ficticia.xlsx`.
- **Modelo v1.13** (`modelo/Modelo_Padrao_Valuation_IB_v1.13.xlsx`), feito por script a partir da v1.12. As versões antigas continuam intactas.
  - Parte A (v1.7): EV/EBITDA "n.s.", checagens 18 a 20 e documentos disponíveis.
  - Parte B (v1.8): empresa fechada, regime tributário, desconto de liquidez, quatro múltiplos novos em Comps e anos da média histórica.
  - v1.9: no Presumido e no Simples, o WACC sai sem o benefício fiscal da dívida; a alíquota dos pares tem campo próprio.
  - v1.10: campos da ficha, EBITDA ajustado ou reportado, múltiplos por LTM ou último exercício e checagem 22.
  - v1.11: aba FluxoCaixa, prazos médios, salários e impostos em atraso, checagens 23 a 25.
  - v1.12: aba DFCIndireta, origem da DFC em `Empresa!C65`, SPEs fora do giro (linha 22 da FluxoCaixa e checagem 26).
  - v1.13: dividendos de longo prazo e perdas com clientes na DFC montada; prazos normais de salários (60 dias) e impostos (30 dias), com só o excesso indo para a dívida.
- **Painel** (`Abrir_Valuedge.bat`): empresa fictícia, companhia aberta pela CVM (WEG e Lojas Renner) ou planilha anexada. Na empresa fechada, mostra o equity value total, sem ações nem cotação.
- **Arquivos para experimentar** (em `saidas/`, fora do Git): `Para_Experimentar_v1.13_sem_dfc.xlsx`, `Para_Experimentar_v1.13_salarios_em_atraso.xlsx` e `Excel_de_empresa_ficticia.xlsx` (este na opção "Ler o Excel da empresa"). Os de versões anteriores não abrem no painel.
- **LTM com os trimestres da CVM:** testado com a WEG (30/09/2026) e com a Renner (31/03, 30/06 e 30/09/2026).
- **Lojas Renner:** demonstrações de 2021 a 2025 e trimestres de 2026, com as checagens de origem OK. Sem cotação, WACC nem premissas.

## Pela metade

- **Múltiplos novos (EV/EBIT, P/VP, dividend yield, EV/EBITDA de meio de ciclo):** calculados para os pares, com quartis e mediana. Ainda não geram valor implícito nem barra no football field.
- **Lucro Presumido e Simples Nacional:** o WACC já segue o regime, mas o imposto do fluxo continua sendo uma alíquota sobre o EBIT, digitada pelo analista.
- **Ficha de critérios, parte B** (itens da dívida, ajustes do EBITDA, contas duvidosas, normalização do dono): Fase 3, com a leitura dos arquivos pela IA.
- **Aba FluxoCaixa** é digitada no Excel. O arquivo da empresa já é lido, mas os números só entram no modelo depois do de-para.
- **Setores** (`config/setores.csv`): falta conferir os nomes no site da B3.

## Decisões do Nicholas em aberto

- Empresa fechada de teste: uma decisão da ficha espera o Nicholas. Detalhes só na pasta `clientes/`.
- Sugestão da ficha para "Perdas da DRE" na DFC montada: hoje, crédito de clientes.

## Próxima etapa

Fase 3, segunda parte: responder às perguntas da leitura no painel e, com a chave da API da Anthropic no `.env`, o de-para proposto pela IA e aprovado pelo Nicholas. Depois, a parte B da ficha. O imposto pela receita e os múltiplos no football field ficam na Fase 4.

## Para retomar

- Testes: `uv run pytest`. Todos passavam no fechamento desta etapa.
- **Atenção ao espaço em disco:** em 27/12/2026 o disco C: tinha cerca de 0,3 GB livres. Com o disco cheio, o LibreOffice não consegue gravar e o painel mostra "O LibreOffice não recalculou".
- **LibreOffice bloqueado:** às vezes o Windows recusa abri-lo por alguns segundos ("Acesso negado"), talvez pelo antivírus 360. Espere e tente de novo. Nos testes, rode no máximo dois grupos ao mesmo tempo.
