# Backlog

## Modelo v1.1 (concluído em 16/12/2026)
- [x] **Cabeçalho da data-base.** No Excel em português, `DRE!H4`, `BP!H4` e `DFC!H4` mostravam "30/09/yyyy" em vez de "30/09/2026".
- [x] **Lista suspensa da aba Mapeamento.** `Mapeamento!H7:H506` perdia a lista de códigos quando o programa salvava o arquivo.

## Modelo v1.7 (Fase 1, parte A, concluída em 22/12/2026)
- [x] EV/EBITDA "n.s." com EBITDA zero ou negativo em Comps e Transacoes.
- [x] Checagens 18 (centro da sensibilidade), 19 (valor terminal acima de 75%) e 20 (balanço preenchido).
- [x] Campos "Balanço disponível" e "DFC disponível", com o status SEM DADOS.

## Modelo v1.8 (Fase 1, parte B, concluída em 22/12/2026)
- [x] Aba Empresa: tipo de empresa, regime tributário e desconto de liquidez.
- [x] Prêmio de risco específico: usa o `WACC!C13`, que já existia.
- [x] Comps: EV/EBIT, P/VP, dividend yield e EV/EBITDA de meio de ciclo.
- [x] Empresa fechada: equity value total no lugar do valor por ação, sem cotação.
- [x] Premissas: anos usados na média histórica (1 a 5).

## Ficou para depois da v1.8
- [x] Benefício fiscal da dívida no WACC só no Lucro Real. (Nicholas, 22/12/2026; modelo v1.9)
- [x] Valor sugerido para aplicar o desconto de liquidez às transações: não. (Nicholas, 22/12/2026)
- [x] Tipo de empresa, regime e desconto de liquidez no painel. (ficha de critérios, 22/12/2026)

## Ficha de critérios
- [x] Parte A: empresa, documentos disponíveis e critérios, com sugestão, origem, pendências, registro e memória. (modelo v1.10, 22/12/2026)
- [ ] **Conferir os nomes dos setores** em `config/setores.csv` com o site da B3 (coleta automática proibida).
- [ ] Registrar quem enviou os arquivos da empresa fechada, quando e se são auditados. Entra com a leitura do Excel do cliente.
- [ ] Parte B (Fase 3, com IA): itens candidatos à dívida líquida, ajustes do EBITDA, contas com confiança baixa, normalização do dono, anos do ciclo e negócio principal.

## Fase 4 (premissas e DCF)
- [ ] Lucro Presumido e Simples: calcular o imposto pela receita. Hoje, o analista digita a alíquota efetiva sobre o EBIT. (Fase 4 confirmada pelo Nicholas em 22/12/2026)
- [ ] Valor implícito e barra no football field para EV/EBIT, P/VP e EV/EBITDA de meio de ciclo, com os múltiplos em destaque por setor. (Fase 4 confirmada pelo Nicholas em 22/12/2026)
- [ ] Gerador de premissas por convergência (valor inicial, valor final e ano em que começa).
- [ ] Checagem "reinvestimento implícito na perpetuidade" (1 − FCFF ÷ NOPAT contra g ÷ ROIC).
- [ ] Valor terminal pela fórmula de value driver, com o ROIC na perpetuidade como premissa.
- [ ] Horizonte de 5 ou 10 anos, com campo na aba Empresa.
- [ ] Alerta de necessidade de capital por cenário (caixa + FCFF acumulado).

## Fase 5
- [ ] Coluna "Como é calculado" em DRE, BP, DFC, Projecao, WACC e DCF.

## Fase 3 (Excel da empresa e parte B da ficha)
- [x] Ler o Excel ou CSV da empresa sem IA: tabelas, períodos, unidade, sinais, totais e perguntas. (27/12/2026)
- [ ] Ler cabeçalho por trimestre (1T25) e tabela com um único ano.
- [ ] Responder às perguntas da leitura no painel (unidade, tipo da tabela, até quando é realizado).
- [ ] De-para conta a conta com IA, com nível de confiança e aprovação do Nicholas. Precisa da chave da API.
- [ ] Salvar o de-para aprovado por empresa e reutilizar sem IA.
- [ ] Levar os números aprovados para DRE, BP, DFC e FluxoCaixa, com a origem na aba Fontes.

## Informação incompleta
- [x] Aviso "informação reduzida" no Excel e no painel quando faltar documento. (modelo v1.11, 22/12/2026)
- [ ] Aviso "informação reduzida" nos slides do pitchbook, quando o gerador existir.
- [x] Reconstruir o capital de giro sem balanço (DRE − caixa, ou prazos médios da ficha). (modelo v1.11, 22/12/2026)
- [x] Validar a reconstrução do giro com uma empresa fechada real, autorizada pelo Nicholas. (23/12/2026)
- [ ] Preencher a aba FluxoCaixa a partir do Excel da empresa (hoje, digitada). Entra com a leitura do Excel do cliente.
- [x] Montar a DFC pelo método indireto a partir de dois balanços e da DRE, para a empresa com balanço e sem DFC, e marcar isso na aba Fontes. (modelo v1.12, 27/12/2026)
- [x] Validar a DFC indireta com empresas que publicam a própria DFC. (WEG e Renner, 27/12/2026; três falhas corrigidas na v1.13)
- [x] Separar o nível normal do atraso em salários e impostos, com prazos na ficha. (Nicholas, 27/12/2026; modelo v1.13)
- [ ] Projeção: avisar quando o plano da empresa tiver parcelas de dívidas que já estão na dívida líquida (Fase 4, com a leitura da projeção).
- [x] Aba FluxoCaixa: linha própria para o IR/CSLL de SPEs e de outras empresas, com pergunta na ficha e checagem 26. (Nicholas, 27/12/2026; modelo v1.12)
- [x] Marcar no painel se a empresa tem balanço e DFC. (ficha de critérios, 22/12/2026)

## Próximas etapas
- [x] Ler a DFP e o ITR de uma companhia aberta nos dados abertos da CVM. (WEG, 16/12/2026)
- [x] Fazer o de-para das contas da CVM para o Catalogo do modelo. (WEG, 16/12/2026)
- [x] Registrar a origem de cada número na aba Fontes durante o preenchimento. (16/12/2026)
- [x] Testar o de-para com outra empresa, de outro setor. (Lojas Renner, varejo, 27/12/2026)
- [ ] Conferir a D&A da DFC com a da DVA em toda companhia aberta (a CVM publica as duas).
- [ ] Checagens 10 (margem projetada) e 15 (equity value positivo) dão ALERTA quando as premissas ainda estão vazias. Deveriam ficar PENDENTE, porque não há o que alertar.
- [ ] Ficha parte B: perguntar se "obrigações com administradoras de cartões" é capital de giro ou dívida, quando a empresa tiver essa conta.
- [ ] Empresa com braço financeiro (ex.: varejista com cartão próprio): avisar e separar os dois negócios.
- [ ] Baixar de novo os arquivos da CVM quando sair um ITR ou uma DFP (hoje, o programa usa a cópia já baixada).
- [ ] Ler das notas explicativas o que a CVM não publica em tabela: arrendamentos, risco sacado, vencimentos da dívida.

## Divergências a investigar
- [ ] **Divergência conhecida: capex da WEG no 2T26 e no 3T26.** Release 794,9 e 905,4; programa e notas do ITR 778,9 e 863,0 (R$ mi). Diferença de 16,0 e 42,4. O release parece não descontar o intangível dos trimestres anteriores; a conta fecha nos dois trimestres. Falta só a confirmação do RI da WEG. Não trava nada: o programa usa a DFC.
- [x] **Renner, capex de 2025:** investimento contratado (858,4) contra investimento pago (800,0). (release do 4T25, 27/12/2026)
- [x] **Renner, EBITDA do 4T25:** ajustes da empresa de 118,9, menos D&A 11,6 maior na DFC. (release do 4T25, 27/12/2026)
- [x] Bloquear o valuation enquanto houver ERRO na aba Checagens. (16/12/2026)
- [x] Criar a primeira versão do painel (`app.py`). (16/12/2026)

## Próximas versões do painel
- [x] Escolher uma companhia aberta e trazer os dados da CVM. (WEG, 16/12/2026)
- [ ] Anexar Excel desorganizado ou PDF, com revisão da classificação das contas pelo analista.
- [ ] Editar comparáveis, transações e dados da empresa no painel (hoje, só no Excel).
- [x] Registrar em LogPremissas a troca do critério de IFRS 16. (ficha de critérios, 22/12/2026)
- [ ] Registrar em LogPremissas a troca do método do valor terminal.
- [ ] Layout em janela estreita: os números do topo ficam cortados e os rótulos do football field se sobrepõem.
- [ ] Esconder o aviso em inglês do Streamlit que aparece ao abrir.
- [ ] Gerar a estrutura do pitchbook.

## Decisões de finanças para o Nicholas
- [x] **IFRS 16 no DCF.** Resolvido na v1.2 com a premissa de novos arrendamentos. (16/12/2026)
- [ ] **Horizonte de projeção.** Avaliar um modelo de 10 anos para empresas em crescimento, como a WEG.
- [ ] **Comparáveis da WEG.** Escolher os pares e preencher a aba Comps, para ter uma segunda referência de valor.
- [ ] **Cenários otimista e pessimista da WEG.** Só o base está preenchido.
- [x] **WACC da WEG.** 14,2%, partindo do juro dos EUA. (16/12/2026)
- [ ] **Melhorar as estimativas do WACC da WEG.** Custo da dívida em reais (nota de empréstimos) e beta de mercados emergentes (planilha do Damodaran).
- [ ] **Atualizar a cotação e os dados de mercado da WEG** antes de apresentar: hoje são fixos, com data de dezembro de 2026.
- [x] **Alíquota da WEG.** 17% no ano 1, subindo em linha reta até 34% no ano 5. (16/12/2026)
- [x] **Dividendos declarados e não pagos.** Ficam fora da dívida líquida, salvo contrato ou covenant que os inclua. (16/12/2026)
- [ ] **Covenants da WEG.** Conferir na nota de empréstimos se há cláusula que inclua os dividendos a pagar (R$ 4,6 bi em 30/09/2026).
- [ ] **Sazonalidade do ano 1.** O período parcial é proporcional aos dias. Em empresas sazonais, como varejo no 4º trimestre, avaliar usar o peso do trimestre.
