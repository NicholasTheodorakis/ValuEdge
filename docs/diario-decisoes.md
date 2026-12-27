# Diário de decisões

Registro das decisões relevantes, da mais recente para a mais antiga.

## 27/12/2026 — Fase 3, primeira parte: leitura do Excel da empresa, sem IA

- **O que faz:** abre um .xlsx ou .csv em qualquer formato e acha as tabelas, os anos ou meses, a unidade, os sinais, as linhas que são soma de outras e a posição de cada número no arquivo (para a aba Fontes). Lê também o balancete do sistema contábil, com débito, crédito e código da conta.
- **O que não faz:** classificar as contas. Isso é do de-para, que usa IA e a aprovação do Nicholas.
- **Por que achar os totais antes do de-para:** sem isso, o total e o detalhe entrariam no modelo e o valor contaria duas vezes.
- **Dúvida vira pergunta:** unidade não escrita, tabela não identificada, fim do realizado, total que não bate, detalhe que só existe em alguns anos, sinal trocado, balanço que não fecha, célula com erro. O programa mostra a linha e não corrige nada sozinho.
- **Exceção assumida:** balancete sem unidade escrita é lido em R$, com aviso, porque é assim que o sistema contábil exporta.
- **Onde aparece:** no painel, opção "Ler o Excel da empresa". Nada sai do computador e nada entra no modelo ainda.
- **Limites:** arquivo .xls antigo precisa ser salvo como .xlsx; cabeçalho só com trimestre (1T25) ainda não é lido; tabela com um único ano também não.
- Testes só com empresas e números fictícios.

## 27/12/2026 — DFC montada × publicada (WEG e Renner) e modelo v1.13

- **O teste:** WEG e Renner foram tratadas como se não tivessem DFC. O programa montou a DFC de 2022 a 2025 e dos 9 meses de 2026 e o resultado foi comparado com a publicada, linha a linha.
- **O total sempre bateu:** a variação do caixa é idêntica nos cinco períodos das duas empresas. A divisão entre operações, investimentos e financiamentos tinha três falhas do método, que a prova do caixa não pega.
- **Falha 1, dividendos a pagar no longo prazo:** contavam como caixa das operações. Na WEG de 2025 eram R$ 3.464 mi. Agora têm linha de detalhe no balanço (BP, linha 66) e entram nos dividendos.
- **Falha 2, perda de crédito com clientes:** era tratada como baixa de ativo e inflava as operações e o capex no mesmo valor (Renner, R$ 951 mi em 2025). Agora a ficha pergunta o que são as perdas da DRE. Sugestão do programa: crédito de clientes.
- **Falha 3, depreciação de direito de uso em branco:** contava como zero e ia para o capex. Agora, se houver direito de uso no balanço, fica PENDENTE.
- **Diferença no caixa das operações, em R$ mi:** WEG 2025, de 3.665 para 243; Renner 2025, de 1.604 para 653. Dos 653, 517 são a depreciação de direito de uso, que a CVM não traz em tabela.
- **Causas que ficam, com o valor conferido:**
  - IR retido na fonte sobre o JCP: a empresa declara o bruto e paga o líquido (R$ 231 mi na WEG e R$ 106 mi na Renner em 2025);
  - plano de ações: aumenta o PL sem entrar caixa (R$ 43 mi na Renner em 2025);
  - aplicações financeiras: a Renner publica no operacional, o programa mostra no investimento;
  - capex da WEG em 2025, diferença de R$ 466 mi: câmbio sobre os ativos 467, perda na baixa 150, ativos de empresas compradas acima do valor pago −152.
- **Causa provável, sem valor conferido:** conversão das controladas do exterior nas contas de giro da WEG.
- **Onde o método é fraco:** grupo com controladas no exterior. Em empresa fechada só no Brasil, esse efeito quase não existe.
- **Salários e impostos em atraso (decisão do Nicholas):** impostos em aberto acima de 30 dias e salários acima de 60 dias são dívida; o nível normal fica no giro. Antes, a escolha levava o saldo inteiro para um lado. Os dois prazos são campos da ficha, com 60 e 30 como sugestão.
- **Regra para a projeção:** quando o atraso vai para a dívida, as parcelas que o pagam saem da projeção, para não contar duas vezes.
- Script: `modelo/scripts/criar_v1_13.py`. Com balanço e DFC, nenhum número muda da v1.12 para a v1.13.

## 27/12/2026 — Causa das três divergências com os números das empresas

- **Hipótese "4T = ano − 9 meses" descartada:** os 9 meses de 2025 têm a mesma receita, EBIT, lucro e caixa no ITR original e na coluna comparativa de 2026, nas duas empresas. A diferença da Renner aparece também no ano inteiro, não só no 4T.
- **Hipótese "software" descartada:** os dois lados incluem o intangível. **Hipótese "direito de uso" descartada:** ele não está em nenhum dos dois.
- **Renner, EBITDA do 4T25 (R$ 1.116,2 mi × R$ 1.008,9 mi): causa encontrada.** São os ajustes da empresa: baixa de ativos 99,1, participações estatutárias 15,2 e plano de opções 4,6, no total de 118,9. No sentido contrário, a D&A da DFC é 11,6 maior que a do release. 118,9 − 11,6 = 107,3, a diferença exata. O release não explica por que a D&A dele é menor (45 mi no ano).
- **Renner, capex de 2025 (R$ 858,4 mi × R$ 800,0 mi): causa encontrada.** O release mostra o investimento contratado; o programa, o que foi pago. O próprio release usa 800,0 no fluxo de caixa livre.
- **WEG, capex do 3T26 (R$ 905,4 mi × R$ 863,0 mi) e do 2T26 (R$ 794,9 mi × R$ 778,9 mi): conta encontrada, sem confirmação da empresa.**
  - De 1T25 a 1T26 os dois números são iguais em todos os trimestres. O do programa é igual ao das notas de imobilizado e intangível do ITR (2.207,8 + 56,3 nos 9 meses).
  - **Hipótese "2T26 reapresentado" descartada:** o programa já calcula o 3T como 9 meses menos 6 meses. Só existe a versão 1 dos três ITRs de 2026, e o 2T26 é 794,9 tanto no release do 2T26 quanto no do 3T26. A diferença também aparece nos 9 meses (58,4), que não dependem do 2T.
  - **Hipótese "aquisição de empresa ou participação" descartada:** os R$ 26,1 mi da Sanelec são todos do 1T26, quando os números batem. No 2T26 e no 3T26 não houve compra nem venda. O imobilizado de negócios adquiridos nos 9 meses é de R$ 0,3 mi.
  - **A conta que chega ao número do release:** acumulado de imobilizado e intangível, menos só o imobilizado do período anterior. No 3T26: 2.207,8 + 56,3 − 1.358,7 = 905,4. No 2T26: 1.358,7 + 1,2 + 42,4 − 607,4 = 794,9 (o 1,2 é a reclassificação do ágio da Heresite para o imobilizado).
  - **Leitura:** o release parece não descontar o intangível já contado nos trimestres anteriores (14,8 no 2T26 e 42,4 no 3T26). É uma dedução pelos números, não uma informação da WEG.
  - Também descartados: software, direito de uso e conversão cambial.
  - O programa mantém o número da DFC.
- **Fontes:** releases do 4T25 da Renner e do 3T26 da WEG, ITRs da WEG de 30/06/2026 e 30/09/2026, notícias sobre o release do 2T26 e dados abertos da CVM. Consulta em 27/12/2026.

## 27/12/2026 — Fase 2 fechada

- **Decisão do Nicholas:** fechar a Fase 2 com três empresas: WEG, Lojas Renner e uma empresa fechada real.
- **Critério:** três empresas com as checagens de origem OK.
  - WEG e Renner: balanço, caixa e PL OK.
  - Empresa fechada: não tem balanço, então essas três checagens ficam SEM DADOS. Vale a prova possível sem balanço: a DFC fecha com o caixa em todos os anos (checagem 23 OK).
- **O que esta validação não cobre:** a leitura automática do Excel de uma empresa fechada, que é da Fase 3. Os dados da empresa fechada foram passados ao modelo por um roteiro feito só para ela.

## 27/12/2026 — Lojas Renner pela CVM: segunda companhia aberta, de outro setor

- **Resultado:** checagens 1, 2 e 3 (balanço, caixa e PL) OK, com diferença zero, em 31/03, 30/06 e 30/09/2026. Receita, lucro bruto, EBIT, lucro líquido, os três blocos da DFC, ativo total e PL iguais aos publicados em 2021 a 2025 e nos acumulados de 2025 e 2026.
- **LTM testado nos três trimestres.** Em 30/09/2026, a receita de R$ 15.930,0 mi fecha por dois caminhos: ano + acumulado − acumulado anterior, e soma dos quatro trimestres.
- **Erro silencioso encontrado e corrigido:** a Renner escreve "Depreciações e amortizações", no plural, e o programa só reconhecia o singular. A D&A caía em "outros ajustes" e o EBITDA de 2025 saía R$ 1.291 mi menor, com as checagens 1 a 3 OK. Agora:
  - o plural é reconhecido;
  - DFC sem D&A vira PENDENTE, com aviso. Nenhuma checagem de soma perceberia essa falta;
  - a D&A lida foi conferida com uma segunda fonte, a DVA (conta 7.04.01): R$ 1.290,958 mi em 2025 e R$ 1.244,254 mi em 2024.
- **Outras regras novas do de-para:** imposto pago, imposto total somado de volta na DFC (o programa separa corrente e diferido pela DRE), venda de ativos fixos, compra de controladas, aumento de capital e recompra de ações. A leitura da WEG não mudou em nenhum dos 438 valores.
- **O que o programa não adivinha:** "Captações e amortização de empréstimos" numa linha só fica em outros, com revisão. "Obrigações com administradoras de cartões" (R$ 2,4 bi em 30/09/2026) fica em outros passivos, marcada para o analista decidir se é giro ou dívida.
- **Limite do escopo:** a Renner tem um braço financeiro (Realize). A receita e as perdas de crédito dele estão dentro do EBITDA consolidado, e os recebíveis do cartão, dentro do giro. As demonstrações servem para validar a leitura; um valuation pediria separar os dois negócios.
- **Sem premissas:** cotação, WACC e projeções não foram preenchidos. O valuation da Renner fica PENDENTE.
- **Leitura mais rápida:** os arquivos da CVM ficam na memória depois da primeira leitura e são relidos se o arquivo mudar.

## 27/12/2026 — Mesmo perímetro na DRE e no caixa: SPEs fora do capital de giro

- **Decisão do Nicholas (regra geral):** o capital de giro reconstruído usa o mesmo perímetro nos dois lados, DRE e caixa. O que não passa pelo caixa enviado pela empresa fica fora.
- **O problema:** o resultado das SPEs já tinha linha própria, mas o IR/CSLL delas não. Com a DRE consolidada, o imposto das SPEs virava "IR/CSLL a pagar" da empresa e entrava no giro. A prova do caixa fechava mesmo assim, porque o erro aparece igual no saldo e na variação.
- **A correção (modelo v1.12):** `FluxoCaixa`, linha 22, "do qual: IR/CSLL de SPEs e outras empresas". Sai do saldo, da prova do caixa e da conta de dias de impostos em atraso.
- **Para não depender de alguém perceber:**
  - pergunta obrigatória na ficha, "A DRE inclui SPEs ou outras empresas que não estão no fluxo de caixa?". Sem resposta, o valuation não sai;
  - checagem 26: ALERTA quando a resposta é sim e nenhuma linha está marcada;
  - a mesma checagem também dá ALERTA quando o resultado das SPEs foi digitado e o IR/CSLL ficou vazio em algum ano, que foi o caso que revelou o problema. Sem imposto, digita-se 0.

## 27/12/2026 — Modelo v1.12: DFC pelo método indireto

- **Para quem:** empresa que tem balanço e DRE e não tem DFC. É o caso comum da empresa fechada.
- **Como funciona:** aba nova `DFCIndireta`, com as mesmas linhas da aba DFC, toda em fórmula. Cada linha do balanço entra em um lugar só: giro, investimento ou financiamento. Precisa de dois balanços seguidos.
- **O que o balanço não mostra e o analista digita:** a D&A (aba DFC, linha 9) e o pagamento de arrendamentos (aba DFC, linha 37). Sem eles, a checagem 2 fica PENDENTE e o valuation não sai. Se for zero, digita 0.
- **Prova:** o caixa montado precisa bater com o caixa do balanço. Quando não bate, a diferença é um movimento do PL que o lucro não explica (dividendo, retirada de sócio, aporte). A checagem 2 dá ERRO e o programa mostra o ano, o valor e a pergunta para a empresa. Nada é ajustado em silêncio.
- **Limite da prova:** ela confere o total, não a divisão entre as linhas. Uma conta classificada na linha errada do balanço passa por ela.
- **Simplificações:**
  - juros tratados como pagos no ano e mostrados no caixa operacional;
  - capex líquido da venda de ativos, porque o balanço só mostra a variação;
  - primeiro ano vazio, por falta do balanço anterior;
  - LTM vazio quando há ano corrente, por falta do balanço do mesmo período do ano anterior.
- **Onde aparece:** em `Empresa!C65` (origem da DFC), no aviso de informação reduzida, no painel (Demonstrações, "Fluxo de caixa"), na LogPremissas e em uma linha da aba Fontes. Se a empresa mandar a DFC depois, a linha da aba Fontes sai.
- **Indicadores e capex histórico** passam a ler a DFC certa: a da empresa, a montada ou o fluxo de caixa. Sem nenhuma delas, ficam vazios, e não zero.
- **Conferência:** a empresa fictícia sem DFC chega aos mesmos capex, giro, impostos, dividendos e caixa final da DFC que ficou de fora, e ao mesmo equity value (R$ 182.139 mil). O caixa operacional de 2025 é R$ 26.080 mil, contra R$ 30.700 mil na original: a diferença de R$ 4.620 mil são os juros, que a original mostra no financiamento. Em outro teste, todas as linhas do balanço variam ao mesmo tempo e a DFC fecha. Com DFC, nenhum número muda da v1.11 para a v1.12. Em sete casos, incluindo os de SPEs, 2.381 de 2.381 fórmulas iguais no Excel e no LibreOffice, sem erro. Gráfico idêntico. 312 testes passam.
- **LibreOffice bloqueado:** quando o Windows recusa abri-lo, o programa agora espera e tenta de novo até três vezes antes de avisar.
- Só dados fictícios. Script: `modelo/scripts/criar_v1_12.py`. Planilhas preenchidas em versões anteriores precisam ser copiadas para a v1.12.

## 22/12/2026 — Modelo v1.11: capital de giro sem balanço e informação reduzida

- **Pedido do Nicholas (opção A):** sem balanço, o programa reconstrói o capital de giro por DRE − caixa, em vez de parar e pedir os saldos.
- **Como funciona:** aba nova `FluxoCaixa`. O analista digita, por conta, a competência (DRE) e o caixa (recebimentos e pagamentos). O saldo é a diferença acumulada: clientes, fornecedores, salários, impostos, IR/CSLL e outros. Tudo em fórmula.
- **Prova:** a competência precisa somar o EBITDA da DRE, e a DFC montada com o giro reconstruído precisa fechar com o caixa informado em todos os anos. Se não fechar, a checagem 23 dá ERRO e o valuation não sai. Nada é ajustado em silêncio.
- **Limite da prova:** ela não pega um saldo inicial errado, porque só confere variações. Por isso o programa pergunta se o fluxo de caixa cobre a empresa desde o início; se não cobrir, pede os saldos iniciais.
- **SPEs e outras empresas:** linha própria para o que está na DRE e não passa pelo fluxo de caixa. Fica fora dos dois lados.
- **Estoque:** sem balanço, estoque e fornecedores só saem somados. Se a empresa tiver a contagem de estoque, o programa separa os dois. O giro total e o valuation não mudam.
- **Salários e impostos em atraso:** saldo acima de 60 dias de despesa vira pergunta na ficha (capital de giro ou dívida). Em Dívida, o saldo inteiro vai para a dívida líquida. O limite de 60 dias é uma escolha inicial do programa, editável em `FluxoCaixa!C9`.
- **Sem fluxo de caixa:** prazos médios escolhidos na ficha. A sugestão são os prazos do ano 1 das Premissas, quando preenchidos. Saldos digitados na aba BP continuam valendo.
- **Informação reduzida:** quando falta documento, o aviso aparece no subtítulo das abas de resultado, em `Empresa!D64` (lista do que foi suprido), na checagem 25, no painel e na LogPremissas.
- **Conferência:** a empresa fictícia sem balanço chega ao mesmo giro (R$ 21.000 mil) e ao mesmo equity value (R$ 182.139 mil) da versão com balanço, pelos três caminhos: fluxo de caixa, prazos médios e saldos digitados. Com balanço, nenhum número muda da v1.10 para a v1.11. Em seis casos, 2.142 de 2.142 fórmulas iguais no Excel e no LibreOffice, sem erro. Gráfico idêntico.
- Só dados fictícios. **Falta testar com um caso real**, que o Nicholas escolhe e autoriza.
- Planilhas preenchidas em versões anteriores precisam ser copiadas para a v1.11.

## 22/12/2026 — Ficha de critérios, parte A, e modelo v1.10

- **O que é:** aba nova no painel, a primeira a preencher. Cada campo traz um valor sugerido e a origem dele (planilha, CVM, última ficha da mesma empresa, padrão do setor ou padrão do modelo). O valuation não roda enquanto a ficha não for confirmada.
- **Sem palpite:** sem fonte, o campo fica pendente. Na empresa fechada, o regime tributário e a alíquota são sempre perguntados: o programa não supõe Lucro Real nem 34%.
- **Só a parte A.** A parte B (itens da dívida nas notas, ajustes do EBITDA, contas duvidosas, normalização do dono) depende da leitura dos arquivos pela IA e fica na Fase 3, como no roteiro.
- **Modelo v1.10** (script `modelo/scripts/criar_v1_10.py`), com campos novos em `Empresa!B44:D54`; nenhuma célula mudou de lugar:
  - finalidade, confidencialidade, documentos disponíveis e data da confirmação;
  - critério do EBITDA: no reportado, os ajustes de itens não recorrentes deixam de ser somados no EBITDA e no EBIT;
  - período dos múltiplos: LTM ou último exercício, em Comps, Transacoes e nos múltiplos implícitos do DCF. A dívida líquida continua a da data-base;
  - checagem 22, "Ficha de critérios completa e confirmada pelo analista".
- **Registro:** a primeira confirmação grava todos os critérios na LogPremissas; as seguintes, só o que mudou. Mudança sem justificativa fica PENDENTE.
- **Memória:** a próxima ficha da mesma empresa vem com as últimas escolhas. Data-base, último exercício e documentos não são lembrados, porque mudam a cada valuation. Empresa confidencial fica em `clientes/<empresa>/ficha.json`; as demais, em `dados/fichas/`. As duas pastas estão fora do Git.
- **Cenário:** o botão no alto do painel muda só a tela. O cenário da planilha entregue é o da ficha.
- **Setores:** `config/setores.csv`, editável no Excel, com a sugestão de IFRS 16 (pré no varejo, pós nos demais). O site da B3 não permite coleta automática. A lista foi escrita de conhecimento geral, sem conferência na fonte: **os nomes precisam ser conferidos no site da B3.**
- **Conferência:** com EBITDA ajustado e LTM, nenhum número muda da v1.9 para a v1.10 (R$ 18,21). Em cinco casos, 1.968 de 1.968 fórmulas iguais no Excel e no LibreOffice, sem erro. Gráfico idêntico.
- **LibreOffice bloqueado:** durante os testes, o Windows recusou abri-lo algumas vezes ("Acesso negado") e voltou ao normal sozinho. Suspeita, não confirmada: o antivírus 360. O painel agora explica o que fazer.
- Planilhas preenchidas na v1.9 precisam ser copiadas para a v1.10.

## 22/12/2026 — Modelo v1.9: benefício fiscal da dívida só no Lucro Real

- **Decisão do Nicholas:** no Lucro Presumido e no Simples, o WACC sai sem o benefício fiscal da dívida. Nesses regimes o imposto é calculado sobre a receita, então os juros não o reduzem.
- **Onde muda:** `WACC!C9` passa a ser a alíquota de `Empresa!C13` no Lucro Real e 0% nos outros regimes. Afeta o custo da dívida após o IR e o beta realavancado (Hamada).
- **Efeito com a empresa fictícia fechada,** mantendo os 34% sobre o EBIT para isolar a mudança:

| | Lucro Real | Presumido ou Simples | Diferença |
|---|---|---|---|
| Beta realavancado | 1,165 | 1,25 | |
| WACC | 16,8% | 18,0% | +1,2 p.p. |
| EV (R$ mil) | 221.149 | 200.591 | −20.559 (−9,3%) |
| Equity value total (R$ mil) | 182.139 | 161.581 | −20.559 (−11,3%) |

- **Alíquota dos pares separada** (`Comps!T5`, padrão 34%, editável): o beta dos pares era desalavancado pela alíquota da empresa avaliada. Eles são companhias abertas no Lucro Real; a alíquota efetiva de uma empresa do Presumido distorceria o beta de referência.
- **A checagem 21 continua em ALERTA** nesses regimes, agora só para conferir a alíquota efetiva sobre o EBIT, que ainda é digitada.
- **Conferência:** no Lucro Real nenhum número muda da v1.8 para a v1.9 (R$ 18,21). 175 testes passam; 1.939 de 1.939 fórmulas iguais no Excel e no LibreOffice, sem erro; gráfico idêntico. Script: `modelo/scripts/criar_v1_9.py`.
- Planilhas preenchidas na v1.8 precisam ser copiadas para a v1.9.

## 22/12/2026 — Desconto de liquidez fora das transações precedentes

- **Decisão do Nicholas:** o desconto de liquidez não vale para as transações precedentes. O valor sugerido do campo `Empresa!C42` é 0 (não), como a v1.8 já traz. O preço pago por empresa fechada já reflete a baixa liquidez; descontar de novo contaria o efeito duas vezes.
- O campo continua editável em cada valuation e entra na ficha de critérios com essa sugestão. Quem ligar precisa justificar em LogPremissas.

## 22/12/2026 — Modelo v1.8: empresa fechada e múltiplos novos (Fase 1, parte B)

- **Versão:** v1.8 a partir da v1.7, por script (`modelo/scripts/criar_v1_8.py`). O pedido chamava de v1.1. Nenhuma célula mudou de lugar.
- **Campos novos na aba Empresa:** tipo de empresa (`C39`), regime tributário (`C40`), desconto de liquidez (`C41`) e "aplicar o desconto às transações precedentes" (`C42`). O prêmio de risco específico continua no `WACC!C13`.
- **Desconto de liquidez** (padrão 0%) reduz o equity value do DCF, da sensibilidade e dos comparáveis. As transações ficam fora por padrão, porque o preço pago por empresa fechada já reflete a baixa liquidez; o campo `C42` liga. Valor sugerido confirmado pelo Nicholas (ver acima).
- **Empresa fechada:** DCF, sensibilidade, comparáveis, transações, football field e painel mostram o equity value total em R$ mil. Somem preço, upside, valor de mercado e a barra de 52 semanas, mesmo que tenha ficado algum valor digitado. O número de ações deixa de ser exigido.
- **Regime tributário:** o modelo registra o regime e não muda o cálculo sozinho. No Presumido e no Simples, a checagem 21 dá ALERTA: o imposto vem da receita e os juros não o reduzem, então a alíquota (`Empresa!C13`) e o benefício fiscal da dívida no WACC precisam de revisão. Sem tipo, regime ou desconto preenchido, a checagem fica PENDENTE e bloqueia o resultado.
- **Comps:** EV/EBIT, P/VP, dividend yield e EV/EBITDA de meio de ciclo, com quartis e mediana. Denominador zero ou negativo dá "n.s.".
  - Meio de ciclo: os anos são escolhidos com 1 ou 0 em `X5:AB5`. Se faltar o EBITDA de um ano escolhido, a média fica vazia, em vez de usar menos anos sem avisar.
  - Os múltiplos novos ainda não geram valor implícito nem barra no football field (backlog).
- **Premissas:** "Anos usados na média histórica" em `C4`, de 1 a 5, padrão 3. O crescimento tem no máximo 4 valores, porque o primeiro ano não tem ano anterior.
- **Gráfico do football field:** o título acompanha o tipo de empresa. O eixo deixou de mostrar "R$", porque a unidade (R$ ou R$ mil) já está no título.
- **Recálculo:** o programa passou a recalcular vários arquivos abrindo o LibreOffice uma vez só. Fica mais rápido e usa menos disco e memória; vai servir para os três cenários.
- **Conferência:** com a empresa fictícia, nenhum número muda da v1.7 para a v1.8 (R$ 18,21). 1.939 de 1.939 fórmulas iguais no Excel e no LibreOffice, na aberta e na fechada, sem erro de fórmula. Nenhuma função volátil ou recente.
- Planilhas preenchidas na v1.7 precisam ser copiadas para a v1.8.

## 22/12/2026 — Prêmio de risco específico fica no WACC!C13

- **Decisão do Nicholas:** a Parte B não cria campo novo para o prêmio de risco específico. Vale o `WACC!C13` ("Prêmio adicional — tamanho ou risco específico"), que já soma no custo do capital próprio (`WACC!C14`) e já pode ser mudado no painel, com registro em LogPremissas.
- **Regra nova do modelo:** nenhuma função volátil ou recente. A v1.7 já cumpre.

## 22/12/2026 — Modelo v1.7: correções e checagens (Fase 1, parte A)

- **Versão:** o pedido era criar a v1.1 a partir da v1.0, mas a v1.1 já existia e o modelo estava na v1.6. Partir da v1.0 apagaria as decisões da v1.2 à v1.6. A mudança foi feita da v1.6 para a v1.7, por script (`modelo/scripts/criar_v1_7.py`); as versões antigas não foram alteradas.
- **Já estavam prontos:** Gordon descontado no meio do ano 5 (v1.2) e lista suspensa do Mapeamento apontando para `Catalogo!$B$6:$B$91` (v1.1, pelo intervalo nomeado `CodigosCatalogo`).
- **EV/EBITDA "n.s."** com EBITDA zero ou negativo, em Comps e Transacoes. O "n.s." não entra na mediana nem nos quartis. Sem EBITDA digitado, a célula continua vazia.
- **Checagem 18:** o centro de cada tabela de sensibilidade é igual ao DCF, cada uma no seu método (Gordon e múltiplo). Diferença acima de R$ 0,01 por ação é ERRO.
- **Checagem 19:** alerta com o valor terminal acima de 75% do EV. A checagem 9, de 85%, continua; acima de 85% as duas acendem.
- **Documentos disponíveis:** campos `Empresa!C35` (balanço) e `Empresa!C36` (DFC). Sem balanço, as checagens 1, 2, 3, 5 e 20 mostram SEM DADOS; sem DFC, só a 2.
- **Checagem 20:** balanço preenchido no último exercício e na data-base, as duas colunas que o valuation usa. Vazio é PENDENTE e bloqueia o resultado no painel.
- **Sem balanço, o painel pede caixa, dívida e capital de giro** antes de mostrar o valuation. Sem isso, a planilha trataria os três como zero.
- **Regressão com a empresa fictícia:** da v1.6 para a v1.7 nenhum número muda (R$ 18,21). Na v1.0, a correção do Gordon sozinha dá:

| | v1.0 | v1.0 com a correção | Diferença |
|---|---|---|---|
| Valor presente do valor terminal (R$ mil) | 124.764 | 134.823 | +10.060 (+8,1%) |
| EV (R$ mil) | 210.273 | 220.333 | +10.060 (+4,8%) |
| Valor por ação | R$ 17,13 | R$ 18,13 | +R$ 1,01 (+5,9%), antes de arredondar |

- **Conferência:** 1.829 de 1.829 fórmulas iguais no Excel e no LibreOffice, nenhum erro de fórmula, e o formato das 17.417 células existentes não mudou.
- Planilhas preenchidas na v1.6 precisam ser copiadas para a v1.7; o painel recusa a versão antiga e explica.

## 16/12/2026 — Cenário base da WEG e modelo v1.6

- **Cenário base aprovado pelo Nicholas:** receita +1% / 8% / 8% / 7,5% / 7%; margem EBITDA de 22%; D&A de 2,6% a 3%; capex de 7,5% a 4,5%; capital de giro na média de 2023 a 2025; novos arrendamentos de 0,6% (estimativa). Otimista e pessimista continuam vazios.
- **Resultado:** R$ 12,85 por ação, contra cotação de R$ 46,54. O DCF refeito fora da planilha dá o mesmo valor.
- **Não é uma conclusão sobre a ação.** A proposta implica 6,0x EBITDA, contra 21,7x no mercado. Cinco anos de projeção podem ser pouco para a WEG; falta avaliar 10 anos e montar os comparáveis.
- **Defeito corrigido na v1.6:** com o múltiplo de saída vazio, a planilha o tratava como zero e mostrava uma faixa falsa no football field (R$ 2,03 a R$ 5,45 na WEG). Agora a faixa fica vazia. Os outros cálculos não mudaram: a empresa fictícia continua em R$ 18,21.

## 16/12/2026 — Crescimento na perpetuidade da WEG

- **Decisão do Nicholas:** g de 5,5%, igual a inflação de 4% mais cerca de 1,5% de crescimento real. É a mesma inflação usada no WACC. Registrado em Fontes e LogPremissas.

## 16/12/2026 — Modelo v1.5: WACC da WEG

- **Decisão do Nicholas:** partir do juro dos EUA, convertido para reais. WACC de 14,2% (Ke de 14,4%). A alternativa, com a NTN-F longa, daria cerca de 18,7%, porque embute inflação perto de 6,7%.
- **Componentes:** taxa livre de risco de 6,86% (Treasury de 4,86%, IPCA de 4,02%, inflação dos EUA de 2,07%); beta desalavancado de 1,04; prêmio de mercado de 4,2%; risco-país de 3,1%; D/E de 2,3%. Cada um tem fonte e justificativa nas abas Fontes e LogPremissas.
- **Conversão visível na planilha:** bloco novo em `WACC!B21:E25`, que alimenta a coluna de referência da taxa livre de risco. Nenhuma fórmula do cálculo mudou: a empresa fictícia continua em R$ 18,21.
- **D/E com dívida bruta.** A referência do modelo usa a dívida líquida, que na WEG é negativa. Com D/E zero, o WACC seria de 14,3%.
- **Estimativas a trocar:** custo da dívida (8,85%) e beta (setores dos EUA, não emergentes).
- **Coerência:** as projeções e o g da WEG devem usar a mesma inflação de 4%.
- **Cotação:** R$ 46,54, fechamento de 15/12/2026.
- **Conferência:** 1.823 de 1.823 fórmulas iguais no Excel e no LibreOffice.

## 16/12/2026 — Modelo v1.4: alíquota gradual

- **Decisão do Nicholas para a WEG:** 17% no ano 1, subindo em linha reta até 34% no ano 5 e na perpetuidade (17%; 21,25%; 25,5%; 29,75%; 34%). A alíquota efetiva foi de 16,8% no LTM e de 11% a 20% nos últimos cinco anos.
- **Campo novo em `Empresa!C24`** ("Alíquota efetiva no ano 1 da projeção"). Vazio, vale a alíquota de longo prazo em todos os anos, como antes: a empresa fictícia continua em R$ 18,21.
- **O WACC continua com 34%** no benefício fiscal da dívida.
- A aba Premissas passou a mostrar a alíquota efetiva histórica ao lado da projetada.
- **Conferência:** 1.821 de 1.821 fórmulas iguais no Excel e no LibreOffice.

## 16/12/2026 — Dividendos a pagar e dívida líquida
- **Regra do Nicholas:** dividendos e JCP a pagar só entram na dívida líquida se um contrato ou covenant disser que entram. Sem isso, ficam fora.
- **WEG:** R$ 4,6 bi em 30/09/2026 (R$ 1,09 por ação) ficam fora. A busca pública de 16/12/2026 não encontrou cláusula que os inclua; falta conferir a nota de empréstimos, e o painel lista essa pendência.
- **Se aparecer uma cláusula:** o valor entra em `DivLiquida!H12` (outros itens com característica de dívida), com a fonte.

## 16/12/2026 — Primeira empresa real: WEG
- **Empresa escolhida pelo Nicholas:** WEG. O programa lê as DFPs de 2021 a 2025 e os ITRs de 2025 e 2026 nos dados abertos da CVM (consulta em 16/12/2026).
- **Classificação pela descrição quando o código não é fixo.** A empresa pode usar o mesmo código para contas diferentes em anos diferentes, e a WEG faz isso no fluxo de caixa. Conta sem regra vira PENDENTE.
- **Publicação mais recente de cada período.** Vale a coluna comparativa do documento seguinte, que traz as reclassificações. Na WEG, isso muda o caixa operacional de 2021 (R$ 939 mi para R$ 1.056 mi) e de 2022 (R$ 2.983 mi para R$ 2.937 mi).
- **Conferência:** balanço, caixa e PL fecham com diferença zero em todos os períodos, e cada número tem a origem na aba Fontes.
- **Comparação com números publicados pela imprensa:** 9 de 11 métricas dentro de 2%, 1 explicada (derivativos no caixa líquido) e 1 a investigar (capex do 3T26). Ainda falta comparar com o release oficial e com research.
- **Modelo v1.3:** a variação cambial do caixa no LTM (`DFC!H44`) não tinha fórmula; agora é G + I − J, como as outras linhas. Nada mais mudou.

## 16/12/2026 — Modelo v1.2: revisão do DCF
Decisões do Nicholas, com o efeito isolado de cada uma no valor por ação da empresa fictícia (antes: R$ 17,13):

| Decisão | Antes | Agora | Efeito isolado |
|---|---|---|---|
| **Período parcial** | O fluxo do ano 1 entrava inteiro, com a dívida líquida da data-base | Só entra a parte entre a data-base e 31/12, e o desconto vai até a data-base | R$ 18,07 |
| **IFRS 16** | Arrendamentos na dívida, sem renovação no fluxo | Nova premissa "Novos arrendamentos (% da receita)", descontada do FCFF no pós-IFRS 16 | R$ 15,57 |
| **Gordon** | Descontado no fim do ano 5 | Descontado no meio do ano 5, como os fluxos; o múltiplo continua no fim | R$ 18,13 |
| **Ano terminal** | FCFF do ano 5 × (1 + g) | Coluna própria: receita e capital de giro crescem a g, com margens e capex do ano 5 | R$ 17,73 |

- **Resultado com as quatro mudanças: R$ 18,21** (otimista R$ 22,36; pessimista R$ 11,37).
- **Teste de coerência do IFRS 16:** pós = R$ 18,21; pré = R$ 18,49 (margem de 28,8% e D&A de 5%, sem arrendamentos na dívida).
- **Novas checagens:** 13 (WACC, valor terminal e ações preenchidos), 14 (data-base dentro do ano 1) e 15 (Equity Value positivo). Antes, uma taxa livre de risco vazia virava zero e o modelo mostrava R$ 61,76 sem avisar. As confirmações manuais viraram 16 e 17.
- **Simplificação assumida:** o fluxo do ano 1 é proporcional aos dias, sem sazonalidade, e a variação do capital de giro parte do último exercício, não da data-base.
- **Conferência:** 1.820 de 1.820 fórmulas iguais no Excel e no LibreOffice, e DCF refeito fora da planilha nos testes.
- Planilhas preenchidas na v1.1 precisam ser copiadas para a v1.2; o painel recusa a versão antiga e explica.

## 16/12/2026 — Primeira versão do painel

- **Decisão do Nicholas:** o produto é um painel onde se faz tudo; o Excel é o resultado que se baixa no fim. A tela passou à frente da leitura da CVM.
- **Os cálculos continuam no Excel.** O painel grava as premissas na planilha, recalcula pelo LibreOffice e mostra o resultado. Nenhuma conta de valuation é refeita no painel.
- **Valuation bloqueado** quando há ERRO nas checagens, faltam premissas no cenário ativo ou falta o número de ações.
- **Premissas mudadas no painel** vão para LogPremissas com data, valor, justificativa e fonte. Sem justificativa, o registro fica PENDENTE.
- **Planilha anexada** só é aceita se todas as fórmulas forem iguais às do modelo em uso. Outros formatos são recusados com explicação.
- O painel só responde no próprio computador e não envia estatísticas de uso.

## 16/12/2026 — Modelo v1.1
- **Data-base nos cabeçalhos** (`DRE!H4`, `BP!H4`, `DFC!H4`): a data agora é montada com dia, mês e ano separados, e aparece certa no Excel em qualquer idioma.
- **Lista de códigos em `Mapeamento!H7:H506`:** passou a usar o intervalo nomeado `CodigosCatalogo` (`Catalogo!B6:B91`) e sobrevive quando o programa salva o arquivo. Se o Catalogo ganhar linhas, o intervalo precisa crescer junto; um teste avisa.
- Nada mais mudou além do número da versão no LEIAME: nenhum cálculo e nenhum formato.
- **Conferência:** com a empresa fictícia, 1.778 de 1.778 fórmulas iguais no Excel e no LibreOffice, e o mesmo valor por ação da v1.0 (R$ 17,13).
- A v1.0 continua na pasta `modelo/`; o programa usa a v1.1.

## 16/12/2026 — Sessão 1

### Ambiente
- Instalados uv 0.13.16, Python 3.13.18 e LibreOffice 26.8.3.1. Git 2.53.0 já existia.
- Repositório público criado: `NicholasTheodorakis/ValuEdge`.

### Modelo
- O arquivo `Modelo_Padrao.xlsx` passou a se chamar `modelo/Modelo_Padrao_Valuation_IB_v1.0.xlsx`, sem mudança de conteúdo.

### LibreOffice confirmado como motor de recálculo
- **Teste:** a mesma empresa fictícia foi calculada no Excel 16 (em português) e no LibreOffice.
- **Resultado:** 1.775 de 1.778 fórmulas iguais. As 3 diferentes são o mesmo defeito de cabeçalho do modelo (ver backlog), sem efeito nos cálculos.
- O programa força o recálculo completo a cada leitura. Sem isso, o LibreOffice pode reaproveitar valores antigos gravados no arquivo.

### Preenchimento do modelo
- O programa se recusa a gravar o arquivo inteiro se uma única célula pedida tiver fórmula.
- O gráfico do football field e a formatação condicional sobrevivem ao preenchimento. A lista suspensa da aba Mapeamento não sobrevive (já conhecido, ver backlog).

### Bibliotecas
- `python-dotenv` foi antecipada: já é necessária para ler o caminho do LibreOffice no `.env`.
