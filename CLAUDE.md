# CLAUDE.md — Valuedge

> O Claude Code lê este arquivo no início de toda sessão. Se uma regra mudar, atualize aqui e registre o motivo em `docs/diario-decisoes.md`.

## O projeto

Copiloto do analista de Investment Banking. O programa lê as demonstrações financeiras de uma empresa não financeira, aberta (dados da CVM) ou fechada de pequeno e médio porte (Excel enviado pela própria empresa), preenche o modelo padrão de Excel (`modelo/Modelo_Padrao_Valuation_IB_vX.Y.xlsx`), roda as checagens, calcula o valuation (DCF, comparáveis, transações precedentes, football field) e monta a estrutura do pitchbook.

- O **programa** faz o trabalho mecânico: extrair, organizar, classificar, conferir, calcular e montar.
- O **analista** faz o julgamento: premissas, revisão e conclusões.
- Toda decisão de produto segue essa divisão.

Objetivo: um projeto demonstrável em entrevistas de estágio em IB e utilizável em valuations reais de empresas fechadas. **Meta:** MVP em 16/02/2027 (22/02/2027 com folga), cerca de 41 horas de trabalho. Sem sessões fixas: o trabalho segue até o Nicholas precisar parar (ver "Ritmo de trabalho"). O roteiro por fase está no Whiteboard "Valuedge — mapa do projeto".

## Como trabalhar com o Nicholas

- Nicholas é o dono do produto e o analista que valida os números. **Ele não vai programar e não quer aprender a programar.** Usa Windows.
- **O código é com você.** Decisões técnicas (bibliotecas, estrutura, como implementar) você toma sozinho e registra no diário de decisões quando forem relevantes.
- **No chat, pergunte só decisões sobre como o produto funciona.** Exemplos: o que aparece num slide, como uma tela se comporta, qual valor sugerido um campo da ficha deve trazer.
- **Decisões que se repetem a cada valuation nunca são perguntadas no chat.** Critério do EBITDA, tratamento de um item da dívida líquida, IFRS 16, setor, regime tributário e afins são campos da **Ficha de critérios**, dentro do programa (ver a seção própria). Se surgir uma dúvida nova que pode se repetir, crie um campo na ficha e pergunte ao Nicholas só qual deve ser o valor sugerido.
- Erro técnico: corrija e, se ele afetar algum resultado, diga em uma linha o que aconteceu. Não dê aula de programação.
- **Mostre resultados, não código.** O que mudou na planilha, na interface ou no pitchbook, e onde ele confere isso.
- Quando um número divergir de um material de referência, explique a causa provável em termos de finanças. Exemplos: critério de IFRS 16, EBITDA ajustado ou reportado, LTM ou exercício fechado, data-base diferente.
- Mantenha o código simples e com testes: o programa precisa ser confiável, não elegante.

## Ferramentas (decididas em 4/12/2026)

- **Python 3.13**, gerenciado com **uv**: `uv add <biblioteca>` para instalar e `uv run <comando>` para rodar. Não usar `pip` direto.
- Bibliotecas agora: `pandas`, `openpyxl`, `requests`, `streamlit`, `pytest`.
- Bibliotecas depois: `python-dotenv`, `anthropic`, `pydantic`, `pdfplumber`, `python-pptx`.
- Recalcular o Excel: **LibreOffice em modo headless** (sem abrir janela). O caminho do executável fica em `LIBREOFFICE_PATH`, no `.env`.
- Versões: **Git + GitHub**, com repositório público.
- Pasta do código: `C:\Projetos\valuedge`, fora do OneDrive (dados de clientes não sincronizam para a nuvem).
- Mercado: cotação pela **brapi** (plano gratuito); beta calculado com o histórico de cotações da B3 contra o Ibovespa.
- **IA: híbrida (decidido em 22/12/2026).**
  - No MVP, a IA roda dentro do programa pela API da Anthropic (biblioteca `anthropic`), só nas tarefas do fluxo: ler notas explicativas e o Excel do cliente, propor o de-para, sugerir o setor e escrever os comentários do pitchbook.
  - A chave fica em `ANTHROPIC_API_KEY`, no `.env`. A API é cobrada à parte do plano Pro do Nicholas.
  - Cada chamada registra o modelo usado, os tokens e o custo num log. O relatório semanal traz o custo por empresa. Teto: **US$ 20 por mês**; avisar ao chegar em 80%.
  - Usar o modelo mais barato que der conta da tarefa e só trocar por um modelo maior quando a taxa de acerto medida não for suficiente.
  - Depois do MVP: um conector (MCP) para o Claude organizar bases e consultar o Valuedge.

## Estrutura de pastas

```
valuedge/
├── CLAUDE.md
├── README.md
├── app.py                 ← interface Streamlit
├── src/                   ← o motor: um módulo por etapa
│   ├── entrada/           ← CVM, Excel, PDF
│   ├── padronizacao/      ← de-para para o Catalogo do modelo
│   ├── excel/             ← escrever no modelo e recalcular
│   ├── checagens/
│   ├── valuation/
│   └── pitchbook/
├── modelo/                ← modelo padrão versionado (v1.0, v1.1…)
├── tests/                 ← testes com números conferidos à mão
├── docs/
│   ├── diario-decisoes.md
│   └── backlog.md
├── dados/                 ← downloads da CVM e cache (fora do Git)
├── clientes/              ← arquivos de empresas fechadas reais, uma pasta por empresa (CONFIDENCIAL, fora do Git)
├── referencias/           ← números de research e materiais de IB para validar (fora do Git)
├── saidas/                ← Excel e PowerPoint gerados (fora do Git)
├── .env                   ← chaves e caminhos (fora do Git)
└── .env.example           ← modelo do .env, sem valores
```

## Regras inegociáveis

1. **Números rastreáveis.** Todo número escrito no Excel tem a origem registrada na aba Fontes: documento, conta da CVM ou página do PDF, período e data da consulta.
2. **Nunca inventar dados.** Valor não encontrado ou incerto vira PENDENTE, com pedido de confirmação. Nem o código nem a IA completam lacunas.
3. **Checagens.**
   - O balanço fecha (ativo = passivo + PL).
   - O caixa final da DFC bate com o balanço.
   - O PL bate com a DMPL.
   - Empresa fechada (quase sempre sem auditoria): o lucro da DRE bate com a variação do PL, descontados dividendos e aportes; os anos são consistentes entre si; o que não fechar vira pergunta para a empresa, nunca um ajuste silencioso.
   - O valuation não é liberado enquanto houver ERRO na aba Checagens.
4. **Validação humana.** O que a IA extrai ou classifica passa pela revisão do usuário antes de entrar no valuation.
5. **Determinístico quando der, IA quando precisar.**
   - Dados estruturados (dados abertos da CVM): código simples, sem IA.
   - Excel de empresa fechada, em qualquer formato: a IA propõe o de-para conta a conta, com nível de confiança, e o Nicholas aprova. O de-para aprovado fica salvo por empresa e é reutilizado sem IA nos anos seguintes.
   - Texto, PDFs, notas explicativas, classificação de contas e comentários do pitchbook: IA.
   - A IA sempre responde num formato fixo, validado com `pydantic`, que traz valor, fonte (página ou conta) e nível de confiança.
6. **Padrão brasileiro.**
   - CPC/IFRS, demonstrações consolidadas, valores em R$ mil, IR + CSLL de 34% no lucro real, JCP.
   - Empresa fechada: o imposto segue o regime tributário (Simples Nacional, Lucro Presumido ou Lucro Real) e entra como premissa editável, nunca fixa no código, porque as regras mudam (ex.: a LC 224/2025 aumentou a base do Lucro Presumido acima de R$ 5 milhões de receita desde 2026).
   - IFRS 16 com e sem arrendamentos.
   - Sempre a versão mais recente: reapresentações substituem a original.
   - Só empresas não financeiras.
7. **Dados de empresas reais são confidenciais.**
   - Ficam só em `clientes/`, que está no `.gitignore`. Nunca vão para o GitHub, para o README, para a demonstração ou para os testes automáticos.
   - Testes e demonstração usam empresas abertas, fictícias ou anonimizadas.
   - Antes de enviar dados de uma empresa à IA (API ou Claude), confirmar com o Nicholas que a empresa sabe e aceita.
   - Nunca commitar chaves: o `.env` fica no `.gitignore`.
8. **Não é recomendação de investimento.** Esse aviso aparece na interface e no README.
9. **Pesquise antes de afirmar.** Formatos de dados, bibliotecas, APIs e preços mudam. Confirme a situação atual e registre a data da consulta.

## Validação contra materiais de referência

A validação do programa é feita por tentativa e erro: comparar o que ele gera com os **valuations que o Nicholas já tem** (empresas pequenas e grandes) e, nas empresas abertas, com **laudos de avaliação públicos** (OPA e operações societárias). O Nicholas não tem relatórios de research.

- **Uma planilha por empresa de teste** em `referencias/<empresa>.csv`, com as colunas `metrica, periodo, valor, criterio, fonte, pagina`. Exemplos de métricas: receita líquida, EBITDA, dívida líquida, WACC, crescimento na perpetuidade, EV, equity value, EV/EBITDA implícito.
- **O programa gera um relatório de comparação:**
  - o valor do programa;
  - o valor da referência;
  - a diferença em %;
  - a causa provável, quando der para identificar.
- **Divergência não é automaticamente erro.** Research usa critérios próprios (EBITDA ajustado, com ou sem IFRS 16, data-base, estimativas). Registre o critério de cada lado antes de concluir.
- **Divergência explicada** vai para o relatório. **Divergência sem explicação** vira item no `docs/backlog.md`.
- **Os materiais de referência nunca vão para o GitHub:** valuations de clientes ou de empregadores são confidenciais. O repositório público recebe só os resultados agregados (ex.: "% de métricas dentro de 2% da referência"), sem reproduzir o material.

## Informação incompleta (no MVP)

Muitas empresas fechadas não têm balanço, DFC ou o realizado do ano. O programa precisa funcionar assim mesmo, como um analista faria.

- **A ficha (parte A) tem o campo "documentos disponíveis":** DRE, balanço, DFC, fluxo de caixa, projeção da gestão, realizado do ano corrente.
- **Checagem que depende de um documento ausente vira SEM DADOS, não ERRO.** Ex.: sem balanço, "o balanço fecha" e "PL bate com a DMPL" ficam SEM DADOS.
- **O mínimo para rodar:** DRE de pelo menos um ano (ou a projeção da gestão), premissas do cenário ativo, caixa e dívida na data-base (vindos do balanço ou informados pelo Nicholas na ficha) e o regime tributário.
- **O que faltou é suprido assim, sempre registrado na LogPremissas:**
  - capital de giro: reconstruído pela DRE − caixa quando houver fluxo de caixa; senão, por prazos médios escolhidos na ficha;
  - caixa e dívida: informados pelo Nicholas;
  - sem realizado do ano: LTM = último exercício completo.
- **O valuation sai com o aviso "informação reduzida"** e a lista do que foi suprido. Esse aviso aparece no Excel, na interface e no pitchbook.

## Empresa fechada de pequeno e médio porte

- **Entrada:** Excel da própria empresa (DRE, balanço, às vezes só balancete), em qualquer formato. Registrar quem enviou, quando e se é auditado.
- **Sem DFC:** quando a empresa não tiver, o programa monta a DFC pelo método indireto a partir de dois balanços e da DRE, e marca isso na aba Fontes.
- **Sem balanço, mas com fluxo de caixa** (testado em 22/12/2026 com um caso real): o capital de giro é reconstruído conta a conta como competência (DRE) − caixa (fluxo de caixa), acumulado desde o início da empresa. Linhas de SPEs ou de outras empresas que não estão no fluxo de caixa ficam fora dos dois lados. A prova de que a reconstrução está certa é a DFC fechar com o caixa em todos os anos. Saldos grandes de impostos ou salários a pagar viram pendência da ficha (capital de giro normal ou item com característica de dívida).
- **Checagem que falta no modelo:** "balanço preenchido". Hoje a checagem "o balanço fecha" dá OK com o balanço vazio.
- **Normalização do dono:** pró-labore fora do valor de mercado, despesas pessoais na empresa, aluguel de imóvel do sócio, partes relacionadas e itens não recorrentes. A IA sugere; cada ajuste só entra com aprovação do Nicholas e com a origem registrada.
- **Taxa de desconto:** sem beta próprio. Usar o beta dos pares abertos, desalavancado e realavancado pela estrutura de capital-alvo. Prêmio de tamanho ou de risco específico só com justificativa na LogPremissas.
- **Múltiplos:** comparáveis da bolsa são empresas maiores e mais líquidas; transações de empresas de porte parecido pesam mais. Desconto de liquidez, quando usado, entra como premissa explícita.
- **Saída:** valor da empresa inteira (equity value total), em faixa. Sem preço por ação e sem comparação com cotação.
- **Modelo:** conferir se o modelo tem campos para tipo de empresa (aberta ou fechada), regime tributário, prêmio de risco específico e desconto de liquidez. O que faltar entra na próxima versão do modelo.

## Ficha de critérios do valuation (no MVP)

O analista preenche a ficha no programa antes do cálculo. Cada campo já vem com um valor sugerido e mostra de onde ele veio (CVM, B3, IA, último valuation da mesma empresa ou padrão do setor). O Nicholas confirma ou altera.

- **Parte A, antes do cálculo:**
  - empresa e tipo (aberta ou fechada);
  - **setor de atuação:** em todas as empresas, abertas e fechadas. Na aberta vem preenchido com a classificação setorial da B3; na fechada, com a sugestão da IA pela atividade (CNAE). Sempre editável;
  - data-base e último exercício;
  - finalidade (treino, demo, cliente) e confidencialidade;
  - regime tributário e alíquota;
  - critério do EBITDA (reportado ou ajustado);
  - IFRS 16 (pré ou pós);
  - período dos múltiplos (LTM ou último exercício);
  - convenção de meio de período e dias do ano;
  - cenário ativo do Excel entregue.
- **Parte B, pendências que só aparecem depois da leitura dos arquivos:**
  - cada item candidato à dívida líquida encontrado nas notas (risco sacado, arrendamentos, dividendos a pagar, contingências, earn-outs), com valor e página: entra na dívida, fica fora ou é tratado à parte;
  - cada ajuste candidato do EBITDA (não recorrentes, impairment, reestruturação): aceitar, recusar ou ajustar o valor;
  - contas com confiança baixa no de-para: confirmar ou trocar o código;
  - normalização do dono (empresa fechada);
  - anos do ciclo (setores cíclicos);
  - negócio principal (empresa com mais de um negócio).
- **Campo vazio é PENDENTE, e o valuation não roda com pendência.**
- **A ficha escreve nas células de entrada do modelo** (aba Empresa: último exercício, data-base, alíquota, IFRS 16, risco sacado, cenário ativo, meio de período, dias) e nas abas DivLiquida e DRE. Toda escolha vai para a LogPremissas.
- **A ficha preenchida faz parte da foto do valuation** no histórico. A comparação de versões mostra quais critérios mudaram.
- **Padrões lembrados:** a próxima ficha da mesma empresa vem com as últimas escolhas do Nicholas; a de uma empresa nova vem com o padrão do setor.

## Múltiplos em destaque por setor (no MVP)

- **Todos os múltiplos aparecem sempre.** Os mais usados no setor da empresa ficam em destaque e vêm primeiro no football field e no slide de comparáveis, com uma linha explicando por quê.
- **A tabela setor → múltiplos fica num arquivo editável** (`config/multiplos_por_setor.csv`, que abre no Excel), com as colunas `setor, multiplos_destaque, cuidado, fonte`. O Nicholas ajusta conforme os materiais de research; o código nunca fixa essa lista.
- **Escolha do setor:** empresa aberta, pela classificação setorial da B3 (sem IA). Empresa fechada, a IA sugere pela atividade (CNAE) e o Nicholas confirma. Empresa com mais de um negócio: a IA lê a nota de informações por segmento, destaca os múltiplos do negócio principal e mostra a divisão de receita e EBITDA.
- **Múltiplo que não faz sentido** (denominador negativo ou zero) aparece como "n.s.", nunca como número.
- **O modelo precisa de novas colunas em Comps:** EV/EBIT, P/VP, dividend yield e EV/EBITDA de meio de ciclo (média do EBITDA dos anos que o Nicholas escolher, cobrindo um ciclo completo). Entram na próxima versão do modelo.
- **Bancos e seguradoras continuam fora do escopo:** a linha existe na tabela só como referência.
- **Depois do MVP:** múltiplos operacionais do setor (EV/capacidade, EV/base de ativos regulatória, P/FFO) e soma das partes para empresas com vários negócios.

## Histórico de valuations (no MVP)

- **Cada valuation salvo é uma foto congelada:** nunca é alterado depois. Um valuation novo da mesma empresa vira uma foto nova.
- **A foto guarda:** data-base e data do valuation; arquivos e fontes usados; premissas dos 3 cenários com as justificativas; versão do modelo e critérios (IFRS 16, EBITDA ajustado ou reportado); resultados (EV, equity value, valor por ação quando for aberta, múltiplos implícitos, faixa do football field); checagens e divergências contra research; o Excel e o pitchbook gerados; status (rascunho, revisado, final) e finalidade (treino, demo, cliente).
- **Filtros:** setor (classificação setorial da B3 nas duas trilhas; na fechada, a IA sugere o setor pela atividade, o CNAE, e o Nicholas confirma), porte (faixas do BNDES pela receita operacional bruta: micro até R$ 360 mil; pequena até R$ 4,8 milhões; média I até R$ 90 milhões; média II até R$ 300 milhões; grande acima disso), tipo (aberta ou fechada), data-base, status, finalidade, regime tributário, faixa de múltiplo implícito e busca por nome, CNPJ ou ticker.
- **Comparação de versões da mesma empresa:** premissas e resultados lado a lado, com o que mudou destacado. Antes de comparar, avisar quando a data-base, os critérios ou a versão do modelo forem diferentes.
- **Modo demonstração:** esconde do histórico e dos filtros as empresas marcadas como confidenciais. É o modo usado em entrevistas.
- **Depois do MVP:** ponte de valor entre versões (quanto mudou por números novos, por premissas e pelo mercado), previsto × realizado e painel por setor.

## Regras do modelo de Excel

- **Os cálculos ficam no Excel, em fórmulas.** O programa só escreve em células de entrada (texto azul) e nas abas Fontes, Mapeamento e LogPremissas. **Nunca sobrescrever uma fórmula:** antes de escrever numa célula, confirmar que o conteúdo dela não começa com `=`.
- **Convenção de cores:** azul = dado digitado; preto = fórmula; verde = vínculo com outra aba; fundo amarelo = premissa-chave.
- **Sinais:** na DRE, custos e despesas são negativos; na DFC, saídas de caixa são negativas.
- **Duas cópias do arquivo:**
  - a **entregue**, escrita com `openpyxl` (o Excel recalcula ao abrir);
  - a **de leitura**, recalculada pelo LibreOffice headless, só para o programa ler resultados (checagens e pitchbook).
  - Nunca entregar ao usuário a cópia regravada pelo LibreOffice.
- **Achado em 4/12/2026:** ao salvar, o `openpyxl` apaga a lista suspensa de códigos em `Mapeamento!H7:H506`, porque o Excel a guarda num formato de extensão que a biblioteca não lê. Corrigir na **v1.1** com um intervalo nomeado e testar que a lista sobrevive a um ciclo de salvar e abrir.
- **Três cenários (no MVP):** a aba Premissas já tem, para cada premissa, as linhas Base, Otimista e Pessimista, e o cenário ativo fica em `Empresa!C19` (1 = base, 2 = otimista, 3 = pessimista).
  - O programa preenche os três cenários, cada premissa com a justificativa na LogPremissas.
  - Na cópia de leitura, recalcula o modelo uma vez por cenário (trocando `Empresa!C19`) e mostra os resultados lado a lado: EV, equity value, valor por ação (empresa aberta) e múltiplos implícitos. A cópia entregue fica no cenário base.
  - Cenários mudam as premissas operacionais (receita, margem, D&A, capex, capital de giro, imposto). WACC e crescimento na perpetuidade ficam nas tabelas de sensibilidade, para não misturar as duas coisas.
  - **Gerador de premissas por convergência (no MVP, Fase 4):** no assistente de premissas, o Nicholas pode informar valor inicial, valor final e o ano em que a convergência começa, e o programa preenche a linha do cenário (inclusive a alíquota efetiva convergindo para a nominal). A escolha fica registrada na LogPremissas.
- **Perpetuidade coerente com o crescimento (no MVP, Fase 4).** Para crescer g para sempre, a empresa precisa reinvestir g ÷ ROIC do NOPAT.
  - Nova checagem "reinvestimento implícito na perpetuidade": compara 1 − FCFF ÷ NOPAT do último ano projetado com g ÷ ROIC. ALERTA quando a diferença for grande ou quando houver crescimento positivo com reinvestimento zero ou negativo ("crescimento de graça").
  - Nova opção de valor terminal pela fórmula de value driver: VT = NOPAT do ano seguinte × (1 − g ÷ ROIC) ÷ (WACC − g). O ROIC na perpetuidade é premissa registrada; sugestão padrão igual ao WACC, quando não houver vantagem competitiva durável.
- **Horizonte de 5 ou 10 anos (no MVP, Fase 4).** Campo na aba Empresa. Com 10 anos, os anos 6 a 10 convergem em linha reta do ano 5 para os valores de longo prazo (crescimento → g; margem → margem de longo prazo; reinvestimento → coerente com g ÷ ROIC). O valor terminal fica no fim do último ano, com a mesma regra de desconto do meio de período (Gordon em N − 0,5; múltiplo de saída em N). Motivo: planos de empresas fechadas muitas vezes ainda crescem forte no ano 5.
- **Alerta de necessidade de capital (no MVP, Fase 4).** Por cenário: caixa na data-base + FCFF acumulado ano a ano. Se ficar negativo, ALERTA com o menor valor e o ano ("o plano precisa de R$ X de capital novo até o ano N"). O aviso também aparece na interface e no pitchbook.
- **Coluna "Como é calculado" (no MVP, Fase 5).** Uma frase simples ao lado de cada linha com fórmula nas abas DRE, BP, DFC, Projecao, WACC e DCF. A IA escreve a primeira versão e o Nicholas revisa. Teste automático: toda linha com fórmula nessas abas tem a frase.
- **Nada de funções voláteis ou novas no modelo:** sem `ALEATÓRIO()`/`RAND()` e sem `PROCX`/`XLOOKUP` ou matrizes dinâmicas. O resultado precisa ser o mesmo a cada recálculo (foto congelada, testes, LibreOffice). Simulações, se um dia entrarem, rodam em Python com sorteio reproduzível e gravam só os resultados no Excel.
- **Mudou o modelo, muda a versão** (v1.1, v1.2…), com registro no diário de decisões.

## Convenções de código

- Variáveis, funções e arquivos com nome em inglês. Comentários, mensagens, interface e documentos em português.
- Funções pequenas, com type hints e uma docstring curta.
- Toda regra financeira (LTM, dívida líquida, de-para das contas) tem teste em `tests/` com números conferidos à mão.
- Nenhum caminho fixo no código: usar o `.env` e um arquivo de configuração.

## Ritmo de trabalho (sem sessões fixas)

O trabalho é contínuo: segue até o Nicholas dizer que precisa parar e recomeça quando ele voltar. Por isso o projeto precisa poder parar a qualquer momento sem perder nada.

- **Trabalhe em etapas pequenas.** Cada etapa termina com algo que funciona e foi testado.
- **Ao fim de cada etapa, sempre:**
  1. o commit, já feito por você, com a mensagem em português;
  2. **"O que o produto ganhou"**: 2 a 4 linhas em linguagem de negócio que o Nicholas consiga contar numa entrevista (o que o programa passou a fazer, o que foi validado e contra qual referência);
  3. o que ele precisa conferir, quando houver algo de produto ou de finanças;
  4. a próxima etapa.
- **Quando o Nicholas disser "vamos parar":** termine ou desfaça a mudança em andamento, faça o commit e atualize `docs/onde-paramos.md` com o que está pronto, o que está pela metade e a próxima etapa.
- **Quando ele disser "vamos continuar":** leia `docs/onde-paramos.md` e retome dali.
- **Ao fechar cada fase do roteiro,** entregue um resumo para ele colar na conversa de planejamento: o que foi feito, riscos e bloqueios, se o projeto está adiantado, no prazo ou atrasado em relação à meta, e as decisões que dependem dele.

Atualize `docs/backlog.md` e `docs/diario-decisoes.md` sempre que houver mudança.

## Comandos

- `uv run streamlit run app.py`: abre a interface.
- `uv run pytest`: roda os testes.

## Fora do escopo

Bancos e seguradoras, LBO completo, lista de compradores (buyer list), data room e acompanhamento de due diligence.

## Depois do MVP (não fazer agora)

Ideias aprovadas para depois, sem entrar no escopo congelado:
- motor de DCF em Python que recalcula o Excel e precisa bater com ele (dupla checagem);
- Monte Carlo em cima desse motor, com sorteio reproduzível e correlação entre premissas;
- faixa mínimo/máximo por premissa, como limite de sanidade e entrada do Monte Carlo;
- campo de "narrativa" por cenário (a história que justifica os números);
- soma das partes com um múltiplo por negócio, cada um com a justificativa contra os pares.

## Referências externas

Repositórios e modelos de terceiros servem só como fonte de ideias. Não copiar código, fórmulas ou planilhas para o repositório. Registrar no diário de decisões de onde veio cada ideia. Estudados em 22/12/2026: DCF em Python de Farbod Baharkoush (sem licença) e modelo da Tesla da ARK Invest (licença CC BY-NC 4.0).
