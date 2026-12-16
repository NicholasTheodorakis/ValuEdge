# CLAUDE.md — Valuedge

> O Claude Code lê este arquivo no início de toda sessão. Se uma regra mudar, atualize aqui e registre o motivo em `docs/diario-decisoes.md`.

## O projeto

Copiloto do analista de Investment Banking. O programa lê as demonstrações financeiras de uma empresa não financeira, preenche o modelo padrão de Excel (`modelo/Modelo_Padrao_Valuation_IB_vX.Y.xlsx`), roda as checagens, calcula o valuation (DCF, comparáveis, transações precedentes, football field) e monta a estrutura do pitchbook.

- O **programa** faz o trabalho mecânico: extrair, organizar, classificar, conferir, calcular e montar.
- O **analista** faz o julgamento: premissas, revisão e conclusões.
- Toda decisão de produto segue essa divisão.

Objetivo: um projeto demonstrável em entrevistas de estágio em IB. **MVP pronto em 4/3/2027.**

## Como trabalhar com o Nicholas

- Nicholas é o dono do produto e o analista que valida os números. **Ele não vai programar e não quer aprender a programar.** Usa Windows.
- **O código é com você.** Decisões técnicas (bibliotecas, estrutura, como implementar) você toma sozinho e registra no diário de decisões quando forem relevantes.
- **Pergunte só decisões de produto ou de finanças.** Exemplos: qual critério de EBITDA usar, como tratar um item da dívida líquida, o que aparece num slide.
- Erro técnico: corrija e, se ele afetar algum resultado, diga em uma linha o que aconteceu. Não dê aula de programação.
- **Mostre resultados, não código.** O que mudou na planilha, na interface ou no pitchbook, e onde ele confere isso.
- Quando um número divergir de um material de referência, explique a causa provável em termos de finanças. Exemplos: critério de IFRS 16, EBITDA ajustado ou reportado, LTM ou exercício fechado, data-base diferente.
- Mantenha o código simples e com testes: o programa precisa ser confiável, não elegante.

## Ferramentas (decididas em 4/12/2026)

- **Python 3.13**, gerenciado com **uv**: `uv add <biblioteca>` para instalar e `uv run <comando>` para rodar. Não usar `pip` direto.
- Bibliotecas agora: `pandas`, `openpyxl`, `requests`, `streamlit`, `python-dotenv`, `pytest`.
- Bibliotecas depois: `anthropic`, `pydantic`, `pdfplumber`, `python-pptx`.
- Recalcular o Excel: **LibreOffice em modo headless** (sem abrir janela). O caminho do executável fica em `LIBREOFFICE_PATH`, no `.env`.
- Versões: **Git + GitHub**, com repositório público.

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
   - O valuation não é liberado enquanto houver ERRO na aba Checagens.
4. **Validação humana.** O que a IA extrai ou classifica passa pela revisão do usuário antes de entrar no valuation.
5. **Determinístico quando der, IA quando precisar.**
   - Dados estruturados (dados abertos da CVM): código simples, sem IA.
   - Texto, PDFs, notas explicativas, classificação de contas e comentários do pitchbook: IA.
   - A IA sempre responde num formato fixo, validado com `pydantic`, que traz valor, fonte (página ou conta) e nível de confiança.
6. **Padrão brasileiro.**
   - CPC/IFRS, demonstrações consolidadas, valores em R$ mil, IR + CSLL de 34% no longo prazo (a alíquota do ano 1 pode ser a efetiva, decidida pelo analista), JCP.
   - IFRS 16 com e sem arrendamentos.
   - Dividendos e JCP a pagar ficam fora da dívida líquida. Só entram se um contrato ou covenant disser que entram, com a cláusula registrada na aba Fontes.
   - Sempre a versão mais recente: reapresentações substituem a original.
   - Só empresas não financeiras.
7. **Dados públicos ou fictícios.** Nunca dados confidenciais. Nunca commitar chaves: o `.env` fica no `.gitignore`.
8. **Não é recomendação de investimento.** Esse aviso aparece na interface e no README.
9. **Pesquise antes de afirmar.** Formatos de dados, bibliotecas, APIs e preços mudam. Confirme a situação atual e registre a data da consulta.

## Validação contra materiais de referência

A validação do programa é feita por tentativa e erro: comparar o que ele gera com research de bancos e com materiais de IB que o Nicholas já tem.

- **Uma planilha por empresa de teste** em `referencias/<empresa>.csv`, com as colunas `metrica, periodo, valor, criterio, fonte, pagina`. Exemplos de métricas: receita líquida, EBITDA, dívida líquida, EV/EBITDA, preço-alvo.
- **O programa gera um relatório de comparação:**
  - o valor do programa;
  - o valor da referência;
  - a diferença em %;
  - a causa provável, quando der para identificar.
- **Divergência não é automaticamente erro.** Research usa critérios próprios (EBITDA ajustado, com ou sem IFRS 16, data-base, estimativas). Registre o critério de cada lado antes de concluir.
- **Divergência explicada** vai para o relatório. **Divergência sem explicação** vira item no `docs/backlog.md`.
- **Os materiais de referência nunca vão para o GitHub:** costumam ser conteúdo licenciado. O repositório público recebe só os resultados agregados (ex.: "% de métricas dentro de 2% da referência"), sem reproduzir o material.

## Regras do modelo de Excel

- **Os cálculos ficam no Excel, em fórmulas.** O programa só escreve em células de entrada (texto azul) e nas abas Fontes, Mapeamento e LogPremissas. **Nunca sobrescrever uma fórmula:** antes de escrever numa célula, confirmar que o conteúdo dela não começa com `=`.
- **Convenção de cores:** azul = dado digitado; preto = fórmula; verde = vínculo com outra aba; fundo amarelo = premissa-chave.
- **Sinais:** na DRE, custos e despesas são negativos; na DFC, saídas de caixa são negativas.
- **Duas cópias do arquivo:**
  - a **entregue**, escrita com `openpyxl` (o Excel recalcula ao abrir);
  - a **de leitura**, recalculada pelo LibreOffice headless, só para o programa ler resultados (checagens e pitchbook).
  - Nunca entregar ao usuário a cópia regravada pelo LibreOffice.
- **Cuidados ao mudar o modelo** (defeitos corrigidos na v1.1, com testes):
  - Lista suspensa que busca dados em outra aba usa **intervalo nomeado** (ex.: `CodigosCatalogo`). Com referência direta, o `openpyxl` apaga a lista ao salvar.
  - Data dentro de fórmula não usa `TEXT(...;"dd/mm/yyyy")`, que só funciona no Excel em inglês. Montar com `DAY`, `MONTH` e `YEAR`.
- **Mudou o modelo, muda a versão** (v1.1, v1.2…), com registro no diário de decisões.

## Convenções de código

- Variáveis, funções e arquivos com nome em inglês. Comentários, mensagens, interface e documentos em português.
- Funções pequenas, com type hints e uma docstring curta.
- Toda regra financeira (LTM, dívida líquida, de-para das contas) tem teste em `tests/` com números conferidos à mão.
- Nenhum caminho fixo no código: usar o `.env` e um arquivo de configuração.

## Como cada sessão funciona (75 min, das 17:00 às 18:15)

**Início:**
- o objetivo, em uma frase;
- as tarefas em ordem, com o tempo estimado de cada uma;
- o que precisa estar aberto ou instalado.

**Durante:** você implementa e testa. Mostre o resultado no Excel, na interface ou no relatório de comparação, e peça a validação dele só no que for produto ou finanças.

**Fim (últimos 10 minutos), sempre:**
1. o que ficou pronto e o que ficou pendente;
2. o commit, já feito por você, com a mensagem em português;
3. **"O que o produto ganhou hoje"**: 3 a 5 linhas em linguagem de negócio que o Nicholas consiga contar numa entrevista (o que o programa passou a fazer, o que foi validado e contra qual referência);
4. o plano da próxima sessão;
5. na última sessão da semana, o **relatório semanal**, para ele colar na conversa de planejamento:
   - o que foi feito e o que falta para o objetivo da fase;
   - riscos e bloqueios;
   - se o projeto está adiantado, no prazo ou atrasado;
   - as decisões que dependem dele.

Atualize `docs/backlog.md` e `docs/diario-decisoes.md` sempre que houver mudança.

## Comandos

- `uv run streamlit run app.py`: abre a interface.
- `uv run pytest`: roda os testes.

## Fora do escopo

Bancos e seguradoras, LBO completo, lista de compradores (buyer list), data room e acompanhamento de due diligence.
