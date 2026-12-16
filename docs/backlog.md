# Backlog

## Modelo v1.1
- [ ] **Cabeçalho da data-base.** No Excel em português, `DRE!H4`, `BP!H4` e `DFC!H4` mostram "30/09/yyyy" em vez de "30/09/2026". O formato de data dentro da fórmula só funciona no Excel em inglês. Não afeta os cálculos. (achado em 16/12/2026)
- [ ] **Lista suspensa da aba Mapeamento.** `Mapeamento!H7:H506` perde a lista de códigos quando o programa salva o arquivo. Usar um intervalo nomeado e testar um ciclo de salvar e abrir. (achado em 4/12/2026)

## Próximas etapas
- [ ] Ler a DFP e o ITR de uma companhia aberta nos dados abertos da CVM.
- [ ] Fazer o de-para das contas da CVM para o Catalogo do modelo.
- [ ] Registrar a origem de cada número na aba Fontes durante o preenchimento.
- [ ] Bloquear o valuation enquanto houver ERRO na aba Checagens.
- [ ] Criar a interface (`app.py`).

## Decisões de finanças para o Nicholas
- [ ] **IFRS 16 no DCF.** No critério pós-IFRS 16, o fluxo projetado não desconta o aluguel nem a renovação dos contratos, mas a dívida inclui só os arrendamentos atuais. Isso tende a inflar o valor de empresas com muitos aluguéis, como varejo. Decidir se o modelo inclui a renovação no capex ou se usa o critério pré-IFRS 16 nesses casos.
