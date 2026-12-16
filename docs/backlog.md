# Backlog

## Modelo v1.1 (concluído em 16/12/2026)
- [x] **Cabeçalho da data-base.** No Excel em português, `DRE!H4`, `BP!H4` e `DFC!H4` mostravam "30/09/yyyy" em vez de "30/09/2026".
- [x] **Lista suspensa da aba Mapeamento.** `Mapeamento!H7:H506` perdia a lista de códigos quando o programa salvava o arquivo.

## Próximas etapas
- [ ] Ler a DFP e o ITR de uma companhia aberta nos dados abertos da CVM.
- [ ] Fazer o de-para das contas da CVM para o Catalogo do modelo.
- [ ] Registrar a origem de cada número na aba Fontes durante o preenchimento.
- [x] Bloquear o valuation enquanto houver ERRO na aba Checagens. (16/12/2026)
- [x] Criar a primeira versão do painel (`app.py`). (16/12/2026)

## Próximas versões do painel
- [ ] Escolher uma companhia aberta e trazer os dados da CVM.
- [ ] Anexar Excel desorganizado ou PDF, com revisão da classificação das contas pelo analista.
- [ ] Editar comparáveis, transações e dados da empresa no painel (hoje, só no Excel).
- [ ] Registrar em LogPremissas a troca do critério de IFRS 16 e do método do valor terminal.
- [ ] Layout em janela estreita: os números do topo ficam cortados e os rótulos do football field se sobrepõem.
- [ ] Esconder o aviso em inglês do Streamlit que aparece ao abrir.
- [ ] Gerar a estrutura do pitchbook.

## Decisões de finanças para o Nicholas
- [x] **IFRS 16 no DCF.** Resolvido na v1.2 com a premissa de novos arrendamentos. (16/12/2026)
- [ ] **Sazonalidade do ano 1.** O período parcial é proporcional aos dias. Em empresas sazonais, como varejo no 4º trimestre, avaliar usar o peso do trimestre.
