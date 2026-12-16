# Backlog

## Modelo v1.1 (concluído em 16/12/2026)
- [x] **Cabeçalho da data-base.** No Excel em português, `DRE!H4`, `BP!H4` e `DFC!H4` mostravam "30/09/yyyy" em vez de "30/09/2026".
- [x] **Lista suspensa da aba Mapeamento.** `Mapeamento!H7:H506` perdia a lista de códigos quando o programa salvava o arquivo.

## Próximas etapas
- [x] Ler a DFP e o ITR de uma companhia aberta nos dados abertos da CVM. (WEG, 16/12/2026)
- [x] Fazer o de-para das contas da CVM para o Catalogo do modelo. (WEG, 16/12/2026)
- [x] Registrar a origem de cada número na aba Fontes durante o preenchimento. (16/12/2026)
- [ ] Testar o de-para com outras empresas, de outros setores.
- [ ] Baixar de novo os arquivos da CVM quando sair um ITR ou uma DFP (hoje, o programa usa a cópia já baixada).
- [ ] Ler das notas explicativas o que a CVM não publica em tabela: arrendamentos, risco sacado, vencimentos da dívida.

## Divergências a investigar
- [ ] **WEG, capex do 3T26:** o programa tem R$ 863 mi (caixa pago em imobilizado e intangível); a imprensa publicou R$ 905 mi. Conferir o critério no release oficial.
- [x] Bloquear o valuation enquanto houver ERRO na aba Checagens. (16/12/2026)
- [x] Criar a primeira versão do painel (`app.py`). (16/12/2026)

## Próximas versões do painel
- [x] Escolher uma companhia aberta e trazer os dados da CVM. (WEG, 16/12/2026)
- [ ] Anexar Excel desorganizado ou PDF, com revisão da classificação das contas pelo analista.
- [ ] Editar comparáveis, transações e dados da empresa no painel (hoje, só no Excel).
- [ ] Registrar em LogPremissas a troca do critério de IFRS 16 e do método do valor terminal.
- [ ] Layout em janela estreita: os números do topo ficam cortados e os rótulos do football field se sobrepõem.
- [ ] Esconder o aviso em inglês do Streamlit que aparece ao abrir.
- [ ] Gerar a estrutura do pitchbook.

## Decisões de finanças para o Nicholas
- [x] **IFRS 16 no DCF.** Resolvido na v1.2 com a premissa de novos arrendamentos. (16/12/2026)
- [ ] **Alíquota da WEG.** A alíquota efetiva histórica é de 11% a 20%, contra os 34% do modelo.
- [x] **Dividendos declarados e não pagos.** Ficam fora da dívida líquida, salvo contrato ou covenant que os inclua. (16/12/2026)
- [ ] **Covenants da WEG.** Conferir na nota de empréstimos se há cláusula que inclua os dividendos a pagar (R$ 4,6 bi em 30/09/2026).
- [ ] **Sazonalidade do ano 1.** O período parcial é proporcional aos dias. Em empresas sazonais, como varejo no 4º trimestre, avaliar usar o peso do trimestre.
