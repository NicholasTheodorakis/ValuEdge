# Diário de decisões

Registro das decisões relevantes, da mais recente para a mais antiga.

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
