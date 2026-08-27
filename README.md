# Dashboard de Medicao Progen

## Sobre o Projeto

Este projeto consiste em um dashboard desenvolvido no Power BI para analise e acompanhamento das medicoes operacionais realizadas pela Progen. O objetivo e consolidar os dados extraidos do sistema SGM (Sistema de Gestao de Manutencao) e das planilhas de ciclo de medicao das filiais de **Petropolis** e **Teresopolis**, proporcionando visibilidade clara sobre a producao das equipes, o faturamento por tipo de atividade e os prazos de entrega.

Devido a politicas de seguranca da informacao, todos os arquivos de dados sensiveis (planilhas `.xlsx`/`.xls`) e o arquivo `.pbix` com os dados carregados estao protegidos pelo `.gitignore` e nao foram publicados neste repositorio. O arquivo disponivel e o **template** `.pbit`, que preserva toda a estrutura visual, as formulas DAX e os passos de tratamento no Power Query, porem sem nenhum dado real embutido.

---

## Fonte de Dados

O modelo e alimentado por uma unica fonte principal:

- **Arquivo:** `Medicao Progen - SOT - Petropolis 2026.xlsx`
- **Tabela utilizada:** `Tabela111`
- **Tipo de conexao:** Importacao direta (Import Mode)

O arquivo contem os registros de Ordens de Servico de Medicao (SOT) com informacoes de ciclo, execucao, encarregado, processo, prefixo da equipe, valores e status de validacao no SGM.

---

## Tratamento de Dados (Power Query)

O tratamento dos dados foi realizado no Power Query com as seguintes etapas:

1. **Conexao com a fonte:** leitura do arquivo Excel e selecao da tabela `Tabela111`.
2. **Tipagem das colunas:** todas as colunas tiveram seus tipos de dados definidos explicitamente (datas, texto, numero inteiro, numero decimal).
3. **Classificacao:** os registros foram ordenados por `CICLO` em ordem crescente.
4. **Remocao de colunas desnecessarias:** foram removidas as colunas `PROJETO`, `TIPO DE EQUIPE`, `SUPERVISOR`, `ALIM`, `PONTO ELETRICO`, `AREA PE`, `CODIGO SAP`, `CODIGO VOZ`, `DESCRICAO DA VOZ`, `UND`, `QTD`, `VALOR UNITARIO`, `OBS MEDICAO`, `VOZ CONCAT` e `GRUPO DE INSTALACAO`, mantendo apenas o necessario para os calculos e visualizacoes.
5. **Coluna calculada - Arredondar para Cima:** adicionada coluna calculada com `Number.RoundUp([VALOR TOTAL])` para uso em metricas visuais.
6. **Arredondamento do valor total:** o campo `VALOR TOTAL` foi arredondado para 2 casas decimais com `Number.Round`.

### Colunas mantidas no modelo final

| Coluna              | Tipo de Dado |
|---------------------|--------------|
| CICLO               | Data         |
| BASE                | Texto        |
| EXECUCAO            | Data         |
| DIA SEMANA          | Texto        |
| ENTREGA DO PONTO    | Data         |
| MOVIMENTACAO        | Data         |
| PREFIXO             | Texto        |
| TIPO DE ATIVIDADE   | Texto        |
| STATUS              | Texto        |
| ENCARREGADO         | Texto        |
| PROCESSO            | Texto        |
| VALOR TOTAL         | Numero       |
| STATUS SGM          | Texto        |
| Mes Mov             | Data         |
| Mes Validacao       | Data         |
| Arredondar para Cima| Inteiro      |

---

## Medidas DAX

Todas as medidas abaixo estao criadas na tabela `Tabela111`.

### Producao Total

Soma o valor total de todas as ordens de servico registradas, sem filtro de status, servindo como base de referencia geral.

```dax
Producao Total = SUM(Tabela111[VALOR TOTAL])
```

---

### Faturamento Liquido

Agregacao do faturamento validado, somando os tres tipos de atividade faturavel (Obras, Gasto e Investimento) com status concluido e finalizado no SGM.

```dax
Faturamento Liquido =
    ([Faturamento Gasto] + [Faturamento Investimento] + [Faturamento Obras])
```

---

### Faturamento Obras

Calcula o total faturado para ordens do tipo **Obras**, que ja possuem data de Movimentacao registrada (indicando que o faturamento foi movimentado no sistema).

```dax
Faturamento Obras =
CALCULATE(
    SUM(Tabela111[VALOR TOTAL]),
    Tabela111[TIPO DE ATIVIDADE] = "Obras",
    Tabela111[STATUS] = "Concluido",
    NOT(ISBLANK(Tabela111[MOVIMENTACAO]))
)
```

---

### Faturamento Gasto

Calcula o total faturado para ordens do tipo **Gasto**, considerando apenas as que estao com status Concluido no campo operacional e Finalizado no SGM.

```dax
Faturamento Gasto =
CALCULATE(
    SUM(Tabela111[VALOR TOTAL]),
    Tabela111[TIPO DE ATIVIDADE] = "Gasto",
    Tabela111[STATUS] = "Concluido",
    Tabela111[STATUS SGM] = "Finalizado"
)
```

---

### Faturamento Investimento

Mesma logica do Faturamento Gasto, porem aplicado as ordens classificadas como **Investimento**.

```dax
Faturamento Investimento =
CALCULATE(
    SUM(Tabela111[VALOR TOTAL]),
    Tabela111[TIPO DE ATIVIDADE] = "Investimento",
    Tabela111[STATUS] = "Concluido",
    Tabela111[STATUS SGM] = "Finalizado"
)
```

---

### Faturamento Linha Viva

Calcula o faturamento de servicos de **manutencao em rede energizada (linha viva)**, filtrando pelos prefixos especificos das equipes de Petropolis e Teresopolis que executam esse tipo de trabalho.

```dax
Faturamento Linha Viva =
CALCULATE(
    SUM(Tabela111[VALOR TOTAL]),
    Tabela111[PROCESSO] = "Manutencao",
    Tabela111[STATUS] = "Concluido",
    Tabela111[PREFIXO] IN {"PELV01", "PELV02", "TELV01", "TELV02"},
    Tabela111[STATUS SGM] IN {"Finalizado", "Obra"}
)
```

---

### Faturamento Linha Morta

Calcula o faturamento de servicos de **manutencao em rede desenergizada (linha morta)**, com os prefixos das equipes dedicadas a este servico em Petropolis e Teresopolis.

```dax
Faturamento Linha Morta =
CALCULATE(
    SUM(Tabela111[VALOR TOTAL]),
    Tabela111[PROCESSO] = "Manutencao",
    Tabela111[STATUS] = "Concluido",
    Tabela111[PREFIXO] IN {
        "PELMO01", "PELMO02", "PELMO04", "PELMO05", "PELMO06",
        "PELMO07", "PELMO08", "PELMO09", "PELMO10",
        "TELMO01", "TELMO02", "TELMO03", "TELMO04", "TELMO05", "TELMO06",
        "PESWAT01", "TESWT01"
    },
    Tabela111[STATUS SGM] IN {"Finalizado", "Obra"}
)
```

---

### Faturamento Poda

Calcula o faturamento das equipes de **poda de arvores** em ambas as filiais, identificadas pelo processo PODA e pelos respectivos prefixos.

```dax
Faturamento Poda =
CALCULATE(
    SUM(Tabela111[VALOR TOTAL]),
    Tabela111[PROCESSO] = "PODA",
    Tabela111[STATUS] = "Concluido",
    Tabela111[PREFIXO] IN {
        "PEPOD01", "PEPOOD2", "PEPOD03", "PEPOD04", "PEPOD05", "PEPOD06",
        "TEPOD01", "TEPOD02", "TEPOD03", "TEPOD04", "TEPOD05"
    },
    Tabela111[STATUS SGM] IN {"Finalizado", "Obra"}
)
```

---

### Porcentagem do Faturamento Total

Indica a proporcao do faturamento liquido validado em relacao ao total bruto produzido, util para monitorar o percentual de validacao/aprovacao das medicoes.

```dax
Porcentagem do Faturamento Total =
    ([Faturamento Gasto] + [Faturamento Investimento] + [Faturamento Obras])
    / [Producao Total]
```

---

### Media de Dias Entrega de Pontos

Calcula a media, em dias, do intervalo entre a data de **Execucao** do servico e a data de **Entrega do Ponto** (registro no sistema), permitindo monitorar a agilidade das equipes na medicao.

```dax
Media de dias Entrega de Pontos =
AVERAGEX(
    Tabela111,
    DATEDIFF(Tabela111[EXECUCAO], Tabela111[ENTREGA DO PONTO], DAY)
)
```

---

## Visuais Customizados Utilizados

O dashboard faz uso dos seguintes visuais do marketplace do Power BI:

- **Radar Chart** - Analise comparativa por multiplos eixos
- **Aster Plot** - Representacao proporcional em formato de rosca segmentada
- **Bar of Pie Chart** - Grafico de barras integrado com pizza para detalhar categorias
- **Smart Filter Pro (OKViz)** - Filtro avancado com busca textual
- **Multi Filter** - Selecao multipla de categorias
- **Power Slicer** - Segmentador de dados com opcoes avancadas de layout
- **Mass Filter** - Filtro em massa para grandes volumes de categorias
- **Timeline Slicer** - Segmentador de datas com visualizacao de linha do tempo
- **Date Picker** - Selecao de datas por calendario
- **Treemap Bar Chart** - Mapa de arvore combinado com barras

---

## Como Visualizar o Projeto

1. Baixe o arquivo `Dashboard Faturamento.pbit` disponivel neste repositorio.
2. Abra o arquivo no **Power BI Desktop**.
3. O Power BI solicitara os caminhos das fontes de dados. Aponte para o seu arquivo local de medicao no formato esperado.
4. O layout, as formulas DAX e todas as regras de negocio estarao intactas e prontas para uso.

## Tecnologias Utilizadas

- Power BI Desktop (Power Query, DAX, Visualizacao de Dados)
- Microsoft Excel (Fonte de dados original)
