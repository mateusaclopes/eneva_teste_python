# Análise de Carga Verificada por Estação do Ano

Projeto desenvolvido para o teste de Python do Programa de Estágio Eneva 2026.

O objetivo é consultar dados de carga verificada na API de Dados Abertos do ONS e gerar uma análise comparativa da carga global média por estação do ano, ano e subsistema.

## Fonte dos dados

Os dados são obtidos pela API pública de Carga Global Verificada do ONS:

```text
https://apicarga.ons.org.br/prd/cargaverificada
```

Endpoint utilizado:

```text
GET /cargaverificada
```

Parâmetros usados:

```text
dat_inicio
dat_fim
cod_areacarga
```

A API possui limite de consulta de até 3 meses por chamada. Por isso, o código divide automaticamente o período total em blocos menores.

## Interpretação do problema

O problema foi interpretado como uma análise comparativa da carga global verificada nos subsistemas elétricos brasileiros, considerando os anos de 2021, 2022 e 2023 e as quatro estações do ano.

Como a base da API possui dados semi-horários, cada registro representa uma medição de carga em um intervalo de 30 minutos. A análise, portanto, não utiliza valores pontuais isolados, mas sim a média da carga global dentro de cada combinação de ano, estação e subsistema.

Foram considerados apenas os códigos de subsistema elétrico disponíveis na API: `SECO`, `S`, `NE` e `N`. Outros códigos existentes na API, como áreas geoelétricas e perdas, não foram utilizados porque o objetivo do teste é comparar os dados por subsistema.

O campo utilizado foi `val_cargaglobal`, pois ele representa a carga global verificada em MWmed. Os demais campos retornados pela API foram desconsiderados por não fazerem parte do foco principal da análise.

As estações do ano foram classificadas com base no horário de Brasília. Como a API retorna o campo `din_referenciautc` em UTC, foi feita a conversão para `America/Sao_Paulo` antes da classificação da estação. Para o agrupamento anual, foi utilizada a coluna `dat_referencia`, pois ela representa a data de referência do dado.

## Período analisado

Foram analisados os anos:

```text
2021
2022
2023
```

O intervalo total utilizado foi:

```text
2021-01-01 até 2023-12-31
```

## Subsistemas analisados

Foram considerados os quatro subsistemas disponíveis na API:

| Código | Subsistema |
|---|---|
| SECO | Sudeste/Centro-Oeste |
| S | Sul |
| NE | Nordeste |
| N | Norte |

## Campo utilizado

A análise utiliza o campo:

```text
val_cargaglobal
```

Esse campo representa a carga global verificada em MWmed, com dados em periodicidade semi-horária.

## Critério das estações do ano

Os registros foram classificados conforme a estação vigente no horário de Brasília.

A API retorna o instante `din_referenciautc` em UTC. Por isso, o código converte esse horário para `America/Sao_Paulo` antes de classificar a estação.

O ano de análise é definido pela coluna `dat_referencia`, pois ela representa a data de referência do dado.

## Funcionalidades

O projeto executa as seguintes etapas:

1. Consulta dados de carga verificada na API do ONS.
2. Divide as chamadas em blocos de até 3 meses.
3. Trata os dados retornados pela API.
4. Classifica os registros por ano e estação do ano.
5. Calcula a média de carga global por ano, estação e subsistema.
6. Gera uma tabela comparativa.
7. Identifica a estação com maior consumo médio.
8. Identifica a estação com menor consumo médio.
9. Calcula o crescimento anual da carga média.
10. Gera gráficos comparativos.
11. Salva os resultados em Excel.
12. Registra a execução em arquivo de log.

## Estrutura do projeto

```text
eneva_teste_python/
│
├── main.py
├── requirements.txt
├── README.md
├── desenvolvimento.ipynb
├── log.txt
│
└── output/
    ├── analise_carga_verificada.xlsx
    ├── grafico_comparativo_SECO.png
    ├── grafico_comparativo_S.png
    ├── grafico_comparativo_NE.png
    ├── grafico_comparativo_N.png
    └── grafico_delta_anual.png
```

## Arquivos gerados

Após a execução, o projeto cria a pasta `output` com os seguintes arquivos:

| Arquivo | Descrição |
|---|---|
| analise_carga_verificada.xlsx | Excel com os dados tratados e tabelas da análise |
| grafico_comparativo_SECO.png | Gráfico comparativo do subsistema SECO |
| grafico_comparativo_S.png | Gráfico comparativo do subsistema Sul |
| grafico_comparativo_NE.png | Gráfico comparativo do subsistema Nordeste |
| grafico_comparativo_N.png | Gráfico comparativo do subsistema Norte |
| grafico_delta_anual.png | Gráfico de delta anual da carga média |

### Observação sobre os gráficos

O arquivo `grafico_delta_anual.png` é o gráfico que atende diretamente ao requisito de delta anual entre os anos analisados. Ele compara, para cada estação e subsistema, a variação da carga global média entre `2022 vs 2021` e `2023 vs 2022`.

Os arquivos `grafico_comparativo_SECO.png`, `grafico_comparativo_S.png`, `grafico_comparativo_NE.png` e `grafico_comparativo_N.png` são gráficos complementares. Eles mostram os valores médios absolutos da carga global por estação e ano em cada subsistema, servindo como apoio visual para interpretar os deltas.

O arquivo `log.txt` é gerado na raiz do projeto e registra as chamadas da API, status code, quantidade de registros retornados e etapas principais da execução.

## Interpretação dos resultados

A análise mostrou diferenças relevantes entre os subsistemas ao longo das estações e dos anos avaliados.

O maior consumo médio observado ocorreu no subsistema `SECO`, durante a primavera de 2023, com média de 45.898,83 MWmed. Esse resultado é coerente com o peso do subsistema Sudeste/Centro-Oeste na carga total do sistema elétrico brasileiro.

O menor consumo médio observado ocorreu no subsistema `N`, durante o verão de 2021, com média de 5.764,11 MWmed. Esse comportamento também é esperado, considerando que o subsistema Norte apresenta menor carga média quando comparado aos demais subsistemas analisados.

Na comparação anual, o ano de 2023 apresentou crescimento em praticamente todas as combinações de estação e subsistema em relação a 2022. O maior aumento absoluto ocorreu no subsistema `SECO`, durante a primavera, com delta de 5.151,06 MWmed em relação ao ano anterior.

O gráfico de delta anual foi construído em formato de matriz para facilitar a leitura das variações entre anos. Esse formato permite identificar rapidamente quais combinações apresentaram crescimento ou redução, evitando excesso de categorias em um gráfico de barras tradicional.

## Como executar

### 1. Criar ambiente virtual

No terminal, dentro da pasta do projeto:

```bash
python -m venv .venv
```

### 2. Ativar ambiente virtual no Windows

```bash
.venv\Scripts\activate.bat
```

### 3. Instalar dependências

```bash
pip install -r requirements.txt
```

### 4. Executar o projeto

```bash
python main.py
```

## Dependências

As bibliotecas utilizadas estão listadas no arquivo `requirements.txt`.

Principais bibliotecas:

```text
requests
pandas
openpyxl
matplotlib
numpy
```

## Resultados principais

A análise gera:

- média de carga global por ano, estação e subsistema;
- tabela comparativa entre subsistemas;
- identificação do maior consumo médio;
- identificação do menor consumo médio;
- crescimento anual em MWmed e percentual;
- gráfico principal de delta anual entre os anos analisados;
- gráficos complementares com os valores médios absolutos por subsistema.

## Observação 

O verão aparece em dois blocos dentro de cada ano civil: no início do ano e no fim do ano. Por isso, a estação "Verão" foi considerada dentro dos limites do próprio ano analisado, sem buscar dados de 2020 ou 2024.