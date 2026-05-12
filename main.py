# ============================================================
# Análise de Carga Verificada por Estação do Ano
# Teste Python - Programa de Estágio Eneva
# ============================================================

from pathlib import Path
import logging

import requests
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.colors as mcolors
import numpy as np

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ------------------------------------------------------------
# Configurações gerais da análise
# ------------------------------------------------------------

URL_API = "https://apicarga.ons.org.br/prd/cargaverificada"

DATA_INICIO_ANALISE = "2021-01-01"
DATA_FIM_ANALISE = "2023-12-31"

SUBSISTEMAS = ["SECO", "S", "NE", "N"]

NOMES_SUBSISTEMAS = {
    "SECO": "Sudeste/Centro-Oeste",
    "S": "Sul",
    "NE": "Nordeste",
    "N": "Norte",
}

ORDEM_ESTACOES = ["Verão", "Outono", "Inverno", "Primavera"]
ORDEM_SUBSISTEMAS = ["SECO", "S", "NE", "N"]

FUSO_BRASIL = "America/Sao_Paulo"

PASTA_OUTPUT = Path("output")
CAMINHO_LOG = Path("log.txt")
CAMINHO_EXCEL = PASTA_OUTPUT / "analise_carga_verificada.xlsx"
# ------------------------------------------------------------
# Configuração de logs
# ------------------------------------------------------------

def configurar_log():
    """
    Configura o log da execução.

    O log é exibido no terminal e também salvo em log.txt,
    conforme solicitado no enunciado do teste.
    """
    logger = logging.getLogger("analise_carga")
    logger.setLevel(logging.INFO)

    # Evita duplicação de mensagens caso a função seja chamada mais de uma vez.
    logger.handlers.clear()

    formato = logging.Formatter(
        "%(asctime)s - %(levelname)s - %(message)s"
    )

    handler_console = logging.StreamHandler()
    handler_console.setFormatter(formato)

    handler_arquivo = logging.FileHandler(
        CAMINHO_LOG,
        mode="w",
        encoding="utf-8"
    )
    handler_arquivo.setFormatter(formato)

    logger.addHandler(handler_console)
    logger.addHandler(handler_arquivo)

    return logger


logger = configurar_log()
# ------------------------------------------------------------
# Funções de acesso à API
# ------------------------------------------------------------

def dividir_periodo_em_blocos(dat_inicio, dat_fim, meses_por_bloco=3):
    """
    Divide um intervalo de datas em blocos menores.

    A API limita a consulta a no máximo 3 meses por chamada.
    Por isso, períodos longos são quebrados automaticamente.
    """
    inicio = pd.to_datetime(dat_inicio)
    fim = pd.to_datetime(dat_fim)

    blocos = []
    data_atual = inicio

    while data_atual <= fim:
        fim_bloco = (
            data_atual
            + pd.DateOffset(months=meses_por_bloco)
            - pd.Timedelta(days=1)
        )

        if fim_bloco > fim:
            fim_bloco = fim

        blocos.append(
            (
                data_atual.strftime("%Y-%m-%d"),
                fim_bloco.strftime("%Y-%m-%d"),
            )
        )

        data_atual = fim_bloco + pd.Timedelta(days=1)

    return blocos


def buscar_carga_verificada(dat_inicio, dat_fim, cod_areacarga):
    """
    Busca dados de carga verificada na API do ONS.

    Retorna apenas as colunas usadas na análise.
    """
    parametros = {
        "dat_inicio": dat_inicio,
        "dat_fim": dat_fim,
        "cod_areacarga": cod_areacarga,
    }

    logger.info(
        f"Iniciando chamada da API: cod_areacarga={cod_areacarga}, "
        f"dat_inicio={dat_inicio}, dat_fim={dat_fim}"
    )

    resposta = requests.get(URL_API, params=parametros, timeout=30)

    logger.info(f"URL chamada: {resposta.url}")
    logger.info(f"Status code da API: {resposta.status_code}")

    resposta.raise_for_status()

    dados = resposta.json()
    df = pd.DataFrame(dados)

    logger.info(f"Registros retornados pela API: {len(df)}")

    colunas_necessarias = [
        "cod_areacarga",
        "dat_referencia",
        "din_referenciautc",
        "val_cargaglobal",
    ]

    df = df[colunas_necessarias].copy()

    df["dat_referencia"] = pd.to_datetime(df["dat_referencia"])
    df["din_referenciautc"] = pd.to_datetime(df["din_referenciautc"])
    df["val_cargaglobal"] = pd.to_numeric(
        df["val_cargaglobal"],
        errors="coerce"
    )

    logger.info("Dados convertidos para DataFrame tratado.")

    return df


def buscar_periodo_completo(dat_inicio, dat_fim, cod_areacarga):
    """
    Busca um período completo para um subsistema,
    respeitando o limite de 3 meses por chamada.
    """
    blocos = dividir_periodo_em_blocos(dat_inicio, dat_fim)
    lista_dfs = []

    for inicio_bloco, fim_bloco in blocos:
        logger.info(
            f"Buscando {cod_areacarga}: "
            f"{inicio_bloco} até {fim_bloco}"
        )

        df_bloco = buscar_carga_verificada(
            dat_inicio=inicio_bloco,
            dat_fim=fim_bloco,
            cod_areacarga=cod_areacarga
        )

        lista_dfs.append(df_bloco)

    df_final = pd.concat(lista_dfs, ignore_index=True)

    return df_final


def buscar_dados_completos():
    """
    Busca os dados de 2021 a 2023 para os quatro subsistemas.
    """
    dados_completos = []

    for subsistema in SUBSISTEMAS:
        logger.info("=" * 60)
        logger.info(
            f"Buscando dados do subsistema {subsistema} "
            f"({NOMES_SUBSISTEMAS[subsistema]})"
        )

        df_subsistema = buscar_periodo_completo(
            dat_inicio=DATA_INICIO_ANALISE,
            dat_fim=DATA_FIM_ANALISE,
            cod_areacarga=subsistema
        )

        dados_completos.append(df_subsistema)

    df_dados = pd.concat(dados_completos, ignore_index=True)

    logger.info(f"Total de registros obtidos: {len(df_dados)}")

    return df_dados
# ------------------------------------------------------------
# Funções de classificação das estações do ano
# ------------------------------------------------------------

TRANSICOES_ESTACOES = [
    ("2021-01-01 00:00", "Verão"),

    ("2021-03-20 06:38", "Outono"),
    ("2021-06-21 00:32", "Inverno"),
    ("2021-09-22 16:21", "Primavera"),
    ("2021-12-21 12:59", "Verão"),

    ("2022-03-20 12:33", "Outono"),
    ("2022-06-21 06:14", "Inverno"),
    ("2022-09-22 22:04", "Primavera"),
    ("2022-12-21 18:48", "Verão"),

    ("2023-03-20 18:25", "Outono"),
    ("2023-06-21 11:58", "Inverno"),
    ("2023-09-23 03:50", "Primavera"),
    ("2023-12-22 00:27", "Verão"),
]

TRANSICOES_ESTACOES = [
    (pd.Timestamp(data_hora, tz=FUSO_BRASIL), estacao)
    for data_hora, estacao in TRANSICOES_ESTACOES
]


def classificar_estacao(data_hora_utc):
    """
    Classifica uma data/hora UTC conforme a estação vigente
    no horário de Brasília.

    A regra usada é a última transição de estação anterior ou igual
    ao instante analisado.
    """
    data_hora = pd.Timestamp(data_hora_utc)

    if data_hora.tzinfo is None:
        data_hora = data_hora.tz_localize("UTC")

    data_hora_brasil = data_hora.tz_convert(FUSO_BRASIL)

    estacao_atual = None

    for data_transicao, estacao in TRANSICOES_ESTACOES:
        if data_hora_brasil >= data_transicao:
            estacao_atual = estacao
        else:
            break

    return estacao_atual


def classificar_dados_por_estacao(df_dados):
    """
    Adiciona as colunas de data/hora local, ano de análise
    e estação do ano ao conjunto de dados.
    """
    df = df_dados.copy()

    df["data_hora_brasil"] = (
        df["din_referenciautc"]
        .dt.tz_convert(FUSO_BRASIL)
    )

    # O ano da análise vem da data de referência do dado.
    # Isso evita deslocar registros de 31/12 para o ano seguinte
    # por causa do horário UTC.
    df["ano"] = df["dat_referencia"].dt.year

    df["estacao"] = df["din_referenciautc"].apply(classificar_estacao)

    registros_sem_estacao = df["estacao"].isna().sum()

    if registros_sem_estacao > 0:
        logger.warning(
            f"Foram encontrados {registros_sem_estacao} registros sem estação."
        )

    logger.info("Dados classificados por ano e estação.")

    return df
# ------------------------------------------------------------
# Funções de cálculo e organização das tabelas
# ------------------------------------------------------------

def calcular_media_por_estacao(df_classificado):
    """
    Calcula a média de carga global por ano, estação e subsistema.
    """
    media = (
        df_classificado
        .groupby(["ano", "estacao", "cod_areacarga"], as_index=False)
        .agg(
            media_carga_global_mwmed=("val_cargaglobal", "mean"),
            quantidade_registros=("val_cargaglobal", "count"),
        )
    )

    media["media_carga_global_mwmed"] = (
        media["media_carga_global_mwmed"]
        .round(2)
    )

    logger.info("Média por ano, estação e subsistema calculada.")

    return media


def criar_tabela_comparativa(media):
    """
    Cria tabela comparativa com uma coluna para cada subsistema.
    """
    tabela = media.pivot_table(
        index=["ano", "estacao"],
        columns="cod_areacarga",
        values="media_carga_global_mwmed"
    ).reset_index()

    tabela.columns.name = None

    tabela["ordem_estacao"] = tabela["estacao"].map(
        {estacao: i for i, estacao in enumerate(ORDEM_ESTACOES)}
    )

    tabela = (
        tabela
        .sort_values(["ano", "ordem_estacao"])
        .drop(columns="ordem_estacao")
        .reset_index(drop=True)
    )

    logger.info("Tabela comparativa criada.")

    return tabela


def calcular_crescimento_anual(media):
    """
    Calcula o delta anual para cada combinação de estação e subsistema.
    """
    crescimento = media.copy()

    crescimento = crescimento.sort_values(
        ["cod_areacarga", "estacao", "ano"]
    )

    crescimento["media_ano_anterior_mwmed"] = (
        crescimento
        .groupby(["cod_areacarga", "estacao"])["media_carga_global_mwmed"]
        .shift(1)
    )

    crescimento["delta_mwmed"] = (
        crescimento["media_carga_global_mwmed"]
        - crescimento["media_ano_anterior_mwmed"]
    )

    crescimento["delta_percentual"] = (
        crescimento["delta_mwmed"]
        / crescimento["media_ano_anterior_mwmed"]
        * 100
    )

    crescimento["houve_crescimento"] = crescimento["delta_mwmed"].apply(
        lambda valor: (
            "Sim"
            if pd.notna(valor) and valor > 0
            else ("Não" if pd.notna(valor) else "-")
        )
    )

    crescimento["delta_mwmed"] = crescimento["delta_mwmed"].round(2)
    crescimento["delta_percentual"] = crescimento["delta_percentual"].round(2)

    crescimento = crescimento[
        [
            "ano",
            "estacao",
            "cod_areacarga",
            "media_carga_global_mwmed",
            "media_ano_anterior_mwmed",
            "delta_mwmed",
            "delta_percentual",
            "houve_crescimento",
        ]
    ].copy()

    crescimento["ordem_estacao"] = crescimento["estacao"].map(
        {estacao: i for i, estacao in enumerate(ORDEM_ESTACOES)}
    )

    crescimento["ordem_subsistema"] = crescimento["cod_areacarga"].map(
        {subsistema: i for i, subsistema in enumerate(ORDEM_SUBSISTEMAS)}
    )

    crescimento = (
        crescimento
        .sort_values(["ano", "ordem_estacao", "ordem_subsistema"])
        .drop(columns=["ordem_estacao", "ordem_subsistema"])
        .reset_index(drop=True)
    )

    logger.info("Crescimento anual calculado.")

    return crescimento


def identificar_maior_menor_consumo(media):
    """
    Identifica as combinações com maior e menor consumo médio.
    """
    maior = media.loc[
        media["media_carga_global_mwmed"].idxmax()
    ]

    menor = media.loc[
        media["media_carga_global_mwmed"].idxmin()
    ]

    tabela_extremos = pd.DataFrame([
        {
            "tipo": "Maior consumo médio",
            "ano": maior["ano"],
            "estacao": maior["estacao"],
            "cod_areacarga": maior["cod_areacarga"],
            "media_carga_global_mwmed": maior["media_carga_global_mwmed"],
            "quantidade_registros": maior["quantidade_registros"],
        },
        {
            "tipo": "Menor consumo médio",
            "ano": menor["ano"],
            "estacao": menor["estacao"],
            "cod_areacarga": menor["cod_areacarga"],
            "media_carga_global_mwmed": menor["media_carga_global_mwmed"],
            "quantidade_registros": menor["quantidade_registros"],
        },
    ])

    logger.info("Maior e menor consumo médio identificados.")

    return tabela_extremos


def criar_resumo_ano_estacao(df_classificado):
    """
    Cria uma tabela de conferência com a quantidade de registros
    por ano e estação.
    """
    resumo = (
        df_classificado
        .groupby(["ano", "estacao"])
        .size()
        .reset_index(name="quantidade_registros")
    )

    resumo["ordem_estacao"] = resumo["estacao"].map(
        {estacao: i for i, estacao in enumerate(ORDEM_ESTACOES)}
    )

    resumo = (
        resumo
        .sort_values(["ano", "ordem_estacao"])
        .drop(columns="ordem_estacao")
        .reset_index(drop=True)
    )

    logger.info("Resumo por ano e estação criado.")

    return resumo
# ------------------------------------------------------------
# Funções de geração e formatação do Excel
# ------------------------------------------------------------

def preparar_dados_para_excel(df_classificado):
    """
    Cria uma cópia dos dados tratados compatível com Excel.

    O Excel não aceita colunas datetime com timezone.
    Por isso, as colunas de data/hora são convertidas para datetime simples.
    """
    df_excel = df_classificado.copy()

    df_excel["din_referenciautc"] = (
        df_excel["din_referenciautc"]
        .dt.tz_localize(None)
    )

    df_excel["data_hora_brasil"] = (
        df_excel["data_hora_brasil"]
        .dt.tz_localize(None)
    )

    return df_excel


def gerar_excel(
    df_classificado,
    media,
    tabela_comparativa,
    crescimento,
    tabela_extremos,
    resumo_ano_estacao
):
    """
    Gera o arquivo Excel com todas as tabelas da análise.
    """
    df_excel = preparar_dados_para_excel(df_classificado)

    with pd.ExcelWriter(CAMINHO_EXCEL, engine="openpyxl") as writer:
        df_excel.to_excel(
            writer,
            sheet_name="dados_tratados",
            index=False
        )

        media.to_excel(
            writer,
            sheet_name="media_por_estacao",
            index=False
        )

        tabela_comparativa.to_excel(
            writer,
            sheet_name="tabela_comparativa",
            index=False
        )

        crescimento.to_excel(
            writer,
            sheet_name="crescimento_anual",
            index=False
        )

        tabela_extremos.to_excel(
            writer,
            sheet_name="maior_menor_consumo",
            index=False
        )

        resumo_ano_estacao.to_excel(
            writer,
            sheet_name="resumo_ano_estacao",
            index=False
        )

    formatar_excel(CAMINHO_EXCEL)

    logger.info(f"Arquivo Excel gerado: {CAMINHO_EXCEL}")


def formatar_excel(caminho_excel):
    """
    Aplica formatação básica no Excel gerado.

    A formatação melhora a leitura das abas e evita que colunas de data
    apareçam como ####### no Excel.
    """
    wb = load_workbook(caminho_excel)

    fill_cabecalho = PatternFill("solid", fgColor="1F4E78")
    fonte_cabecalho = Font(color="FFFFFF", bold=True)

    borda_cabecalho = Border(
        left=Side(style="thin", color="D9E2F3"),
        right=Side(style="thin", color="D9E2F3"),
        top=Side(style="thin", color="D9E2F3"),
        bottom=Side(style="thin", color="D9E2F3"),
    )

    formatos_numericos = {
        "val_cargaglobal": "#,##0.00",
        "media_carga_global_mwmed": "#,##0.00",
        "media_ano_anterior_mwmed": "#,##0.00",
        "delta_mwmed": "#,##0.00",
        "delta_percentual": "#,##0.00",
    }

    formatos_data = {
        "dat_referencia": "dd/mm/yyyy",
        "din_referenciautc": "dd/mm/yyyy hh:mm",
        "data_hora_brasil": "dd/mm/yyyy hh:mm",
    }

    larguras_minimas = {
        "cod_areacarga": 16,
        "dat_referencia": 16,
        "din_referenciautc": 22,
        "val_cargaglobal": 18,
        "data_hora_brasil": 22,
        "ano": 10,
        "estacao": 16,
        "media_carga_global_mwmed": 26,
        "media_ano_anterior_mwmed": 28,
        "delta_mwmed": 18,
        "delta_percentual": 18,
        "houve_crescimento": 20,
        "quantidade_registros": 22,
        "tipo": 24,
    }

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for cell in ws[1]:
            cell.fill = fill_cabecalho
            cell.font = fonte_cabecalho
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )
            cell.border = borda_cabecalho

        for coluna in ws.iter_cols():
            cabecalho = coluna[0].value
            letra_coluna = get_column_letter(coluna[0].column)

            largura = larguras_minimas.get(cabecalho, 14)

            # Ajuste simples de largura com base no cabeçalho.
            largura = max(largura, len(str(cabecalho)) + 2)
            ws.column_dimensions[letra_coluna].width = largura

            if cabecalho in formatos_data:
                for cell in coluna[1:]:
                    cell.number_format = formatos_data[cabecalho]

            elif cabecalho in formatos_numericos:
                for cell in coluna[1:]:
                    cell.number_format = formatos_numericos[cabecalho]

    wb.save(caminho_excel)
    # ------------------------------------------------------------
# Funções de geração dos gráficos
# ------------------------------------------------------------

def gerar_graficos_comparativos(media):
    """
    Gera um gráfico comparativo anual para cada subsistema.

    Cada gráfico mostra a média da carga global por estação,
    comparando os anos de 2021, 2022 e 2023.
    """
    for subsistema in ORDEM_SUBSISTEMAS:
        dados_plot = media[
            media["cod_areacarga"] == subsistema
        ].copy()

        dados_plot["ordem_estacao"] = dados_plot["estacao"].map(
            {estacao: i for i, estacao in enumerate(ORDEM_ESTACOES)}
        )

        dados_plot = dados_plot.sort_values(["ordem_estacao", "ano"])

        tabela_plot = dados_plot.pivot_table(
            index="estacao",
            columns="ano",
            values="media_carga_global_mwmed"
        )

        tabela_plot = tabela_plot.reindex(ORDEM_ESTACOES)

        fig, ax = plt.subplots(figsize=(11, 7), facecolor="#f8f9fa")
        ax.set_facecolor("#f8f9fa")

        tabela_plot.plot(
            kind="bar",
            ax=ax,
            width=0.78,
            edgecolor="white",
            linewidth=1.0
        )

        ax.set_title(
            f"Carga global média por estação — Subsistema {subsistema}",
            fontsize=15,
            fontweight="bold",
            pad=14
        )

        ax.set_xlabel("Estação do ano", fontsize=12)
        ax.set_ylabel("Carga global média [MWmed]", fontsize=12)

        ax.grid(axis="y", linestyle=":", alpha=0.45)
        ax.set_axisbelow(True)

        ax.tick_params(axis="x", rotation=0, labelsize=11)
        ax.tick_params(axis="y", labelsize=10)

        ax.legend(
            title="Ano",
            fontsize=10,
            title_fontsize=10,
            frameon=True,
            facecolor="white",
            edgecolor="#adb5bd"
        )

        for container in ax.containers:
            ax.bar_label(
                container,
                fmt="%.0f",
                fontsize=10,
                padding=4
            )

        nota = (
            "Nota: médias calculadas a partir da carga global verificada "
            "(val_cargaglobal), em intervalos semi-horários."
        )

        fig.text(
            0.08,
            0.02,
            nota,
            fontsize=9,
            color="#343a40",
            ha="left",
            va="bottom",
            bbox=dict(
                boxstyle="round,pad=0.45",
                fc="white",
                ec="#adb5bd",
                alpha=0.96
            )
        )

        plt.tight_layout(rect=[0, 0.08, 1, 1])

        caminho_grafico = PASTA_OUTPUT / f"grafico_comparativo_{subsistema}.png"
        plt.savefig(caminho_grafico, dpi=300)
        plt.close()

        logger.info(f"Gráfico comparativo gerado: {caminho_grafico}")


def gerar_grafico_delta(crescimento):
    """
    Gera o gráfico de delta anual em formato de matriz.

    Esse formato é mais legível que um gráfico de barras para muitas
    combinações de estação e subsistema.
    """
    dados_delta = crescimento[
        crescimento["ano"].isin([2022, 2023])
    ].copy()

    dados_delta["comparacao"] = (
        dados_delta["ano"].astype(str)
        + " vs "
        + (dados_delta["ano"] - 1).astype(str)
    )

    dados_delta["linha"] = (
        dados_delta["estacao"]
        + " | "
        + dados_delta["cod_areacarga"]
    )

    ordem_linhas = []

    for estacao in ORDEM_ESTACOES:
        for subsistema in ORDEM_SUBSISTEMAS:
            ordem_linhas.append(f"{estacao} | {subsistema}")

    tabela_delta = dados_delta.pivot_table(
        index="linha",
        columns="comparacao",
        values="delta_mwmed"
    )

    tabela_delta = tabela_delta.reindex(ordem_linhas)
    tabela_delta = tabela_delta[["2022 vs 2021", "2023 vs 2022"]]

    valores = tabela_delta.values
    limite = np.nanmax(np.abs(valores))

    fig, ax = plt.subplots(figsize=(9.5, 9), facecolor="#f8f9fa")
    ax.set_facecolor("#f8f9fa")

    norma = mcolors.TwoSlopeNorm(
        vmin=-limite,
        vcenter=0,
        vmax=limite
    )

    imagem = ax.imshow(
        valores,
        cmap="RdYlGn",
        norm=norma,
        aspect="auto"
    )

    ax.set_xticks(np.arange(tabela_delta.shape[1]))
    ax.set_xticklabels(tabela_delta.columns, fontsize=11)

    ax.set_yticks(np.arange(tabela_delta.shape[0]))
    ax.set_yticklabels(tabela_delta.index, fontsize=10)

    for i in range(tabela_delta.shape[0]):
        for j in range(tabela_delta.shape[1]):
            valor = valores[i, j]

            if pd.notna(valor):
                ax.text(
                    j,
                    i,
                    f"{valor:,.0f}".replace(",", "."),
                    ha="center",
                    va="center",
                    fontsize=10,
                    fontweight="bold",
                    color="#212529"
                )

    ax.set_xticks(np.arange(-0.5, tabela_delta.shape[1], 1), minor=True)
    ax.set_yticks(np.arange(-0.5, tabela_delta.shape[0], 1), minor=True)
    ax.grid(which="minor", color="white", linestyle="-", linewidth=2)
    ax.tick_params(which="minor", bottom=False, left=False)

    ax.set_title(
        "Delta anual da carga global média por estação e subsistema",
        fontsize=15,
        fontweight="bold",
        pad=16
    )

    ax.set_xlabel("Comparação anual", fontsize=12)
    ax.set_ylabel("Estação e subsistema", fontsize=12)

    cbar = plt.colorbar(imagem, ax=ax, fraction=0.046, pad=0.03)
    cbar.set_label("Delta da carga global média [MWmed]", fontsize=10)

    nota = (
        "Nota: o delta compara a média da mesma estação e do mesmo subsistema "
        "em relação ao ano anterior. Valores positivos indicam crescimento; "
        "valores negativos indicam redução."
    )

    fig.text(
        0.08,
        0.02,
        nota,
        fontsize=9,
        color="#343a40",
        ha="left",
        va="bottom",
        bbox=dict(
            boxstyle="round,pad=0.45",
            fc="white",
            ec="#adb5bd",
            alpha=0.96
        )
    )

    plt.tight_layout(rect=[0, 0.08, 1, 1])

    caminho_grafico = PASTA_OUTPUT / "grafico_delta_anual.png"
    plt.savefig(caminho_grafico, dpi=300)
    plt.close()

    logger.info(f"Gráfico de delta anual gerado: {caminho_grafico}")


def gerar_graficos(media, crescimento):
    """
    Gera todos os gráficos da análise.
    """
    gerar_graficos_comparativos(media)
    gerar_grafico_delta(crescimento)

    logger.info("Todos os gráficos foram gerados.")
    # ------------------------------------------------------------
# Execução principal
# ------------------------------------------------------------

def main():
    """
    Executa a análise completa.
    """
    logger.info("Iniciando análise de carga verificada.")

    PASTA_OUTPUT.mkdir(exist_ok=True)

    logger.info(f"Período analisado: {DATA_INICIO_ANALISE} até {DATA_FIM_ANALISE}")
    logger.info(f"Subsistemas analisados: {', '.join(SUBSISTEMAS)}")

    df_dados = buscar_dados_completos()

    df_classificado = classificar_dados_por_estacao(df_dados)

    media = calcular_media_por_estacao(df_classificado)

    tabela_comparativa = criar_tabela_comparativa(media)

    crescimento = calcular_crescimento_anual(media)

    tabela_extremos = identificar_maior_menor_consumo(media)

    resumo_ano_estacao = criar_resumo_ano_estacao(df_classificado)

    gerar_excel(
        df_classificado=df_classificado,
        media=media,
        tabela_comparativa=tabela_comparativa,
        crescimento=crescimento,
        tabela_extremos=tabela_extremos,
        resumo_ano_estacao=resumo_ano_estacao
    )

    gerar_graficos(
        media=media,
        crescimento=crescimento
    )

    logger.info("Análise finalizada com sucesso.")

    print("\nAnálise finalizada com sucesso.")
    print(f"Excel gerado em: {CAMINHO_EXCEL.resolve()}")
    print(f"Arquivos de saída na pasta: {PASTA_OUTPUT.resolve()}")
    print(f"Log salvo em: {CAMINHO_LOG.resolve()}")


if __name__ == "__main__":
    main()