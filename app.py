
import streamlit as st
import pandas as pd
import plotly.express as px
from hmac import compare_digest
from uuid import uuid4
import sys
import sincronizar
from calendar import monthrange
from datetime import date
from io import BytesIO
from threading import Lock
from openpyxl import load_workbook

# CONFIGURAÇÃO
st.set_page_config(
    page_title="Dashboard Esportivo",
    page_icon="🏆",
    layout="wide"
)

ARQUIVO = sincronizar.ARQUIVO
COLUNAS = sincronizar.COLUNAS

MESES = [
    "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
]


@st.cache_resource
def trava_planilha():
    return Lock()


def carregar_dados():
    if config:
        versao = sincronizar.ler(config)
        df = pd.DataFrame.from_dict(versao, orient="index", columns=COLUNAS)
    else:
        versao = ARQUIVO.read_bytes()
        df = pd.read_excel(BytesIO(versao)).reindex(columns=COLUNAS)
    df["Data"] = pd.to_datetime(df["Data"], errors="coerce", format="ISO8601" if config else "mixed", dayfirst=not config).dt.normalize()
    for campo in ("Linha", "Unidade", "Odd"):
        df[campo] = pd.to_numeric(df[campo], errors="coerce").astype(float)
    return df, versao


def salvar_registro(registro, versao=None, mudancas=None):
    if config:
        if mudancas is not None:
            sincronizar.editar(config, versao, mudancas)
        else:
            chave = "envio_" + registro["Esporte"]
            envio = st.session_state.setdefault(chave, str(uuid4()))
            sincronizar.inserir(config, registro, envio)
            del st.session_state[chave]
        return
    with trava_planilha():
        atual = ARQUIVO.read_bytes()
        if mudancas is not None and atual != versao:
            raise ValueError("A planilha mudou. Reabra o registro antes de salvar.")
        livro = load_workbook(BytesIO(atual))
        aba = livro.worksheets[0]
        cabecalhos = {celula.value: celula.column for celula in aba[1] if celula.value}
        for campo in COLUNAS:
            if campo not in cabecalhos:
                coluna = max(cabecalhos.values(), default=0) + 1
                aba.cell(1, coluna, campo)
                cabecalhos[campo] = coluna
        if mudancas is None:
            ultima = max((n for n, linha in enumerate(aba.values, 1)
                          if any(valor is not None for valor in linha)), default=1)
            mudancas = {ultima + 1: registro}
        for linha, campos in mudancas.items():
            for campo, valor in campos.items():
                celula = aba.cell(linha, cabecalhos[campo])
                celula.value = None if pd.isna(valor) else valor
                if campo in ("Linha", "Odd", "Unidade"):
                    celula.number_format = "0.00"
                if isinstance(valor, str):
                    celula.data_type = "s"
        temporario = ARQUIVO.with_suffix(".tmp.xlsx")
        livro.save(temporario)
        temporario.replace(ARQUIVO)


def calcular_saldo_diario(df, ano):
    dias = pd.date_range(date(ano, 1, 1), date(ano, 12, 31))
    unidades = pd.to_numeric(df["Unidade"], errors="coerce")
    odds = pd.to_numeric(df["Odd"], errors="coerce")
    acertou = df["Resultado"].eq("Acertou")
    errou = df["Resultado"].eq("Errou")
    incompletos = (acertou | errou) & (unidades.isna() | (acertou & ~odds.ge(1)))
    lucro = pd.Series(0.0, index=df.index)
    lucro.loc[acertou] = unidades * (odds - 1)
    lucro.loc[errou] = -unidades
    grupos = [df["Data"], df["Esporte"]]
    diario = lucro.groupby(grupos).sum().unstack(fill_value=0.0)
    diario = diario.reindex(index=dias, columns=["Futebol", "NBA"], fill_value=0.0)
    faltantes = incompletos.groupby(grupos).any().unstack(fill_value=False)
    faltantes = faltantes.reindex(index=dias, columns=diario.columns, fill_value=False)
    return diario.mask(faltantes)


def formatar_saldo(valor):
    valor = round(valor, 2)
    return f"{valor:+.2f} u" if valor else "0.00 u"


def mostrar_geral(diario, ano):
    st.title(f"Resultado de {ano}")
    saldos = diario.groupby(diario.index.month).sum()
    saldos.loc[13] = saldos.sum()
    saldos["Total"] = saldos["Futebol"] + saldos["NBA"]
    st.metric("Saldo anual", formatar_saldo(saldos.loc[13, "Total"]))

    parciais = diario.isna().any(axis=1).groupby(diario.index.month).any()
    if parciais.any():
        st.warning("Saldo parcial. Complete os dados no Histórico dos meses indicados com *.")
    meses = [nome + (" *" if parciais[mes] else "") for mes, nome in enumerate(MESES, 1)]
    tabela = saldos.map(formatar_saldo).rename_axis(columns=None)
    tabela.insert(0, "Mês", [*meses, "Total do ano"])
    st.table(tabela, hide_index=True)


def mostrar_dashboard(diario):
    dias = diario.index
    st.metric("Saldo do mês", formatar_saldo(diario.sum()))
    if diario.isna().any():
        st.warning("Saldo parcial. Complete os dados no Histórico para incluir os dias sem barra.")
    grafico = pd.DataFrame({"Dia": dias.strftime("%d/%m/%Y"), "Lucro (u)": diario.values})
    fig = px.bar(grafico, x="Dia", y="Lucro (u)", text_auto=".2f", title="Lucro líquido por dia")
    cores = [
        "#22c55e" if valor > 0 else "#ef4444" if valor < 0 else "#94a3b8"
        for valor in diario
    ]
    fig.update_traces(marker_color=cores)
    fig.update_xaxes(type="category", tickangle=-45)
    st.plotly_chart(fig, width="stretch")

# CADASTRO DE FUTEBOL E NBA
def mostrar_cadastro(esporte, inicio, fim):
    st.subheader(f"Cadastro - {esporte}")
    st.caption("Registre suas previsões e acompanhe os resultados.")

    if esporte == "Futebol":
        mercados = [
            "Chutes",
            "Chutes ao gol",
            "Passes",
            "Desarmes",
            "Faltas",
            "Defesas",
            "Dribles",
            "Multipla"
        ]
    else:
        mercados = [
            "Points",
            "Rebounds",
            "Assists",
            "Steals",
            "Blocks",
            "3-Pointers",
            "PRA",
            "3FGA",
            "2FGA",
            "FGA",
            "FTA",
            "2PT",
            "FP",
            "Handicap",
            "Multipla"    
        ]

    with st.form(f"formulario_registro_{esporte}_{inicio}"):

        col1, col2 = st.columns(2)

        with col1:

            data = st.date_input(
                "Data",
                value=min(max(date.today(), inicio), fim),
                min_value=inicio,
                max_value=fim,
                format="DD/MM/YYYY"
            )

            competicao = st.text_input("Campeonato / Liga") if esporte == "Futebol" else None
            evento = st.text_input("Partida")
            jogador = st.text_input("Jogador")

        with col2:

            mercado = st.selectbox("Mercado", mercados)

            linha = st.number_input(
                "Linha",
                min_value=0.0,
                step=0.5
            )

            odd = st.number_input("Odd decimal", min_value=1.0, value=None, step=0.01)
            unidade = st.number_input(
                "Unidade",
                min_value=0.0,
                step=1.0
            )

            resultado = st.selectbox(
                "Resultado",
                ["Pendente", "Acertou", "Errou", "Anulado"]
            )

        enviar = st.form_submit_button(
            "Salvar registro",
            width="stretch"
        )

        if enviar:

            if not jogador.strip() or not evento.strip():
                st.error("Preencha o jogador e a partida.")

            elif resultado == "Acertou" and odd is None:
                st.error("Informe a odd para calcular o lucro.")
            else:

                novo_registro = {
                    "Data": data,
                    "Esporte": esporte,
                    "Competicao": competicao,
                    "Evento": evento,
                    "Jogador": jogador,
                    "Mercado": mercado,
                    "Linha": linha,
                    "Odd": odd,
                    "Unidade": unidade,
                    "Resultado": resultado,
                }

                try:
                    salvar_registro(novo_registro)
                except (OSError, ValueError) as erro:
                    st.error(f"Não foi possível salvar a planilha. {erro}")
                else:
                    st.session_state["registro_salvo"] = esporte
                    st.rerun()

    if st.session_state.get("registro_salvo") == esporte:
        del st.session_state["registro_salvo"]
        st.success("Registro salvo com sucesso!")

def mostrar_historico(df, versao, inicio, fim):
    if not df.empty:

        filtro = st.selectbox(
            "Filtrar modalidade",
            ["Todos", "Futebol", "NBA"]
        )

        visualizacao = df if filtro == "Todos" else df[df["Esporte"] == filtro]
        dia = st.date_input(
            "Filtrar por dia", value=None, min_value=inicio, max_value=fim,
            format="DD/MM/YYYY", key=f"dia-{inicio}"
        )
        if dia is not None:
            visualizacao = visualizacao[visualizacao["Data"].dt.date == dia]
        if visualizacao.empty:
            st.info("Nenhum registro para os filtros selecionados.")
        with st.form(f"editar_historico_{inicio}"):
            editado = st.data_editor(
                visualizacao,
                key=f"historico-{inicio}-{filtro}-{dia}-{hash(str(versao))}",
                hide_index=True,
                column_config={
                    "Data": st.column_config.DateColumn(
                        format="DD/MM/YYYY", required=True,
                        min_value=date(inicio.year, 1, 1), max_value=date(inicio.year, 12, 31)
                    ),
                    "Esporte": st.column_config.SelectboxColumn(options=["Futebol", "NBA"]),
                    "Resultado": st.column_config.SelectboxColumn(options=["Pendente", "Acertou", "Errou", "Anulado"]),
                    "Odd": st.column_config.NumberColumn("Odd decimal", min_value=1.0, format="%.2f"),
                    "Unidade": st.column_config.NumberColumn(min_value=0.0),
                },
            )
            if st.form_submit_button("Salvar alterações"):
                alteracoes = ~(editado.eq(visualizacao) | (editado.isna() & visualizacao.isna()))
                mudancas = {
                    (int(indice) if config else int(indice) + 2): editado.loc[indice, campos].to_dict()
                    for indice, campos in alteracoes.iterrows() if campos.any()
                }
                try:
                    if mudancas:
                        salvar_registro(None, versao=versao, mudancas=mudancas)
                except (OSError, ValueError) as erro:
                    st.error(f"Não foi possível salvar. {erro}")
                else:
                    if mudancas:
                        st.session_state["historico_salvo"] = True
                        st.rerun()
        if st.session_state.pop("historico_salvo", False):
            st.success("Alterações salvas com sucesso.")

        st.caption(
            f"Total de registros: {len(visualizacao)}"
        )

        exportacao = BytesIO()
        df.to_excel(exportacao, index=False, sheet_name="Registros")
        st.download_button(
            "Baixar Excel do mês",
            data=exportacao.getvalue(),
            file_name=f"apostas_{inicio:%Y-%m}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.info("Ainda não há apostas neste mês.")


try:
    config = None
    if sincronizar.SEGREDOS.exists() or sys.platform != "win32":
        config = sincronizar.configurar()
        senha = st.session_state.get("senha_validada", st.session_state.get("senha", ""))
        if not compare_digest(senha.encode(), config["senha_dashboard"].encode()):
            st.title("Dashboard Esportivo")
            st.text_input("Senha do dashboard", type="password", key="senha")
            if senha:
                st.error("Senha incorreta.")
            st.stop()
        st.session_state["senha_validada"] = senha
    df, versao = carregar_dados()
except (OSError, ValueError, TypeError, KeyError) as erro:
    st.error("Não foi possível acessar os registros. Confira a conexão e a configuração do armazenamento.")
    st.stop()
st.sidebar.title("DASHBOARD ESPORTIVO")
st.sidebar.caption("Supabase" if config else "Excel local")
ano = st.sidebar.number_input("Ano", min_value=1900, max_value=9998, value=2027, step=1)
df = df[df["Data"].dt.year == ano]
diario = calcular_saldo_diario(df, ano)

abas = st.tabs(["Geral", *MESES], key="periodo", on_change="rerun")
if abas[0].open:
    with abas[0]:
        mostrar_geral(diario, ano)

for mes, aba in enumerate(abas[1:], 1):
    if not aba.open:
        continue
    with aba:
        inicio = date(ano, mes, 1)
        fim = date(ano, mes, monthrange(ano, mes)[1])
        registros = df[df["Data"].dt.month == mes]
        st.title(f"{MESES[mes - 1]} de {ano}")
        painel, futebol, nba, historico = st.tabs(["Painel", "Cadastrar Futebol", "Cadastrar NBA", "Histórico"])
        with painel:
            esporte = st.radio("Modalidade", ["Todos", "Futebol", "NBA"], horizontal=True)
            periodo = diario[diario.index.month == mes]
            saldo = periodo.sum(axis=1, min_count=1) if esporte == "Todos" else periodo[esporte]
            mostrar_dashboard(saldo)
        with futebol:
            mostrar_cadastro("Futebol", inicio, fim)
        with nba:
            mostrar_cadastro("NBA", inicio, fim)
        with historico:
            mostrar_historico(registros, versao, inicio, fim)


