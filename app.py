
import streamlit as st
import pandas as pd
import plotly.express as px
from pathlib import Path
from datetime import date
from io import BytesIO
from threading import Lock
from openpyxl import Workbook, load_workbook

# CONFIGURAÇÃO
st.set_page_config(
    page_title="Dashboard Esportivo",
    page_icon="🏆",
    layout="wide"
)

PASTA_DADOS = Path(__file__).resolve().parent / "dados"
ARQUIVO = PASTA_DADOS / "apostas_novembro.xlsx"

PASTA_DADOS.mkdir(exist_ok=True)

COLUNAS = [
    "Data", "Esporte", "Competicao",
    "Evento", "Jogador", "Mercado", "Linha",
    "Odd", "Unidade", "Resultado"
]

@st.cache_resource
def trava_planilha():
    return Lock()


def carregar_dados():
    if not ARQUIVO.exists():
        return pd.DataFrame(columns=COLUNAS)
    return pd.read_excel(ARQUIVO).reindex(columns=COLUNAS)


def salvar_registro(registro, versao=None, mudancas=None):
    with trava_planilha():
        atual = ARQUIVO.read_bytes() if ARQUIVO.exists() else None
        if mudancas is not None and atual != versao:
            raise ValueError("A planilha mudou. Reabra o registro antes de salvar.")
        livro = load_workbook(BytesIO(atual)) if atual else Workbook()
        aba = livro.worksheets[0]
        if not atual:
            aba.title = "Registros"
        cabecalhos = {celula.value: celula.column for celula in aba[1] if celula.value}
        for campo in COLUNAS:
            if campo not in cabecalhos:
                coluna = max(cabecalhos.values(), default=0) + 1
                aba.cell(1, coluna, campo)
                cabecalhos[campo] = coluna
        for linha, campos in (mudancas or {aba.max_row + 1: registro}).items():
            for campo, valor in campos.items():
                celula = aba.cell(linha, cabecalhos[campo])
                celula.value = None if pd.isna(valor) else valor
                if isinstance(valor, str):
                    celula.data_type = "s"
        temporario = ARQUIVO.with_suffix(".tmp.xlsx")
        livro.save(temporario)
        temporario.replace(ARQUIVO)


df = carregar_dados()

# MENU LATERAL
st.sidebar.title("DASHBOARD ESPORTIVO")
st.sidebar.caption("NOVEMBRO")

pagina = st.sidebar.radio(
    "NAVEGAÇÃO",
    ["Geral", "Futebol", "NBA", "Histórico"]
)

# DASHBOARD PRINCIPAL
def mostrar_dashboard(df, titulo, colorir_saldo=False):
    st.title(titulo)
    st.caption("Acompanhamento esportivo | Novembro 2026")

    dias = pd.date_range("2026-11-01", "2026-11-30")
    datas = pd.to_datetime(df["Data"], errors="coerce", format="mixed", dayfirst=True).dt.normalize()
    unidades = pd.to_numeric(df["Unidade"], errors="coerce")
    odds = pd.to_numeric(df["Odd"], errors="coerce")
    acertou = df["Resultado"].eq("Acertou")
    errou = df["Resultado"].eq("Errou")
    incompletos = (acertou | errou) & (unidades.isna() | (acertou & ~odds.ge(1)))
    lucro = pd.Series(0.0, index=df.index)
    lucro.loc[acertou] = unidades * (odds - 1)
    lucro.loc[errou] = -unidades
    diario = lucro.groupby(datas).sum().reindex(dias, fill_value=0)
    faltantes = datas[incompletos].dropna()
    diario.loc[diario.index.isin(faltantes)] = float("nan")

    st.metric("Saldo dos dias com cálculo completo", f"{diario.sum():+.2f} u")
    if faltantes.isin(dias).any():
        st.warning("Dias com resultado sem dados para calcular o lucro ficam sem barra. Complete os dados no Histórico.")
    grafico = pd.DataFrame({"Dia": dias.strftime("%d/%m/%Y"), "Lucro (u)": diario.values})
    fig = px.bar(grafico, x="Dia", y="Lucro (u)", text_auto=".2f", title="Lucro líquido por dia")
    if colorir_saldo:
        cores = [
            "#22c55e" if valor > 0 else "#ef4444" if valor < 0 else "#94a3b8"
            for valor in diario
        ]
        fig.update_traces(marker_color=cores)
    fig.update_xaxes(type="category", tickangle=-45)
    st.plotly_chart(fig, use_container_width=True)

# CADASTRO DE FUTEBOL E NBA
def mostrar_cadastro(esporte):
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

    with st.form(f"formulario_registro_{esporte}"):

        col1, col2 = st.columns(2)

        with col1:

            data = st.date_input(
                "Data",
                value=date(2026, 11, 2),
                min_value=date(2026, 11, 1),
                max_value=date(2026, 11, 30)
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
            use_container_width=True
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
                except OSError as erro:
                    st.error(f"Não foi possível salvar a planilha. {erro}")
                else:
                    st.session_state["registro_salvo"] = esporte
                    st.rerun()

    if st.session_state.get("registro_salvo") == esporte:
        del st.session_state["registro_salvo"]
        st.success("Registro salvo com sucesso!")

if pagina == "Geral":
    mostrar_dashboard(df, "Dashboard Geral", colorir_saldo=True)
    futebol, nba = st.tabs(["Cadastrar Futebol", "Cadastrar NBA"])
    with futebol:
        mostrar_cadastro("Futebol")
    with nba:
        mostrar_cadastro("NBA")
elif pagina in ["Futebol", "NBA"]:
    mostrar_dashboard(df[df["Esporte"] == pagina], f"Dashboard - {pagina}", colorir_saldo=True)
    mostrar_cadastro(pagina)

# HISTÓRICO
elif pagina == "Histórico":

    st.title("Histórico de registros")

    if not df.empty:

        filtro = st.selectbox(
            "Filtrar modalidade",
            ["Todos", "Futebol", "NBA"]
        )

        versao = ARQUIVO.read_bytes()
        visualizacao = pd.read_excel(BytesIO(versao)).reindex(columns=COLUNAS)
        if filtro != "Todos":
            visualizacao = visualizacao[visualizacao["Esporte"] == filtro]
        visualizacao["Data"] = pd.to_datetime(visualizacao["Data"], errors="coerce", format="mixed", dayfirst=True)
        dia = st.date_input("Filtrar por dia", value=None, format="DD/MM/YYYY")
        if dia is not None:
            visualizacao = visualizacao[visualizacao["Data"].dt.date == dia]
        if visualizacao.empty:
            st.info("Nenhum registro para os filtros selecionados.")
        with st.form("editar_historico"):
            editado = st.data_editor(
                visualizacao,
                key=f"historico-{filtro}-{dia}-{hash(versao)}",
                hide_index=True,
                column_config={
                    "Data": st.column_config.DateColumn(format="DD/MM/YYYY", required=True),
                    "Esporte": st.column_config.SelectboxColumn(options=["Futebol", "NBA"]),
                    "Resultado": st.column_config.SelectboxColumn(options=["Pendente", "Acertou", "Errou", "Anulado"]),
                    "Odd": st.column_config.NumberColumn("Odd decimal", min_value=1.0, format="%.2f"),
                    "Unidade": st.column_config.NumberColumn(min_value=0.0),
                },
            )
            if st.form_submit_button("Salvar alterações"):
                alteracoes = ~(editado.eq(visualizacao) | (editado.isna() & visualizacao.isna()))
                mudancas = {
                    int(indice) + 2: editado.loc[indice, campos].to_dict()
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
            st.success("Alterações salvas na planilha.")

        st.caption(
            f"Total de registros: {len(visualizacao)}"
        )

        if st.button("Exportar Excel"):
            st.download_button(
                "Baixar planilha",
                data=ARQUIVO.read_bytes(),
                file_name="apostas_novembro.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    else:
        st.info("O histórico ainda está vazio.")
