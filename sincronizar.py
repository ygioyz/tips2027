from datetime import date
from io import BytesIO
from pathlib import Path
import tomllib
from uuid import uuid4

import pandas as pd
import requests
from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parent
ARQUIVO = RAIZ / "dados" / "apostas_2027.xlsx"
SEGREDOS = RAIZ / ".streamlit" / "secrets.toml"
COLUNAS = [
    "Data", "Esporte", "Competicao", "Evento", "Jogador", "Mercado",
    "Linha", "Odd", "Unidade", "Resultado"
]


def configurar():
    with SEGREDOS.open("rb") as arquivo:
        config = tomllib.load(arquivo)["supabase"]
    url = config["url"].rstrip("/")
    if not url.startswith("https://") or not url.endswith(".supabase.co") or "/" in url[8:]:
        raise ValueError("Endereço do Supabase inválido.")
    if not config["chave"].startswith("sb_secret_") or not config["senha_dashboard"]:
        raise ValueError("Configure a chave e a senha do dashboard.")
    return config


def requisicao(config, rota, dados, preferencia=""):
    try:
        resposta = requests.post(
            config["url"].rstrip("/") + "/rest/v1/" + rota,
            headers={"apikey": config["chave"], "Prefer": preferencia},
            json=dados, timeout=(5, 20), allow_redirects=False,
        )
        if resposta.status_code == 400 and resposta.json().get("code") == "40001":
            raise ValueError("O histórico mudou. Atualize a página antes de editar.")
        if not resposta.ok or resposta.is_redirect:
            raise OSError(f"Supabase retornou HTTP {resposta.status_code}.")
        return resposta.json()
    except (requests.RequestException, requests.exceptions.JSONDecodeError) as erro:
        raise OSError("Sem confirmação do Supabase. Confira o Histórico antes de repetir.") from erro


def ler(config):
    linhas = requisicao(config, "rpc/ler_apostas", {})
    if not isinstance(linhas, list):
        raise ValueError("Resposta inválida do banco.")
    registros = {}
    for linha in linhas:
        dados = linha["dados"]
        if set(dados) != set(COLUNAS) or linha["id"] in registros:
            raise ValueError("Registro inválido no banco.")
        date.fromisoformat(dados["Data"])
        registros[linha["id"]] = dados
    return registros


def serializar(campos):
    dados = {}
    for nome, valor in campos.items():
        if pd.isna(valor) or valor == "":
            dados[nome] = None
        elif isinstance(valor, date):
            dados[nome] = valor.isoformat()[:10]
        elif hasattr(valor, "item"):
            dados[nome] = valor.item()
        else:
            dados[nome] = valor
    return dados


def inserir(config, registro, envio):
    resposta = requisicao(
        config, "apostas?on_conflict=envio&select=envio",
        {"envio": envio, "dados": serializar(registro)},
        "resolution=ignore-duplicates,return=representation",
    )
    if resposta != [{"envio": envio}]:
        raise ValueError("Confira o Histórico. Este envio pode já ter sido gravado.")


def editar(config, versao, mudancas):
    alteracoes = [
        {"id": indice, "anteriores": versao[indice], "novos": serializar(campos)}
        for indice, campos in mudancas.items()
    ]
    if requisicao(config, "rpc/editar_apostas", {"alteracoes": alteracoes}) != len(alteracoes):
        raise ValueError("Não foi possível confirmar as alterações.")


def sincronizar(config, destino=ARQUIVO):
    registros = ler(config)
    original = destino.read_bytes()
    livro = load_workbook(BytesIO(original))
    aba = livro["Registros"]
    colunas = {celula.value: celula.column for celula in aba[1] if celula.value}
    if set(colunas) != set(COLUNAS):
        raise ValueError("Cabeçalho da planilha incompatível.")
    ocupadas = [linha for linha in aba.iter_rows(min_row=2) if any(c.value is not None for c in linha)]
    if len(ocupadas) > len(registros):
        raise ValueError("O banco tem menos registros que o Excel. Sincronização interrompida.")
    alterado = False
    for numero, dados in enumerate(registros.values(), 2):
        for campo, valor in dados.items():
            celula = aba.cell(numero, colunas[campo])
            if campo == "Data":
                valor = date.fromisoformat(valor)
                if isinstance(celula.value, date) and celula.value.isoformat()[:10] == valor.isoformat():
                    continue
            if celula.value == valor or (valor == "" and celula.value is None):
                continue
            celula.value = valor
            if campo in ("Linha", "Odd", "Unidade"):
                celula.number_format = "0.00"
            if isinstance(valor, str):
                celula.data_type = "s"
            alterado = True
    if not alterado:
        return
    temporario = destino.with_name(f".{uuid4()}.xlsx")
    try:
        livro.save(temporario)
        if destino.read_bytes() != original:
            raise OSError("O Excel foi alterado durante a sincronização.")
        temporario.replace(destino)
    finally:
        temporario.unlink(missing_ok=True)


if __name__ == "__main__":
    sincronizar(configurar())

