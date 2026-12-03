"""
App de envio de comprovantes (metas, objetivos e afins).

Fluxo de um envio:
    1. O usuário preenche nome, descrição e categoria e escolhe o arquivo.
    2. O arquivo é salvo no SharePoint em:
           <PASTA_SHAREPOINT>/<AAAA-MM-DD>/<nome original do arquivo>
       Se já existir um arquivo com o mesmo nome na pasta do dia, ele é
       salvo como nome_1.ext, nome_2.ext, e assim por diante.
    3. Um registro é inserido em people_analytics.silver.vitru_comprovante_metrica
       (MotherDuck) com os links do arquivo.
    4. Se o insert falhar, o arquivo enviado é excluído do SharePoint
       (vai para a Lixeira do site).

Variáveis de ambiente:
    MOTHERDUCK_TOKEN  token de acesso ao MotherDuck
    SP_TOKEN_CACHE    cache de token MSAL lido pelo pacote sharepoint_tools
"""

import os
import tempfile
from datetime import datetime
from zoneinfo import ZoneInfo

import duckdb
import streamlit as st

from sharepoint_tools import (
    delete_from_sharepoint,
    ensure_folder_in_sharepoint,
    get_sharepoint_links,
    list_files_in_sharepoint,
    upload_to_sharepoint,
)

from dotenv import load_dotenv
# ============================== CONFIGURAÇÃO ==============================

load_dotenv()  # lê .env na raiz do projeto, se existir

# Pasta base no SharePoint onde ficam as pastas por data (relativa, sem
# https://, sem %20). PREENCHER, ex:
# "/sites/Gente.Cultura.BI/Shared Documents/00 - Comprovantes"
PASTA_SHAREPOINT = r"/sites/Gente.Cultura.BI/Shared Documents/Comprovantes de metas"
MD_DATABASE = "people_analytics"
MD_SCHEMA = "silver"
MD_TABELA = "vitru_comprovante_metrica"
MD_SEQUENCE = "seq_vitru_comprovante_metrica"

FUSO = ZoneInfo("America/Sao_Paulo")

# ==========================================================================

TABELA = f"{MD_SCHEMA}.{MD_TABELA}"

# O MotherDuck não aceita sequence com nome de database na definição da
# coluna, por isso a referência usa só schema.sequence.
DDL = [
    f"CREATE SCHEMA IF NOT EXISTS {MD_SCHEMA}",
    f"CREATE SEQUENCE IF NOT EXISTS {MD_SCHEMA}.{MD_SEQUENCE} START 1",
    f"""
    CREATE TABLE IF NOT EXISTS {TABELA} (
        CD_ARQUIVO        BIGINT PRIMARY KEY DEFAULT nextval('{MD_SCHEMA}.{MD_SEQUENCE}'),
        NM_ARQUIVO        VARCHAR   NOT NULL,
        DS_ARQUIVO        VARCHAR   NOT NULL,
        CATEGORIA_ARQUIVO VARCHAR,
        NM_ORIGINAL       VARCHAR   NOT NULL,
        NM_EXTENSAO       VARCHAR,
        DT_UPLOAD         TIMESTAMP NOT NULL,
        URL_DOWNLOAD      VARCHAR   NOT NULL,
        URL_CAMINHO       VARCHAR   NOT NULL
    )
    """,
]


class ErroEnvio(Exception):
    """Falha em alguma etapa do envio, com mensagem pronta para o usuário."""


# ------------------------------- Banco ------------------------------------


@st.cache_resource(show_spinner=False)
def obter_conexao() -> duckdb.DuckDBPyConnection:
    """Conecta ao MotherDuck (uma vez por processo) e garante que a tabela exista."""
    token = os.getenv("MOTHERDUCK_TOKEN")
    if not token:
        raise ErroEnvio("A variável de ambiente MOTHERDUCK_TOKEN não está definida.")

    con = duckdb.connect(f"md:{MD_DATABASE}", config={"motherduck_token": token})
    for comando in DDL:
        con.execute(comando)
    return con


def inserir_registro(con: duckdb.DuckDBPyConnection, registro: dict) -> int:
    """Insere um comprovante e devolve o CD_ARQUIVO gerado pela sequence."""
    colunas = list(registro)
    sql = (
        f"INSERT INTO {TABELA} ({', '.join(colunas)}) "
        f"VALUES ({', '.join('?' for _ in colunas)}) "
        f"RETURNING CD_ARQUIVO"
    )
    # Cada sessão do Streamlit roda numa thread; o cursor isola a consulta.
    cursor = con.cursor()
    try:
        return cursor.execute(sql, list(registro.values())).fetchone()[0]
    finally:
        cursor.close()


# ------------------------------ Arquivos ----------------------------------


def nome_disponivel(nome: str, existentes: list) -> str:
    """
    Devolve `nome` se ele não estiver em `existentes`; senão, o primeiro de
    nome_1.ext, nome_2.ext, ... que estiver livre. A comparação ignora
    maiúsculas/minúsculas, como o SharePoint.
    """
    ocupados = {n.lower() for n in existentes}
    if nome.lower() not in ocupados:
        return nome

    base, extensao = os.path.splitext(nome)
    i = 1
    while f"{base}_{i}{extensao}".lower() in ocupados:
        i += 1
    return f"{base}_{i}{extensao}"


def extrair_extensao(nome: str):
    """'Relatorio.PDF' -> 'pdf'. Arquivo sem extensão -> None."""
    extensao = os.path.splitext(nome)[1].lstrip(".").lower()
    return extensao or None


# ------------------------------- Envio ------------------------------------


def enviar_comprovante(arquivo, nm_arquivo: str, ds_arquivo: str, categoria) -> dict:
    agora = datetime.now(FUSO).replace(tzinfo=None, microsecond=0)

    with st.status("Enviando comprovante...", expanded=True) as status:
        # Conecta antes de mexer no SharePoint: se o banco estiver fora,
        # nada é enviado.
        st.write("Conectando ao banco de dados...")
        try:
            con = obter_conexao()
        except Exception as erro:
            status.update(label="Falha no envio", state="error")
            raise ErroEnvio(f"Não foi possível conectar ao banco de dados: {erro}") from erro

        st.write("Preparando a pasta do dia no SharePoint...")
        try:
            pasta_dia = ensure_folder_in_sharepoint(PASTA_SHAREPOINT, agora.strftime("%Y-%m-%d"))
            nome_final = nome_disponivel(arquivo.name, list_files_in_sharepoint(pasta_dia))
        except Exception as erro:
            status.update(label="Falha no envio", state="error")
            raise ErroEnvio(f"Não foi possível acessar a pasta no SharePoint: {erro}") from erro

        st.write(f"Enviando **{nome_final}** para o SharePoint...")
        try:
            with tempfile.TemporaryDirectory() as pasta_tmp:
                caminho_local = os.path.join(pasta_tmp, "upload.tmp")
                with open(caminho_local, "wb") as f:
                    f.write(arquivo.getbuffer())
                upload_to_sharepoint(caminho_local, pasta_dia, new_name=nome_final)
        except Exception as erro:
            status.update(label="Falha no envio", state="error")
            raise ErroEnvio(f"Não foi possível enviar o arquivo ao SharePoint: {erro}") from erro

        caminho_sharepoint = f"{pasta_dia}/{nome_final}"
        links = get_sharepoint_links(caminho_sharepoint)

        st.write("Registrando no banco de dados...")
        try:
            cd_arquivo = inserir_registro(
                con,
                {
                    "NM_ARQUIVO": nm_arquivo,
                    "DS_ARQUIVO": ds_arquivo,
                    "CATEGORIA_ARQUIVO": categoria,
                    "NM_ORIGINAL": arquivo.name,
                    "NM_EXTENSAO": extrair_extensao(arquivo.name),
                    "DT_UPLOAD": agora,
                    "URL_DOWNLOAD": links["url_download"],
                    "URL_CAMINHO": links["url_visualizacao"],
                },
            )
        except Exception as erro_insert:
            st.write("O registro falhou. Removendo o arquivo do SharePoint...")
            status.update(label="Falha no envio", state="error")
            try:
                delete_from_sharepoint(caminho_sharepoint)
            except Exception as erro_exclusao:
                raise ErroEnvio(
                    f"O registro no banco falhou ({erro_insert}) e a exclusão do arquivo "
                    f"no SharePoint também falhou ({erro_exclusao}). "
                    f"Remova manualmente: {caminho_sharepoint}"
                ) from erro_insert
            raise ErroEnvio(
                f"O registro no banco falhou ({erro_insert}). O arquivo foi removido do "
                "SharePoint (Lixeira do site). Tente enviar novamente."
            ) from erro_insert

        status.update(label="Comprovante enviado", state="complete", expanded=False)

    return {
        "cd_arquivo": cd_arquivo,
        "nome_original": arquivo.name,
        "nome_final": nome_final,
        "url_download": links["url_download"],
        "url_caminho": links["url_visualizacao"],
    }


# --------------------------------- Tela -----------------------------------

st.set_page_config(page_title="Envio de comprovantes", page_icon=":material/upload_file:")

st.title("Envio de comprovantes")

if not PASTA_SHAREPOINT.strip():
    st.error("A pasta do SharePoint não foi configurada (PASTA_SHAREPOINT no app.py).")
    st.stop()

resultado = st.session_state.pop("resultado", None)
if resultado:
    st.success(f"Comprovante enviado. Código: **{resultado['cd_arquivo']}**")
    if resultado["nome_final"] != resultado["nome_original"]:
        st.info(
            f"Já existia um arquivo chamado {resultado['nome_original']} na pasta do dia, "
            f"então ele foi salvo como **{resultado['nome_final']}**."
        )
    col_abrir, col_baixar = st.columns(2)
    col_abrir.link_button("Abrir no SharePoint", resultado["url_caminho"], width="stretch")
    col_baixar.link_button("Baixar arquivo", resultado["url_download"], width="stretch")

# A chave muda após cada envio com sucesso, o que limpa o formulário.
st.session_state.setdefault("id_formulario", 0)

with st.form(key=f"formulario_{st.session_state.id_formulario}"):
    nm_arquivo = st.text_input(
        "Nome do arquivo *",
        help="Nome que identifica o comprovante. Não precisa ser o nome do arquivo enviado.",
    )
    ds_arquivo = st.text_area(
        "Descrição *",
        help="Breve explicação do que o arquivo comprova.",
    )
    categoria = st.text_input(
        "Categoria",
        help="Opcional. Ex.: a área ou a pessoa responsável.",
    )
    arquivo = st.file_uploader("Arquivo *")
    enviar = st.form_submit_button("Enviar", type="primary")

if enviar:
    nm_arquivo = nm_arquivo.strip()
    ds_arquivo = ds_arquivo.strip()
    categoria = categoria.strip() or None

    faltando = [
        campo
        for campo, valor in [("Nome do arquivo", nm_arquivo), ("Descrição", ds_arquivo), ("Arquivo", arquivo)]
        if not valor
    ]
    if faltando:
        st.error(f"Preencha os campos obrigatórios: {', '.join(faltando)}.")
    else:
        try:
            st.session_state.resultado = enviar_comprovante(arquivo, nm_arquivo, ds_arquivo, categoria)
        except ErroEnvio as erro:
            st.error(str(erro))
        else:
            st.session_state.id_formulario += 1
            st.rerun()