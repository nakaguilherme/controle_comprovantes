import os
from urllib.parse import quote, urlsplit

import msal
from office365.sharepoint.client_context import ClientContext

from .exceptions import CorrespondenciaAmbigua
 
CLIENT_ID = "1fec8e78-bce4-4aaf-ab1b-5451cc387264"
TENANT = "uniasselvi01.onmicrosoft.com"
AUTHORITY = f"https://login.microsoftonline.com/{TENANT}"
 
SITE_URL = "https://uniasselvi01.sharepoint.com/sites/Gente.Cultura.BI"
SHAREPOINT_RESOURCE = "https://uniasselvi01.sharepoint.com"
SCOPES = [f"{SHAREPOINT_RESOURCE}/.default"]
 
TOKEN_CACHE_PATH = os.path.join(os.path.expanduser("~"), ".sp_token_cache.bin")
 
 
def load_token_cache() -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
 
    # Em CI (GitHub Actions), o cache vem de uma variável de ambiente/secret,
    # não de um arquivo local.
    cache_from_env = os.getenv("SP_TOKEN_CACHE")
    if cache_from_env:
        cache.deserialize(cache_from_env)
    elif os.path.exists(TOKEN_CACHE_PATH):
        with open(TOKEN_CACHE_PATH, "r", encoding="utf-8") as f:
            cache.deserialize(f.read())
 
    return cache
 
 
def save_token_cache(cache: msal.SerializableTokenCache):
    if not cache.has_state_changed:
        return
 
    serialized = cache.serialize()
 
    # Sempre atualiza o arquivo local (uso normal na sua máquina)
    with open(TOKEN_CACHE_PATH, "w", encoding="utf-8") as f:
        f.write(serialized)
 
    # Se rodando em CI, também escreve num arquivo que o workflow vai ler
    # depois, para reenviar como novo valor do secret.
    output_path = os.getenv("SP_TOKEN_CACHE_OUTPUT_PATH")
    if output_path:
        with open(output_path, "w", encoding="utf-8") as f:
            f.write(serialized)
 
 
def _rodando_em_ci() -> bool:
    return bool(os.getenv("GITHUB_ACTIONS") or os.getenv("CI"))
 
 
_msal_cache = load_token_cache()
_msal_app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY, token_cache=_msal_cache)
 
 
def _acquire_token_com_senha(username: str, password: str):
    """
    Login direto com usuário e senha (conta de serviço, sem MFA).

    Usado quando as variáveis de ambiente SP_USERNAME e SP_PASSWORD existem.
    Não depende de refresh token nem de device flow, e por isso não grava o
    cache de token em disco (não sobrescreve o cache da sua conta pessoal).
    """
    result = None
    accounts = _msal_app.get_accounts(username=username)
    if accounts:
        result = _msal_app.acquire_token_silent(SCOPES, account=accounts[0])

    if not result or "access_token" not in result:
        result = _msal_app.acquire_token_by_username_password(username, password, scopes=SCOPES)

    if "access_token" not in result:
        raise Exception(
            f"Erro na autenticação com a conta de serviço '{username}': "
            f"{result.get('error_description')}"
        )

    return result


def acquire_token_for_sharepoint():
    # Conta de serviço (sem MFA): se SP_USERNAME e SP_PASSWORD estiverem
    # definidas, elas têm prioridade sobre o cache de token abaixo.
    username = os.getenv("SP_USERNAME")
    password = os.getenv("SP_PASSWORD")
    if username and password:
        return _acquire_token_com_senha(username, password)

    result = None
    accounts = _msal_app.get_accounts()
    if accounts:
        result = _msal_app.acquire_token_silent(SCOPES, account=accounts[0])
 
    if not result:
        if _rodando_em_ci():
            # Sem interação possível em CI: falha rápido e claro, em vez de
            # tentar abrir um device code flow que ninguém vai completar.
            raise Exception(
                "Não foi possível renovar o token silenciosamente e a execução "
                "está rodando em CI (sem interação possível). O refresh token "
                "no secret SP_TOKEN_CACHE provavelmente expirou ou foi revogado. "
                "É necessário rodar o script localmente (device code flow) para "
                "gerar um cache novo e atualizar o secret manualmente."
            )
 
        flow = _msal_app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise Exception(f"Falha ao iniciar device flow: {flow}")
        print("=" * 60)
        print("LOGIN MANUAL NECESSÁRIO (deve acontecer só ocasionalmente):")
        print(flow["message"])
        print("=" * 60)
        result = _msal_app.acquire_token_by_device_flow(flow)
 
    save_token_cache(_msal_cache)
 
    if "access_token" not in result:
        raise Exception(f"Erro na autenticação: {result.get('error_description')}")
 
    return result
 
 
def escanear_recursivo(ctx: ClientContext, server_relative_folder_url: str, arquivos: list, pastas: list):
    """Preenche `arquivos` e `pastas` com os caminhos relativos encontrados (recursivo)."""
    folder = ctx.web.get_folder_by_server_relative_url(server_relative_folder_url)
    ctx.load(folder, ["Files", "Folders"])
    ctx.execute_query()
 
    for file in folder.files:
        arquivos.append(f"{server_relative_folder_url}/{file.properties['Name']}")
 
    for subfolder in folder.folders:
        nome = subfolder.properties["Name"]
        if nome.lower() == "forms":
            continue
        caminho_pasta = f"{server_relative_folder_url}/{nome}"
        pastas.append(caminho_pasta)
        escanear_recursivo(ctx, caminho_pasta, arquivos, pastas)
 
 
def caminho_local(server_relative_path: str, root: str, local_root: str) -> str:
    relativo = server_relative_path.replace(root, "").lstrip("/")
    return os.path.join(local_root, relativo.replace("/", os.sep))
 
 
def baixar_arquivo(ctx: ClientContext, server_relative_path: str, root: str, local_root: str):
    destino = caminho_local(server_relative_path, root, local_root)
    os.makedirs(os.path.dirname(destino), exist_ok=True)
    print(f"Baixando arquivo: {server_relative_path.replace(root, '').lstrip('/')}")
    file = ctx.web.get_file_by_server_relative_url(server_relative_path)
    with open(destino, "wb") as f:
        file.download(f).execute_query()
 
 
def baixar_pasta_recursiva(
    ctx: ClientContext,
    server_relative_folder_url: str,
    root: str,
    local_root: str,
    recursivo: bool = True,
):
    """
    Baixa os arquivos de uma pasta do SharePoint.
 
    Se `recursivo=True` (padrão), desce em todas as subpastas também.
    Se `recursivo=False`, baixa só os arquivos que estão diretamente
    dentro dessa pasta, ignorando qualquer subpasta.
    """
    folder = ctx.web.get_folder_by_server_relative_url(server_relative_folder_url)
    ctx.load(folder, ["Files", "Folders"])
    ctx.execute_query()
 
    for file in folder.files:
        caminho = f"{server_relative_folder_url}/{file.properties['Name']}"
        baixar_arquivo(ctx, caminho, root, local_root)
 
    if not recursivo:
        return
 
    for subfolder in folder.folders:
        nome = subfolder.properties["Name"]
        if nome.lower() == "forms":
            continue
        sub_url = f"{server_relative_folder_url}/{nome}"
        baixar_pasta_recursiva(ctx, sub_url, root, local_root, recursivo=recursivo)
 
 
def encontrar_correspondencias(nome_digitado: str, arquivos: list, pastas: list):
    nome_digitado = nome_digitado.strip().lower()
 
    matches_arquivo = [a for a in arquivos if a.rsplit("/", 1)[-1].lower() == nome_digitado]
    matches_pasta = [p for p in pastas if p.rsplit("/", 1)[-1].lower() == nome_digitado]
 
    return matches_arquivo, matches_pasta
 
def download_data_from_sharepoint(
    nome: str,
    server_relative_root: str,
    local_output_dir: str,
    indice_escolhido: int = None,
    recursivo: bool = False,
    sharepoint_id: str = SITE_URL,
):
    """
    Baixa um arquivo (download direto) ou uma pasta do SharePoint, a partir
    do nome exato do item.
 
    Parâmetros:
        nome: nome exato do arquivo (com extensão) ou da pasta.
        server_relative_root: caminho relativo (sem https://, sem %20) da
            pasta do SharePoint onde a busca deve ocorrer, ex:
            "/sites/Gente.Cultura.BI/Shared Documents/00 - Compartilhamento_Externo/VP_Tickets_VP"
        local_output_dir: pasta local onde o resultado será salvo, ex:
            r"C:\\Users\\User\\Downloads\\VP_Tickets_VP"
        indice_escolhido: use isso quando já souber, de uma chamada anterior
            que levantou CorrespondenciaAmbigua, qual item quer (1-based,
            na mesma ordem da lista `opcoes` da exceção).
        recursivo: só tem efeito quando `nome` corresponde a uma PASTA.
            Se True, baixa a pasta inteira, incluindo subpastas.
            Se False (padrão), baixa só os arquivos diretamente dentro dela,
            sem entrar em nenhuma subpasta. Para arquivo único, esse
            parâmetro é ignorado.
        sharepoint_id: URL do site do SharePoint a usar. Por padrão, o
            site configurado em SITE_URL.
 
    Levanta:
        FileNotFoundError: se nada bater com o nome.
        CorrespondenciaAmbigua: se houver mais de uma correspondência e
            `indice_escolhido` não foi informado.
    """
    ctx = ClientContext(sharepoint_id).with_access_token(acquire_token_for_sharepoint)
 
    arquivos_encontrados = []
    pastas_encontradas = []
    escanear_recursivo(ctx, server_relative_root, arquivos_encontrados, pastas_encontradas)
 
    matches_arquivo, matches_pasta = encontrar_correspondencias(nome, arquivos_encontrados, pastas_encontradas)
 
    todos = [("arquivo", m) for m in matches_arquivo] + [("pasta", m) for m in matches_pasta]
 
    if not todos:
        raise FileNotFoundError(f"Nada encontrado com o nome '{nome}'.")
 
    if len(todos) > 1:
        if indice_escolhido is None:
            opcoes = [(tipo, caminho.replace(server_relative_root, "").lstrip("/")) for tipo, caminho in todos]
            raise CorrespondenciaAmbigua(opcoes)
        tipo, alvo = todos[indice_escolhido - 1]
    else:
        tipo, alvo = todos[0]
 
    os.makedirs(local_output_dir, exist_ok=True)
 
    if tipo == "arquivo":
        baixar_arquivo(ctx, alvo, server_relative_root, local_output_dir)
    else:
        baixar_pasta_recursiva(ctx, alvo, server_relative_root, local_output_dir, recursivo=recursivo)
 
    print(f"\nConcluído. Salvo em: {local_output_dir}")
 
 
def upload_to_sharepoint(
    local_path: str,
    server_relative_folder_url: str,
    new_name: str = None,
    chunk_size: int = 4 * 1024 * 1024,  # 4MB
    sharepoint_id: str = SITE_URL,
):
    """
    Envia (upload) um arquivo local para uma pasta do SharePoint.
 
    Parâmetros:
        local_path: caminho do arquivo no seu computador, ex:
            r"C:\\Users\\User\\Downloads\\duckdb_local\\minha_base.duckdb"
        server_relative_folder_url: pasta de destino no SharePoint (relativa,
            sem https://, sem %20), ex:
            "/sites/Gente.Cultura.BI/Shared Documents/00 - Compartilhamento_Externo/VP_Tickets_VP"
        new_name: se quiser salvar com nome diferente do arquivo local.
            Por padrão usa o mesmo nome do arquivo local.
        chunk_size: tamanho de cada pedaço no upload em partes (usado
            automaticamente para arquivos grandes). Não precisa mexer nisso
            na maioria dos casos.
        sharepoint_id: URL do site do SharePoint a usar. Por padrão, o
            site configurado em SITE_URL.
 
    OBS: Se já existir um arquivo com o mesmo nome na pasta de destino, ele
    é SOBRESCRITO (comportamento padrão da API do SharePoint para upload).
    """
    if not os.path.isfile(local_path):
        raise FileNotFoundError(f"Arquivo local não encontrado: {local_path}")
 
    ctx = ClientContext(sharepoint_id).with_access_token(acquire_token_for_sharepoint)
    target_folder = ctx.web.get_folder_by_server_relative_url(server_relative_folder_url)
 
    nome_arquivo = new_name or os.path.basename(local_path)
    tamanho = os.path.getsize(local_path)
 
    print(f"Enviando '{nome_arquivo}' ({tamanho / 1024 / 1024:.2f} MB) para: {server_relative_folder_url}")
 
    if tamanho <= chunk_size:
        # arquivo pequeno: upload direto, de uma vez
        with open(local_path, "rb") as f:
            conteudo = f.read()
        target_folder.upload_file(nome_arquivo, conteudo).execute_query()
    else:
        # arquivo grande: upload em pedaços (evita estourar memória/timeout)
        def progresso(offset):
            pct = min(100, offset / tamanho * 100)
            print(f"  ... {offset / 1024 / 1024:.1f} MB enviados ({pct:.0f}%)")
 
        target_folder.files.create_upload_session(
            local_path, chunk_size, chunk_uploaded=progresso, file_name=nome_arquivo
        ).execute_query()
 
    print(f"Concluído. Arquivo disponível em: {server_relative_folder_url}/{nome_arquivo}")


def ensure_folder_in_sharepoint(
    server_relative_parent_url: str,
    folder_name: str,
    sharepoint_id: str = SITE_URL,
) -> str:
    """
    Garante que exista uma subpasta dentro de uma pasta do SharePoint,
    criando-a se ainda não existir.

    Parâmetros:
        server_relative_parent_url: pasta onde a subpasta deve existir
            (relativa, sem https://, sem %20), ex:
            "/sites/Gente.Cultura.BI/Shared Documents/00 - Compartilhamento_Externo/VP_Tickets_VP"
            Essa pasta precisa já existir.
        folder_name: nome da subpasta, ex: "2026-12-03".
        sharepoint_id: URL do site do SharePoint a usar. Por padrão, o
            site configurado em SITE_URL.

    Retorna:
        O caminho relativo da subpasta, no mesmo formato de
        `server_relative_parent_url`, ex:
        "/sites/Gente.Cultura.BI/Shared Documents/.../2026-12-03"
    """
    ctx = ClientContext(sharepoint_id).with_access_token(acquire_token_for_sharepoint)
    pasta_pai = ctx.web.get_folder_by_server_relative_url(server_relative_parent_url)
    ctx.load(pasta_pai, ["Folders"])
    ctx.execute_query()

    raiz = server_relative_parent_url.rstrip("/")

    # O SharePoint não diferencia maiúsculas/minúsculas em nomes de pasta
    for subpasta in pasta_pai.folders:
        nome = subpasta.properties["Name"]
        if nome.lower() == folder_name.lower():
            return f"{raiz}/{nome}"

    print(f"Criando pasta: {raiz}/{folder_name}")
    pasta_pai.folders.add(folder_name)
    ctx.execute_query()

    return f"{raiz}/{folder_name}"


def list_files_in_sharepoint(
    server_relative_folder_url: str,
    sharepoint_id: str = SITE_URL,
) -> list:
    """
    Lista os nomes dos arquivos que estão diretamente dentro de uma pasta
    do SharePoint (não entra em subpastas).

    Parâmetros:
        server_relative_folder_url: pasta a listar (relativa, sem https://,
            sem %20), ex:
            "/sites/Gente.Cultura.BI/Shared Documents/00 - Compartilhamento_Externo/VP_Tickets_VP"
        sharepoint_id: URL do site do SharePoint a usar. Por padrão, o
            site configurado em SITE_URL.

    Retorna:
        Lista com os nomes dos arquivos (com extensão), ex:
        ["relatorio.pdf", "foto.png"]
    """
    ctx = ClientContext(sharepoint_id).with_access_token(acquire_token_for_sharepoint)
    pasta = ctx.web.get_folder_by_server_relative_url(server_relative_folder_url)
    ctx.load(pasta, ["Files"])
    ctx.execute_query()

    return [arquivo.properties["Name"] for arquivo in pasta.files]


def delete_from_sharepoint(
    server_relative_file_url: str,
    permanente: bool = False,
    sharepoint_id: str = SITE_URL,
):
    """
    Exclui um arquivo do SharePoint.

    Parâmetros:
        server_relative_file_url: caminho completo do arquivo (relativo,
            sem https://, sem %20), ex:
            "/sites/Gente.Cultura.BI/Shared Documents/00 - Compartilhamento_Externo/VP_Tickets_VP/relatorio.pdf"
        permanente: se False (padrão), o arquivo vai para a Lixeira do
            site, igual ao botão "Excluir" da interface do SharePoint, e
            pode ser restaurado por lá. Se True, a exclusão é definitiva.
        sharepoint_id: URL do site do SharePoint a usar. Por padrão, o
            site configurado em SITE_URL.

    Levanta:
        Erro da API do SharePoint se o arquivo não existir ou não puder
        ser excluído (ex: sem permissão).
    """
    ctx = ClientContext(sharepoint_id).with_access_token(acquire_token_for_sharepoint)
    arquivo = ctx.web.get_file_by_server_relative_url(server_relative_file_url)

    if permanente:
        arquivo.delete_object()
    else:
        arquivo.recycle()
    ctx.execute_query()

    destino = "excluído definitivamente" if permanente else "movido para a Lixeira"
    print(f"Arquivo {destino}: {server_relative_file_url}")


def get_sharepoint_links(
    server_relative_file_url: str,
    sharepoint_id: str = SITE_URL,
) -> dict:
    """
    Monta os links de um arquivo do SharePoint a partir do caminho dele,
    sem consultar a API.

    Parâmetros:
        server_relative_file_url: caminho completo do arquivo (relativo,
            sem https://, sem %20), ex:
            "/sites/Gente.Cultura.BI/Shared Documents/00 - Compartilhamento_Externo/VP_Tickets_VP/relatorio.pdf"
        sharepoint_id: URL do site do SharePoint a usar. Por padrão, o
            site configurado em SITE_URL.

    Retorna:
        dict com:
            "url_download": baixa o arquivo direto ao abrir o link.
            "url_visualizacao": abre o arquivo no navegador, sem baixar.

    OBS: os links só funcionam para quem tem acesso ao site/pasta.
    """
    partes = urlsplit(sharepoint_id)
    host = f"{partes.scheme}://{partes.netloc}"

    return {
        "url_download": (
            f"{sharepoint_id.rstrip('/')}/_layouts/15/download.aspx"
            f"?SourceUrl={quote(server_relative_file_url, safe='')}"
        ),
        "url_visualizacao": f"{host}{quote(server_relative_file_url, safe='/')}?web=1",
    }