import gc
import gzip
import html
import json
import math
import os
import re
import subprocess
import tempfile
import unicodedata
import zipfile
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urljoin, urlparse

import openpyxl
import pandas as pd
import pdfplumber
import requests
import urllib3
from curl_cffi import requests as cffi_requests
from playwright.sync_api import sync_playwright

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

FONTES_MICRODADOS = [
    {
        "id": "enamed_2026",
        "exame": "ENAMED",
        "recorte": "medicina",
        "ano": "2026",
        "url_direta": "https://download.inep.gov.br/microdados/microdados_enamed_2026.zip",
        "pagina_oficial": "https://www.gov.br/inep/pt-br/acesso-a-informacao/dados-abertos/microdados/enamed",
        "palavras_incluir": ["enamed"],
        "palavras_excluir": [],
        "patterns_local": ["microdados_enamed_2026.zip", "*enamed*2026*.zip"],
        "ativa_por_padrao": True,
    },
    {
        "id": "enamed_2025",
        "exame": "ENAMED",
        "recorte": "medicina",
        "ano": "2025",
        "url_direta": "https://download.inep.gov.br/microdados/microdados_enamed_2025.zip",
        "pagina_oficial": "https://www.gov.br/inep/pt-br/acesso-a-informacao/dados-abertos/microdados/enamed",
        "palavras_incluir": ["enamed"],
        "palavras_excluir": [],
        "patterns_local": ["microdados_enamed_2025.zip", "*enamed*2025*.zip"],
        "ativa_por_padrao": True,
    },
    {
        "id": "enade_bacharelado_cst_2025",
        "exame": "ENADE",
        "recorte": "bacharelado_cst",
        "ano": "2025",
        "url_direta": None,
        "pagina_oficial": "https://www.gov.br/inep/pt-br/acesso-a-informacao/dados-abertos/microdados/enade",
        "palavras_incluir": ["bacharel", "cst", "enade"],
        "palavras_excluir": ["licenciat", "enamed"],
        "patterns_local": ["*enade*bacharel*2025*.zip", "*enade*2025*.zip"],
        "ativa_por_padrao": True,
    },
    {
        "id": "enade_licenciaturas_2025",
        "exame": "ENADE",
        "recorte": "licenciaturas",
        "ano": "2025",
        "url_direta": None,
        "pagina_oficial": "https://www.gov.br/inep/pt-br/acesso-a-informacao/dados-abertos/microdados/enade-das-licenciaturas",
        "palavras_incluir": ["licenciat", "enade"],
        "palavras_excluir": ["bacharel", "enamed"],
        "patterns_local": ["*enade*licenciat*2025*.zip", "*licenciat*2025*.zip"],
        "ativa_por_padrao": True,
    },
    {
        "id": "enade_2023",
        "exame": "ENADE",
        "recorte": "geral",
        "ano": "2023",
        "url_direta": "https://download.inep.gov.br/microdados/microdados_enade_2023.zip",
        "pagina_oficial": "https://www.gov.br/inep/pt-br/acesso-a-informacao/dados-abertos/microdados/enade",
        "palavras_incluir": ["enade"],
        "palavras_excluir": ["licenciat", "enamed"],
        "patterns_local": ["microdados_enade_2023.zip", "*enade*2023*.zip"],
        "ativa_por_padrao": False,
    },
]

PASTA_ENTRADA = Path("entrada")
PASTA_SAIDA = Path("dados/microdados")
ARQUIVO_INDICE = PASTA_SAIDA / "indice_microdados_es.json"

TAMANHO_BLOCO_CSV = 100_000
LIMITE_COMPACTACAO_BYTES = 45 * 1024 * 1024  # 45 MiB
LIMITE_GZIP_BYTES = 95 * 1024 * 1024         # 95 MiB (folga para o limite de 100 MiB do GitHub)

COLS_UF_PRIORIDADE = [
    "SG_UF_CURSO",
    "CO_UF_CURSO",
    "SG_UF_IES",
    "CO_UF_IES",
    "SG_UF_PROVA",
    "CO_UF_PROVA",
    "SG_UF",
    "CO_UF",
    "UF",
]
COLS_UF_PARA_CHAVES = {"SG_UF_CURSO", "CO_UF_CURSO", "SG_UF_IES", "CO_UF_IES"}
VALORES_ES = {"32", "ES", "ESPIRITO SANTO", "ESPÍRITO SANTO"}
USER_AGENT_BR = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)

STOPWORDS_COD = {
    "de", "ex", "obs", "nota", "url", "http", "https", "total",
    "valor", "min", "max", "ate", "para", "sem", "com", "tipo",
}
PADRAO_VARIAVEL = re.compile(r"^[A-Za-z][A-Za-z0-9_]{1,45}$")
PADRAO_CODIGO_CURTO = re.compile(r"^[A-Za-z0-9._-]{1,12}$")
PADRAO_PAR = re.compile(r"^\s*([A-Za-z0-9._-]{1,12})\s*(?:[-–—=:]|\.(?!\d))\s*(.+?)\s*$")
PADRAO_SPLIT_PONTO_VIRGULA = re.compile(r";\s*(?=[A-Za-z0-9._-]{1,12}\s*[=:])")


# ============================================================
# Utilitários gerais
# ============================================================

def normalizar_texto(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", str(texto))
    sem_acento = "".join(c for c in nfkd if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", sem_acento).strip().lower()


def normalizar_codigo(valor) -> str:
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return str(valor)
    if isinstance(valor, int):
        return str(valor)
    if isinstance(valor, float):
        if math.isnan(valor):
            return ""
        return str(int(valor)) if valor.is_integer() else str(valor).strip()
    s = str(valor).strip()
    if re.fullmatch(r"-?\d+\.0+", s):
        return s.split(".")[0]
    return s


def normalizar_serie_codigo(serie: pd.Series) -> pd.Series:
    return (
        serie.fillna("")
        .astype(str)
        .str.strip()
        .str.replace(r"\.0+$", "", regex=True)
    )


def validar_zip(caminho: Path) -> bool:
    if not caminho.exists() or caminho.stat().st_size < 100:
        return False
    try:
        with open(caminho, "rb") as f:
            if f.read(4) != b"PK\x03\x04":
                return False
        return zipfile.is_zipfile(caminho)
    except OSError:
        return False


def limpar_arquivo(caminho: Path):
    if caminho.exists():
        caminho.unlink(missing_ok=True)


def encontrar_zip_local(patterns: list[str]) -> Path | None:
    if not PASTA_ENTRADA.exists():
        return None
    for pat in patterns:
        for candidato in sorted(PASTA_ENTRADA.glob(pat)):
            if validar_zip(candidato):
                return candidato
    return None


# ============================================================
# Proxies brasileiros e busca de HTML em cascata
# ============================================================

def buscar_proxies_br(limite: int = 20) -> list[str]:
    candidatos: list[str] = []

    proxy_fixo = os.getenv("PROXY_BR", "").strip()
    if proxy_fixo:
        candidatos.append(proxy_fixo)

    try:
        r = requests.get(
            "https://api.proxyscrape.com/v2/?request=displayproxies&protocol=http&timeout=10000&country=BR&ssl=all&anonymity=all",
            timeout=15,
        )
        if r.ok:
            for linha in r.text.splitlines():
                linha = linha.strip()
                if ":" in linha:
                    candidatos.append(f"http://{linha}")
    except Exception as exc:
        print(f"[AVISO] ProxyScrape falhou: {exc}")

    try:
        r = requests.get(
            "https://proxylist.geonode.com/api/proxy-list?limit=100&page=1&country=BR",
            timeout=15,
        )
        if r.ok:
            for item in r.json().get("data", []):
                ip = item.get("ip")
                port = item.get("port")
                protos = item.get("protocols") or []
                if not ip or not port:
                    continue
                if "http" in protos or "https" in protos:
                    candidatos.append(f"http://{ip}:{port}")
                elif "socks5" in protos:
                    candidatos.append(f"socks5://{ip}:{port}")
    except Exception as exc:
        print(f"[AVISO] Geonode falhou: {exc}")

    return list(dict.fromkeys(candidatos))[:limite]


def obter_proxies_sob_demanda(cache: dict) -> list[str]:
    if not cache["buscado"]:
        cache["lista"] = buscar_proxies_br(limite=20)
        cache["buscado"] = True
        print(f"[PROXIES BR] {len(cache['lista'])} candidato(s) encontrado(s).")
    return cache["lista"]


def baixar_html_em_cascata(url: str, cache_proxies: dict) -> str:
    headers = {
        "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    }

    def via_cffi(proxy: str | None = None) -> str:
        proxies = {"http": proxy, "https": proxy} if proxy else None
        with cffi_requests.Session(impersonate="chrome", verify=False) as s:
            r = s.get(url, headers=headers, proxies=proxies, timeout=45)
            if r.status_code != 200 or "<a" not in r.text.lower():
                raise RuntimeError(f"HTTP {r.status_code} ou HTML inválido")
            return r.text

    def via_curl(proxy: str | None = None) -> str:
        cmd = [
            "curl", "-L", "-k", "-f", "--http1.1",
            "--connect-timeout", "12", "--max-time", "45",
            "--retry", "2", "--retry-delay", "3",
            "-A", USER_AGENT_BR,
            "-H", "Accept-Language: pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
        ]
        if proxy:
            cmd.extend(["-x", proxy])
        cmd.append(url)
        res = subprocess.run(cmd, capture_output=True, text=True)
        if res.returncode != 0 or "<a" not in res.stdout.lower():
            raise RuntimeError(f"curl código {res.returncode}")
        return res.stdout

    def via_playwright() -> str:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            try:
                context = browser.new_context(
                    user_agent=USER_AGENT_BR,
                    locale="pt-BR",
                    timezone_id="America/Sao_Paulo",
                    ignore_https_errors=True,
                )
                page = context.new_page()
                page.goto(url, wait_until="domcontentloaded", timeout=45000)
                page.wait_for_timeout(1500)
                conteudo = page.content()
                if "<a" not in conteudo.lower():
                    raise RuntimeError("HTML vazio via Playwright")
                return conteudo
            finally:
                browser.close()

    for nome, fn in (("cffi", via_cffi), ("curl", via_curl), ("playwright", via_playwright)):
        try:
            return fn()
        except Exception as exc:
            print(f"[AVISO] Leitura HTML via {nome} falhou para {url}: {exc}")

    for proxy in obter_proxies_sob_demanda(cache_proxies):
        try:
            return via_cffi(proxy=proxy)
        except Exception:
            try:
                return via_curl(proxy=proxy)
            except Exception:
                continue

    raise RuntimeError(f"Não foi possível acessar a página oficial {url}")


class ExtratorLinksZip(HTMLParser):
    """Extrai links .zip mantendo o ano da seção/título imediatamente anterior."""

    def __init__(self, base_url: str):
        super().__init__()
        self.base_url = base_url
        self.links: list[dict] = []
        self._em_link = False
        self._href_atual = ""
        self._texto_link: list[str] = []
        self._em_bloco_ano = False
        self._texto_bloco: list[str] = []
        self._ano_secao = ""

    def handle_starttag(self, tag: str, attrs):
        tag_l = tag.lower()
        attrs_dict = dict(attrs)
        if tag_l == "a" and attrs_dict.get("href"):
            self._em_link = True
            self._href_atual = html.unescape(attrs_dict["href"]).strip()
            self._texto_link = []
        elif tag_l in ("h1", "h2", "h3", "h4", "h5", "h6", "strong", "b", "p", "summary"):
            self._em_bloco_ano = True
            self._texto_bloco = []

    def handle_data(self, data: str):
        if self._em_link:
            self._texto_link.append(data)
        if self._em_bloco_ano:
            self._texto_bloco.append(data)

    def handle_endtag(self, tag: str):
        tag_l = tag.lower()
        if tag_l == "a" and self._em_link:
            url_abs = urljoin(self.base_url, self._href_atual)
            caminho_url = urlparse(url_abs).path.lower()
            texto = re.sub(r"\s+", " ", "".join(self._texto_link)).strip()
            if caminho_url.endswith(".zip"):
                self.links.append({
                    "url": url_abs,
                    "texto": texto,
                    "ano_secao": self._ano_secao,
                })
            self._em_link = False
            self._href_atual = ""
            self._texto_link = []
        elif tag_l in ("h1", "h2", "h3", "h4", "h5", "h6", "strong", "b", "p", "summary") and self._em_bloco_ano:
            bloco = re.sub(r"\s+", " ", "".join(self._texto_bloco)).strip()
            m_ano = re.fullmatch(r"(20\d{2})\.?", bloco)
            if m_ano:
                self._ano_secao = m_ano.group(1)
            self._em_bloco_ano = False
            self._texto_bloco = []


def descobrir_url_zip(fonte: dict, cache_proxies: dict) -> str:
    pagina = fonte["pagina_oficial"]
    ano = str(fonte["ano"])
    incluir = [normalizar_texto(p) for p in fonte.get("palavras_incluir", [])]
    excluir = [normalizar_texto(p) for p in fonte.get("palavras_excluir", [])]

    print(f"[{fonte['id']}] Buscando link .zip em {pagina}...")
    html_txt = baixar_html_em_cascata(pagina, cache_proxies)

    parser = ExtratorLinksZip(pagina)
    parser.feed(html_txt)

    candidatos = []
    for item in parser.links:
        url_l = item["url"].lower()
        texto_norm = normalizar_texto(item["texto"])
        combinado = f"{texto_norm} {url_l}"

        if ano not in combinado and item["ano_secao"] != ano:
            continue
        if any(exc in combinado for exc in excluir):
            continue

        score = 0
        if "download.inep.gov.br" in url_l:
            score += 10
        if ano in url_l:
            score += 5
        if ano in texto_norm:
            score += 4
        if item["ano_secao"] == ano:
            score += 3
        score += sum(3 for inc in incluir if inc in combinado)
        if "microdados" in combinado:
            score += 2

        candidatos.append((score, item))

    if not candidatos:
        amostra = [x["url"] for x in parser.links[:10]]
        raise RuntimeError(
            f"Nenhum link .zip compatível encontrado para {fonte['id']} em {pagina}. "
            f"Links .zip vistos: {amostra}"
        )

    candidatos.sort(key=lambda x: x[0], reverse=True)
    escolhido = candidatos[0][1]["url"]
    print(f"[{fonte['id']}] Link encontrado: {escolhido}")
    return escolhido


# ============================================================
# Download de ZIP em cascata anti-bloqueio
# ============================================================

def tentar_curl_cffi_zip(url: str, referer: str, destino: Path, proxy: str | None = None):
    headers = {
        "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": referer,
        "Accept": "application/zip,application/octet-stream,*/*;q=0.8",
    }
    proxies = {"http": proxy, "https": proxy} if proxy else None
    with cffi_requests.Session(impersonate="chrome", verify=False) as s:
        with s.stream("GET", url, headers=headers, proxies=proxies, timeout=240) as r:
            if r.status_code != 200:
                raise RuntimeError(f"HTTP {r.status_code}")
            with open(destino, "wb") as f:
                for chunk in r.iter_content():
                    if chunk:
                        f.write(chunk)

    if not validar_zip(destino):
        limpar_arquivo(destino)
        raise RuntimeError("Resposta não é um ZIP válido.")


def tentar_curl_cli_zip(url: str, referer: str, destino: Path, proxy: str | None = None, max_time: int = 300):
    cmd = [
        "curl", "-L", "-k", "-f", "--http1.1",
        "--connect-timeout", "15",
        "--max-time", str(max_time),
        "--retry", "2" if proxy else "4",
        "--retry-delay", "5",
        "--retry-all-errors",
        "-A", USER_AGENT_BR,
        "-H", "Accept-Language: pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
        "-H", f"Referer: {referer}",
        "-o", str(destino),
    ]
    if proxy:
        cmd.extend(["-x", proxy])
    cmd.append(url)

    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode != 0:
        limpar_arquivo(destino)
        erro = (res.stderr or res.stdout).strip()[:300]
        raise RuntimeError(f"curl código {res.returncode}: {erro}")

    if not validar_zip(destino):
        limpar_arquivo(destino)
        raise RuntimeError("Arquivo baixado não passou na validação ZIP.")


def tentar_playwright_zip(url: str, referer: str, destino: Path):
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        try:
            context = browser.new_context(
                user_agent=USER_AGENT_BR,
                locale="pt-BR",
                timezone_id="America/Sao_Paulo",
                accept_downloads=True,
                ignore_https_errors=True,
                extra_http_headers={
                    "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
                },
            )
            page = context.new_page()

            try:
                page.goto(referer, wait_until="domcontentloaded", timeout=45000)
                page.wait_for_timeout(1500)
            except Exception as exc:
                print(f"[AVISO] Referer não carregou totalmente: {exc}")

            with page.expect_download(timeout=300000) as dl_info:
                try:
                    page.goto(url, wait_until="commit", timeout=60000)
                except Exception as exc:
                    if "Download is starting" not in str(exc):
                        raise

            download = dl_info.value
            falha = download.failure()
            if falha:
                raise RuntimeError(f"Falha no download do Chromium: {falha}")
            download.save_as(str(destino))
        finally:
            browser.close()

    if not validar_zip(destino):
        limpar_arquivo(destino)
        raise RuntimeError("Download via Playwright não é um ZIP válido.")


def baixar_zip_fonte(fonte: dict, destino: Path, cache_proxies: dict) -> tuple[str | None, str, list[dict]]:
    historico: list[dict] = []
    referer = fonte["pagina_oficial"]

    # 1. Fallback local (arquivo baixado da GitHub Release)
    local = encontrar_zip_local(fonte["patterns_local"])
    if local:
        print(f"[{fonte['id']}] Usando arquivo local: {local.name}")
        destino.write_bytes(local.read_bytes())
        historico.append({"estrategia": f"local_ou_release ({local.name})", "status": "ok"})
        return fonte.get("url_direta"), f"local_ou_release ({local.name})", historico

    # 2. Define URL (direta se houver, senão autodescoberta na página oficial)
    urls_para_tentar: list[str] = []
    if fonte.get("url_direta"):
        urls_para_tentar.append(fonte["url_direta"])
    else:
        url_desc = descobrir_url_zip(fonte, cache_proxies)
        urls_para_tentar.append(url_desc)

    for tentativa_url_idx in range(2):
        url_atual = urls_para_tentar[tentativa_url_idx]
        estrategias = [
            ("curl_cffi_chrome", lambda u=url_atual: tentar_curl_cffi_zip(u, referer, destino)),
            ("curl_http11_ptbr", lambda u=url_atual: tentar_curl_cli_zip(u, referer, destino)),
            ("playwright_ptbr", lambda u=url_atual: tentar_playwright_zip(u, referer, destino)),
        ]
        for nome, fn in estrategias:
            print(f"[{fonte['id']}] Tentativa {nome} -> {url_atual}")
            try:
                fn()
                historico.append({"estrategia": nome, "url": url_atual, "status": "ok"})
                return url_atual, nome, historico
            except Exception as exc:
                print(f"[{fonte['id']}] Falhou {nome}: {exc}")
                historico.append({"estrategia": nome, "url": url_atual, "status": "erro", "detalhe": str(exc)[:250]})

        # Proxies brasileiros
        for idx, proxy in enumerate(obter_proxies_sob_demanda(cache_proxies), start=1):
            mascara = proxy.split("@")[-1]
            nome = f"proxy_br_{idx} ({mascara})"
            try:
                tentar_curl_cffi_zip(url_atual, referer, destino, proxy=proxy)
                historico.append({"estrategia": nome, "url": url_atual, "status": "ok"})
                return url_atual, nome, historico
            except Exception as exc_cffi:
                try:
                    tentar_curl_cli_zip(url_atual, referer, destino, proxy=proxy, max_time=120)
                    historico.append({"estrategia": nome, "url": url_atual, "status": "ok"})
                    return url_atual, nome, historico
                except Exception as exc_curl:
                    detalhe = f"cffi: {exc_cffi} | curl: {exc_curl}"[:250]
                    historico.append({"estrategia": nome, "url": url_atual, "status": "erro", "detalhe": detalhe})

        # Se havia URL direta e ela falhou, tenta autodescoberta na página oficial como segunda chance
        if tentativa_url_idx == 0 and fonte.get("url_direta"):
            try:
                nova_url = descobrir_url_zip(fonte, cache_proxies)
                if nova_url not in urls_para_tentar:
                    urls_para_tentar.append(nova_url)
                    continue
            except Exception as exc:
                historico.append({"estrategia": "autodescoberta_fallback", "status": "erro", "detalhe": str(exc)[:250]})
        break

    raise RuntimeError("Todas as estratégias de download falharam.")


# ============================================================
# Extração de arquivos e dicionário de dados
# ============================================================

def extrair_arquivos_pacote(zip_local: Path, pasta_destino: Path) -> tuple[list[Path], list[Path]]:
    with zipfile.ZipFile(zip_local, "r") as zf:
        zf.extractall(pasta_destino)

    arquivos_dados: list[Path] = []
    arquivos_dicionario: list[Path] = []

    pastas_nao_dados = {
        "dicionario", "dicionarios", "documentacao", "inputs",
        "provas", "gabaritos", "questionarios", "notas tecnicas", "leia-me",
    }
    termos_nao_dados = (
        "dicion", "layout", "leia-me", "leia_me", "readme",
        "manual", "gabarito", "glossario",
    )
    termos_dicionario = ("dicion", "layout", "glossario", "variave")
    prioridade_ext = {".xlsx": 0, ".xlsm": 1, ".ods": 2, ".csv": 3, ".txt": 4, ".pdf": 5}

    for p in pasta_destino.rglob("*"):
        if not p.is_file() or "__MACOSX" in p.parts or p.name.startswith("."):
            continue

        ext = p.suffix.lower()
        stem_norm = normalizar_texto(p.stem)
        partes_norm = {normalizar_texto(part) for part in p.parts[:-1]}

        if ext in prioridade_ext and (
            any(t in stem_norm for t in termos_dicionario)
            or any("dicion" in part for part in partes_norm)
        ):
            arquivos_dicionario.append(p)

        if ext in (".csv", ".txt"):
            if partes_norm & pastas_nao_dados:
                continue
            if any(t in stem_norm for t in termos_nao_dados):
                continue
            arquivos_dados.append(p)

    arquivos_dicionario.sort(
        key=lambda x: (
            0 if "dicion" in normalizar_texto(x.stem) else 1,
            prioridade_ext.get(x.suffix.lower(), 9),
            x.name.lower(),
        )
    )
    return sorted(arquivos_dados), arquivos_dicionario


def extrair_pares_texto(texto: str, var_atual: str) -> dict[str, str]:
    pares: dict[str, str] = {}
    if not texto:
        return pares

    linhas_brutas = []
    for linha in str(texto).splitlines():
        linha = linha.strip()
        if not linha:
            continue
        linhas_brutas.extend(p.strip() for p in PADRAO_SPLIT_PONTO_VIRGULA.split(linha) if p.strip())

    for linha in linhas_brutas:
        match = PADRAO_PAR.match(linha)
        if not match:
            continue
        cod, rotulo = match.group(1).strip(), match.group(2).strip()
        if cod.lower() in STOPWORDS_COD or cod.upper() == var_atual.upper():
            continue
        if rotulo.startswith("//"):
            continue
        cod_norm = normalizar_codigo(cod)
        if cod_norm and rotulo:
            pares[cod_norm] = rotulo
    return pares


def detectar_cabecalho_dicionario(linhas: list[list[str]]) -> tuple[int, dict] | None:
    for i, row in enumerate(linhas[:30]):
        row_norm = [normalizar_texto(c) for c in row]
        if not any(row_norm):
            continue

        col_nome = None
        col_desc = None
        col_cat_desc = None
        col_cat_list: list[int] = []

        for idx, val in enumerate(row_norm):
            if not val:
                continue
            if col_nome is None and (
                val in {"nome", "variavel", "campo", "sigla", "nome_variavel", "co_variavel"}
                or any(k in val for k in ("nome da variavel", "nome variavel", "codigo da variavel"))
            ):
                if not any(x in val for x in ("categoria", "arquivo", "tabela", "aba")):
                    col_nome = idx
                    continue

            if col_cat_desc is None and any(
                k in val
                for k in (
                    "descricao da categoria", "descricao das categorias",
                    "descricao do codigo", "descricao valor",
                    "rotulo da categoria", "legenda da categoria", "significado",
                )
            ):
                col_cat_desc = idx
                continue

            if col_desc is None and (
                any(k in val for k in ("descricao da variavel", "definicao", "rotulo", "pergunta", "enunciado"))
                or ("descricao" in val and not any(x in val for x in ("categoria", "codigo", "valor")))
            ):
                col_desc = idx
                continue

            if any(
                k in val
                for k in ("categorias", "categoria", "dominio", "valores", "codigos", "opcoes", "legenda", "conteudo")
            ):
                col_cat_list.append(idx)

        if col_nome is None or (col_desc is None and col_cat_desc is None and not col_cat_list):
            continue

        col_cat_cod = None
        col_cat_unica = None

        if col_cat_desc is not None and col_cat_list:
            col_cat_cod = col_cat_list[0]
        elif len(col_cat_list) >= 2:
            col_cat_cod = col_cat_list[0]
            col_cat_desc = col_cat_list[1]
        elif len(col_cat_list) == 1:
            col_cat_unica = col_cat_list[0]
            if col_cat_unica + 1 < len(row_norm) and row_norm[col_cat_unica + 1] == "":
                col_cat_cod = col_cat_unica
                col_cat_desc = col_cat_unica + 1

        return i, {
            "col_nome": col_nome,
            "col_desc": col_desc,
            "col_cat_cod": col_cat_cod,
            "col_cat_desc": col_cat_desc,
            "col_cat_unica": col_cat_unica,
        }
    return None


def extrair_dicionario_de_linhas(linhas: list[list[str]], dicionario: dict[str, dict]):
    cabecalho = detectar_cabecalho_dicionario(linhas)
    if not cabecalho:
        return

    idx_header, cols = cabecalho
    var_atual: str | None = None

    def get_cel(row: list[str], idx: int | None) -> str:
        if idx is None or idx >= len(row):
            return ""
        return str(row[idx]).strip()

    for row in linhas[idx_header + 1 :]:
        if not any(c.strip() for c in row if c):
            continue

        cel_nome = get_cel(row, cols["col_nome"])
        cel_nome_norm = normalizar_texto(cel_nome)

        if cel_nome_norm in {"nome", "variavel", "nome da variavel", "nome variavel", "campo"}:
            var_atual = None
            continue

        if cel_nome and PADRAO_VARIAVEL.fullmatch(cel_nome):
            var_atual = cel_nome.upper()
            dicionario.setdefault(var_atual, {"descricao": "", "valores": {}})
        elif cel_nome and not PADRAO_VARIAVEL.fullmatch(cel_nome):
            if not any(get_cel(row, c) for c in (cols["col_cat_cod"], cols["col_cat_desc"], cols["col_cat_unica"])):
                var_atual = None
            continue

        if not var_atual:
            continue

        cel_desc = get_cel(row, cols["col_desc"])
        if cel_desc and not dicionario[var_atual]["descricao"]:
            dicionario[var_atual]["descricao"] = re.sub(r"\s+", " ", cel_desc).strip()

        txt_cod = get_cel(row, cols["col_cat_cod"])
        txt_cat_desc = get_cel(row, cols["col_cat_desc"])
        txt_unica = get_cel(row, cols["col_cat_unica"])

        if (
            txt_cod and txt_cat_desc and txt_cod != txt_cat_desc
            and PADRAO_CODIGO_CURTO.fullmatch(txt_cod)
            and txt_cod.lower() not in STOPWORDS_COD
        ):
            cod_norm = normalizar_codigo(txt_cod)
            rotulo = re.sub(r"\s+", " ", txt_cat_desc).strip()
            if cod_norm and rotulo:
                dicionario[var_atual]["valores"][cod_norm] = rotulo
        elif txt_cod and ("\n" in txt_cod or PADRAO_PAR.match(txt_cod)):
            dicionario[var_atual]["valores"].update(extrair_pares_texto(txt_cod, var_atual))
        elif txt_unica:
            dicionario[var_atual]["valores"].update(extrair_pares_texto(txt_unica, var_atual))


def ler_linhas_xlsx(caminho: Path) -> list[tuple[str, list[list[str]]]]:
    wb = openpyxl.load_workbook(caminho, data_only=True)
    abas = []
    try:
        for nome_aba in wb.sheetnames:
            nome_norm = normalizar_texto(nome_aba)
            if any(p in nome_norm for p in ("capa", "indice", "apresentacao", "sumario", "leia-me", "leia me")):
                continue
            ws = wb[nome_aba]
            for rng in list(ws.merged_cells.ranges):
                valor_topo = ws.cell(rng.min_row, rng.min_col).value
                ws.unmerge_cells(str(rng))
                for r in range(rng.min_row, rng.max_row + 1):
                    for c in range(rng.min_col, rng.max_col + 1):
                        ws.cell(r, c).value = valor_topo
            linhas = [
                [normalizar_codigo(cell) if cell is not None else "" for cell in row]
                for row in ws.iter_rows(values_only=True)
            ]
            abas.append((nome_aba, linhas))
    finally:
        wb.close()
    return abas


def ler_linhas_ods(caminho: Path) -> list[tuple[str, list[list[str]]]]:
    planilhas = pd.read_excel(caminho, engine="odf", sheet_name=None, header=None, dtype=object)
    abas = []
    for nome_aba, df_aba in planilhas.items():
        nome_norm = normalizar_texto(nome_aba)
        if any(p in nome_norm for p in ("capa", "indice", "apresentacao", "sumario", "leia-me", "leia me")):
            continue
        linhas = [[normalizar_codigo(v) for v in row] for row in df_aba.values.tolist()]
        abas.append((str(nome_aba), linhas))
    return abas


def ler_linhas_texto_tabular(caminho: Path) -> list[tuple[str, list[list[str]]]]:
    for enc in ("utf-8-sig", "latin-1", "utf-8"):
        for sep in (";", "|", ",", "\t"):
            try:
                df = pd.read_csv(caminho, sep=sep, encoding=enc, header=None, dtype=str, on_bad_lines="skip")
                if df.shape[1] >= 2:
                    linhas = [[normalizar_codigo(v) for v in row] for row in df.values.tolist()]
                    return [(caminho.name, linhas)]
            except Exception:
                continue
    return []


def ler_linhas_pdf(caminho: Path) -> list[tuple[str, list[list[str]]]]:
    linhas_totais: list[list[str]] = []
    with pdfplumber.open(caminho) as pdf:
        for pagina in pdf.pages:
            for tabela in pagina.extract_tables() or []:
                for row in tabela:
                    if row:
                        linhas_totais.append([normalizar_codigo(c) if c is not None else "" for c in row])
    return [("pdf_tabelas", linhas_totais)] if linhas_totais else []


def carregar_dicionario(arquivos_dicionario: list[Path]) -> tuple[dict[str, dict], dict]:
    dicionario: dict[str, dict] = {}
    info = {
        "arquivos_candidatos": [a.name for a in arquivos_dicionario],
        "arquivos_lidos": [],
        "total_variaveis_mapeadas": 0,
        "total_variaveis_com_categorias": 0,
    }

    for arq in arquivos_dicionario:
        ext = arq.suffix.lower()
        if ext == ".pdf" and info["total_variaveis_com_categorias"] > 0:
            continue

        try:
            if ext in (".xlsx", ".xlsm"):
                abas = ler_linhas_xlsx(arq)
            elif ext == ".ods":
                abas = ler_linhas_ods(arq)
            elif ext in (".csv", ".txt"):
                abas = ler_linhas_texto_tabular(arq)
            elif ext == ".pdf":
                abas = ler_linhas_pdf(arq)
            else:
                continue
        except Exception as exc:
            print(f"[AVISO] Falha ao ler dicionário {arq.name}: {exc}")
            continue

        antes = len(dicionario)
        for _, linhas in abas:
            extrair_dicionario_de_linhas(linhas, dicionario)
        if len(dicionario) > antes:
            info["arquivos_lidos"].append(arq.name)

        info["total_variaveis_mapeadas"] = len(dicionario)
        info["total_variaveis_com_categorias"] = sum(1 for v in dicionario.values() if v["valores"])

    return dicionario, info


def buscar_rotulo(val, mapa_valores: dict[str, str]) -> str | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    bruto = str(val).strip()
    if not bruto:
        return None
    if bruto in mapa_valores:
        return mapa_valores[bruto]
    norm = normalizar_codigo(bruto)
    if norm in mapa_valores:
        return mapa_valores[norm]
    up = bruto.upper()
    if up in mapa_valores:
        return mapa_valores[up]
    if norm.isdigit():
        sem_zero = str(int(norm))
        if sem_zero in mapa_valores:
            return mapa_valores[sem_zero]
        com_zero = norm.zfill(2)
        if com_zero in mapa_valores:
            return mapa_valores[com_zero]
    return None


def aplicar_dicionario(
    df_es: pd.DataFrame,
    dicionario: dict[str, dict],
) -> tuple[pd.DataFrame, list[str], dict[str, str]]:
    partes_colunas: list[pd.Series] = []
    colunas_traduzidas: list[str] = []
    descricoes_colunas: dict[str, str] = {}

    for col in df_es.columns:
        serie = df_es[col]
        partes_colunas.append(serie)

        if col in ("EXAME", "RECORTE", "ANO_EXAME"):
            continue

        meta = dicionario.get(col.strip().upper())
        if not meta:
            continue

        if meta["descricao"]:
            descricoes_colunas[col] = meta["descricao"]

        mapa_valores = meta["valores"]
        if not mapa_valores:
            continue

        nome_desc = f"{col}_DESC"
        if nome_desc in df_es.columns:
            continue

        traduzida = serie.map(lambda v, mp=mapa_valores: buscar_rotulo(v, mp))
        if traduzida.notna().any():
            traduzida.name = nome_desc
            partes_colunas.append(traduzida)
            colunas_traduzidas.append(nome_desc)

    df_final = pd.concat(partes_colunas, axis=1)
    return df_final, colunas_traduzidas, descricoes_colunas


# ============================================================
# Leitura em blocos (baixo consumo de RAM) e filtro do ES
# ============================================================

def detectar_formato_csv(caminho: Path) -> tuple[str, str]:
    enc_escolhido = "latin-1"
    primeira_linha = ""
    for enc in ("utf-8-sig", "latin-1"):
        try:
            with open(caminho, "r", encoding=enc) as f:
                for linha in f:
                    if linha.strip():
                        primeira_linha = linha
                        break
            enc_escolhido = enc
            break
        except UnicodeDecodeError:
            continue

    contagens = {sep: primeira_linha.count(sep) for sep in (";", "|", "\t", ",")}
    sep_escolhido = max(contagens, key=contagens.get)
    if contagens[sep_escolhido] == 0:
        sep_escolhido = ";"
    return sep_escolhido, enc_escolhido


def limpar_nomes_colunas(colunas: list[str]) -> list[str]:
    return [str(c).replace("\ufeff", "").strip() for c in colunas]


def encontrar_coluna_prioritaria(colunas: list[str], candidatas: list[str]) -> str | None:
    mapa = {c.strip().upper(): c for c in colunas}
    for cand in candidatas:
        if cand in mapa:
            return mapa[cand]
    return None


def salvar_json_com_limite(caminho_json: Path, payload: dict) -> tuple[str, float, bool, bool]:
    """Salva indentado se leve, compacta se maior que 45 MiB e aplica gzip se >= 95 MiB."""
    caminho_gz = caminho_json.with_suffix(".json.gz")
    compactado = False
    gzipado = False

    with open(caminho_json, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2, allow_nan=False)

    tamanho = caminho_json.stat().st_size
    if tamanho > LIMITE_COMPACTACAO_BYTES:
        compactado = True
        with open(caminho_json, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
        tamanho = caminho_json.stat().st_size

    if tamanho >= LIMITE_GZIP_BYTES:
        gzipado = True
        with open(caminho_json, "rb") as src, gzip.open(caminho_gz, "wb", compresslevel=6) as dst:
            while True:
                bloco = src.read(1024 * 1024)
                if not bloco:
                    break
                dst.write(bloco)
        caminho_json.unlink(missing_ok=True)
        caminho_final = caminho_gz
        tamanho = caminho_final.stat().st_size
    else:
        caminho_gz.unlink(missing_ok=True)
        caminho_final = caminho_json

    tamanho_mib = round(tamanho / (1024 * 1024), 2)
    return caminho_final.name, tamanho_mib, compactado, gzipado


def processar_fonte(fonte: dict, cache_proxies: dict) -> dict:
    agora = datetime.now(timezone.utc).isoformat()
    destino_json = PASTA_SAIDA / f"{fonte['id']}_es_consolidado.json"

    entrada_indice = {
        "id": fonte["id"],
        "exame": fonte["exame"],
        "recorte": fonte["recorte"],
        "ano_exame": fonte["ano"],
        "atualizado_em": agora,
        "status": "ok",
        "arquivo_saida": None,
        "tamanho_mib": 0.0,
        "compactado": False,
        "gzipado": False,
        "url_utilizada": None,
        "estrategia_vencedora": None,
        "total_bases_es": 0,
        "total_arquivos_ignorados": 0,
        "dicionario_info": {},
        "erro": None,
    }

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        zip_local = tmp_path / f"{fonte['id']}.zip"

        url_utilizada, vencedora, historico = baixar_zip_fonte(fonte, zip_local, cache_proxies)
        entrada_indice["url_utilizada"] = url_utilizada
        entrada_indice["estrategia_vencedora"] = vencedora

        pasta_extraida = tmp_path / "extraido"
        arquivos_dados, arquivos_dicionario = extrair_arquivos_pacote(zip_local, pasta_extraida)
        zip_local.unlink(missing_ok=True)

        dicionario_completo, info_dicionario = carregar_dicionario(arquivos_dicionario)
        entrada_indice["dicionario_info"] = info_dicionario

        # 1ª passada (apenas colunas de chave em blocos): coleta CO_CURSO e CO_IES do ES
        metadados_arquivos = []
        cursos_es: set[str] = set()
        ies_es: set[str] = set()

        for arq in arquivos_dados:
            try:
                sep, enc = detectar_formato_csv(arq)
                header_df = pd.read_csv(arq, sep=sep, encoding=enc, nrows=0, dtype=str)
                colunas_orig = list(header_df.columns)
                colunas_limpas = limpar_nomes_colunas(colunas_orig)
                mapa_limpo_para_orig = dict(zip(colunas_limpas, colunas_orig))
            except Exception as exc:
                print(f"[{fonte['id']}] [AVISO] Falha no cabeçalho de {arq.name}: {exc}")
                continue

            col_uf = encontrar_coluna_prioritaria(colunas_limpas, COLS_UF_PRIORIDADE)
            col_curso = encontrar_coluna_prioritaria(colunas_limpas, ["CO_CURSO"])
            col_ies = encontrar_coluna_prioritaria(colunas_limpas, ["CO_IES"])

            if col_uf and col_uf.upper() in COLS_UF_PARA_CHAVES:
                usecols = [mapa_limpo_para_orig[c] for c in (col_uf, col_curso, col_ies) if c]
                for chunk in pd.read_csv(
                    arq, sep=sep, encoding=enc, dtype=str,
                    usecols=usecols, chunksize=TAMANHO_BLOCO_CSV,
                    low_memory=False, on_bad_lines="skip",
                ):
                    chunk.columns = limpar_nomes_colunas(list(chunk.columns))
                    uf_norm = normalizar_serie_codigo(chunk[col_uf]).str.upper()
                    chunk_es = chunk[uf_norm.isin(VALORES_ES)]
                    if col_curso and not chunk_es.empty:
                        vals = normalizar_serie_codigo(chunk_es[col_curso])
                        cursos_es.update(v for v in vals if v)
                    if col_ies and not chunk_es.empty:
                        vals = normalizar_serie_codigo(chunk_es[col_ies])
                        ies_es.update(v for v in vals if v)

            metadados_arquivos.append({
                "arq": arq,
                "sep": sep,
                "enc": enc,
                "colunas_limpas": colunas_limpas,
                "col_uf": col_uf,
                "col_curso": col_curso,
                "col_ies": col_ies,
            })

        # 2ª passada (em blocos): filtra ES, traduz com o dicionário e consolida
        consolidado = {
            "id": fonte["id"],
            "uf": "ES",
            "exame": fonte["exame"],
            "recorte": fonte["recorte"],
            "ano_exame": fonte["ano"],
            "url_utilizada": url_utilizada,
            "atualizado_em": agora,
            "aviso_metodologico": (
                "O Inep ordena arquivos distintos dos microdados por variáveis diferentes "
                "para proteção de dados (LGPD). Cada base permanece separada em 'bases'; "
                "não cruze linhas entre arquivos diferentes pelo índice."
            ),
            "estrategia_vencedora": vencedora,
            "tentativas_download": historico,
            "dicionario_info": info_dicionario,
            "resumo_tabelas": [],
            "arquivos_ignorados_sem_chave_es": [],
            "dicionario": {},
            "bases": {},
        }

        colunas_presentes: set[str] = set()

        for meta in metadados_arquivos:
            arq = meta["arq"]
            col_uf = meta["col_uf"]
            col_curso = meta["col_curso"]
            col_ies = meta["col_ies"]
            nome_limpo = arq.stem.lower().replace(" ", "_")

            if col_uf:
                criterio = f"coluna_uf ({col_uf})"
            elif col_curso and cursos_es:
                criterio = "cruzamento_CO_CURSO_ES"
            elif col_ies and ies_es:
                criterio = "cruzamento_CO_IES_ES"
            else:
                consolidado["arquivos_ignorados_sem_chave_es"].append(arq.name)
                continue

            partes_es: list[pd.DataFrame] = []
            total_bruto_brasil = 0

            for chunk in pd.read_csv(
                arq, sep=meta["sep"], encoding=meta["enc"], dtype=str,
                chunksize=TAMANHO_BLOCO_CSV, low_memory=False, on_bad_lines="skip",
            ):
                total_bruto_brasil += len(chunk)
                chunk.columns = limpar_nomes_colunas(list(chunk.columns))

                if col_uf:
                    mask = normalizar_serie_codigo(chunk[col_uf]).str.upper().isin(VALORES_ES)
                elif col_curso:
                    mask = normalizar_serie_codigo(chunk[col_curso]).isin(cursos_es)
                else:
                    mask = normalizar_serie_codigo(chunk[col_ies]).isin(ies_es)

                filtrado = chunk[mask]
                if not filtrado.empty:
                    partes_es.append(filtrado)

            if partes_es:
                df_es = pd.concat(partes_es, ignore_index=True)
            else:
                df_es = pd.DataFrame(columns=meta["colunas_limpas"])

            colunas_presentes.update(c.upper() for c in df_es.columns)
            df_es.insert(0, "EXAME", fonte["exame"])
            df_es.insert(1, "RECORTE", fonte["recorte"])
            df_es.insert(2, "ANO_EXAME", fonte["ano"])

            df_es, colunas_traduzidas, descricoes_colunas = aplicar_dicionario(df_es, dicionario_completo)
            registros = df_es.astype(object).where(pd.notnull(df_es), None).to_dict(orient="records")

            consolidado["resumo_tabelas"].append({
                "base": nome_limpo,
                "arquivo_original": arq.name,
                "delimitador_detectado": meta["sep"],
                "encoding_detectado": meta["enc"],
                "criterio_filtro": criterio,
                "total_bruto_brasil": total_bruto_brasil,
                "total_es": len(df_es),
                "total_colunas": len(df_es.columns),
                "total_colunas_traduzidas": len(colunas_traduzidas),
            })

            consolidado["bases"][nome_limpo] = {
                "criterio_filtro": criterio,
                "total_bruto_brasil": total_bruto_brasil,
                "total_es": len(df_es),
                "colunas": list(df_es.columns),
                "colunas_traduzidas": colunas_traduzidas,
                "descricao_colunas": descricoes_colunas,
                "dados": registros,
            }

            del partes_es, df_es, registros
            gc.collect()

        consolidado["dicionario"] = {
            var: m for var, m in sorted(dicionario_completo.items()) if var in colunas_presentes
        }

        nome_final, tamanho_mib, compactado, gzipado = salvar_json_com_limite(destino_json, consolidado)
        entrada_indice.update({
            "arquivo_saida": nome_final,
            "tamanho_mib": tamanho_mib,
            "compactado": compactado,
            "gzipado": gzipado,
            "total_bases_es": len(consolidado["bases"]),
            "total_arquivos_ignorados": len(consolidado["arquivos_ignorados_sem_chave_es"]),
        })
        print(
            f"[{fonte['id']}] Concluído: {nome_final} ({tamanho_mib} MiB, "
            f"{len(consolidado['bases'])} bases ES)."
        )

    return entrada_indice


def carregar_indice_anterior() -> dict[str, dict]:
    if not ARQUIVO_INDICE.exists():
        return {}
    try:
        dados = json.loads(ARQUIVO_INDICE.read_text(encoding="utf-8"))
        return {item["id"]: item for item in dados.get("edicoes", []) if "id" in item}
    except Exception:
        return {}


def main():
    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)
    selecao = os.getenv("FONTES_ATIVAS", "").strip()

    if selecao:
        ids_alvo = {x.strip() for x in selecao.split(",") if x.strip()}
        fontes = [f for f in FONTES_MICRODADOS if f["id"] in ids_alvo]
    else:
        fontes = [f for f in FONTES_MICRODADOS if f.get("ativa_por_padrao", True)]

    if not fontes:
        raise SystemExit("Nenhuma fonte válida selecionada em FONTES_ATIVAS.")

    cache_proxies = {"buscado": False, "lista": []}
    edicoes_indice = carregar_indice_anterior()
    sucessos = 0

    for fonte in fontes:
        try:
            res = processar_fonte(fonte, cache_proxies)
            edicoes_indice[fonte["id"]] = res
            sucessos += 1
        except Exception as exc:
            print(f"[{fonte['id']}] ERRO: {exc}")
            anterior = edicoes_indice.get(fonte["id"], {})
            edicoes_indice[fonte["id"]] = {
                **anterior,
                "id": fonte["id"],
                "exame": fonte["exame"],
                "recorte": fonte["recorte"],
                "ano_exame": fonte["ano"],
                "ultima_tentativa_em": datetime.now(timezone.utc).isoformat(),
                "status": "erro",
                "erro": str(exc)[:500],
            }

    indice_final = {
        "uf": "ES",
        "atualizado_em": datetime.now(timezone.utc).isoformat(),
        "total_edicoes_registradas": len(edicoes_indice),
        "edicoes": sorted(
            edicoes_indice.values(),
            key=lambda x: (-(int(x.get("ano_exame") or 0)), x.get("exame", ""), x.get("recorte", "")),
        ),
    }

    with open(ARQUIVO_INDICE, "w", encoding="utf-8") as f:
        json.dump(indice_final, f, ensure_ascii=False, indent=2)

    if sucessos == 0:
        raise SystemExit("[ERRO FATAL] Nenhuma edição pôde ser processada.")


if __name__ == "__main__":
    main()
