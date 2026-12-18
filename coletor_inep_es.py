import json
import math
import os
import re
import subprocess
import tempfile
import unicodedata
import zipfile
from datetime import datetime, timezone
from pathlib import Path

import openpyxl
import pandas as pd
import pdfplumber
import requests
import urllib3
from curl_cffi import requests as cffi_requests
from playwright.sync_api import sync_playwright

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

URL_ZIP = "https://download.inep.gov.br/microdados/microdados_enamed_2026.zip"
PAGINA_REFERER = "https://www.gov.br/inep/pt-br/acesso-a-informacao/dados-abertos/microdados/enamed"
ARQUIVO_FALLBACK_LOCAL = Path("entrada/microdados_enamed_2026.zip")
EXAME_NOME = "ENAMED"
ANO_EXAME = "2026"

PASTA_SAIDA = Path("dados")
ARQUIVO_CONSOLIDADO = PASTA_SAIDA / "enamed_2026_es_consolidado.json"
ARQUIVO_ERRO = PASTA_SAIDA / "ultimo_erro_es.json"
LIMITE_COMPACTACAO_BYTES = 45 * 1024 * 1024  # 45 MiB

# Ordem fixa de prioridade: prefere UF do curso/IES antes de UF da prova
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


# ============================================================
# Download em cascata anti-bloqueio
# ============================================================

def tentar_local(destino: Path):
    if not ARQUIVO_FALLBACK_LOCAL.exists():
        raise FileNotFoundError(f"Arquivo não encontrado em {ARQUIVO_FALLBACK_LOCAL}")
    if not validar_zip(ARQUIVO_FALLBACK_LOCAL):
        raise ValueError("Arquivo local existe, mas não é um ZIP válido.")
    destino.write_bytes(ARQUIVO_FALLBACK_LOCAL.read_bytes())


def tentar_curl_cffi(url: str, destino: Path, proxy: str | None = None):
    headers = {
        "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": PAGINA_REFERER,
        "Accept": "application/zip,application/octet-stream,*/*;q=0.8",
    }
    proxies = {"http": proxy, "https": proxy} if proxy else None
    with cffi_requests.Session(impersonate="chrome", verify=False) as s:
        with s.stream("GET", url, headers=headers, proxies=proxies, timeout=180) as r:
            if r.status_code != 200:
                raise RuntimeError(f"HTTP {r.status_code}")
            with open(destino, "wb") as f:
                for chunk in r.iter_content():
                    if chunk:
                        f.write(chunk)

    if not validar_zip(destino):
        limpar_arquivo(destino)
        raise RuntimeError("Resposta não é um ZIP válido (possível bloqueio HTML).")


def tentar_curl_cli(url: str, destino: Path, proxy: str | None = None, max_time: int = 240):
    cmd = [
        "curl",
        "-L",
        "-k",
        "-f",
        "--http1.1",
        "--connect-timeout", "12",
        "--max-time", str(max_time),
        "--retry", "2" if proxy else "4",
        "--retry-delay", "4",
        "--retry-all-errors",
        "-A", USER_AGENT_BR,
        "-H", "Accept-Language: pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
        "-H", f"Referer: {PAGINA_REFERER}",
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
        raise RuntimeError("Arquivo baixado não passou na validação de assinatura ZIP.")


def tentar_playwright(url: str, destino: Path, proxy: str | None = None):
    proxy_cfg = {"server": proxy} if proxy else None
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, proxy=proxy_cfg)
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
                page.goto(PAGINA_REFERER, wait_until="domcontentloaded", timeout=45000)
                page.wait_for_timeout(1500)
            except Exception as exc:
                print(f"[AVISO] Página de referer não abriu totalmente: {exc}")

            with page.expect_download(timeout=240000) as dl_info:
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


def baixar_em_cascata(url: str, destino: Path) -> tuple[str, list[dict]]:
    historico: list[dict] = []

    estrategias_diretas = [
        ("local_ou_release", lambda: tentar_local(destino)),
        ("curl_cffi_chrome", lambda: tentar_curl_cffi(url, destino)),
        ("curl_http11_ptbr", lambda: tentar_curl_cli(url, destino)),
        ("playwright_ptbr", lambda: tentar_playwright(url, destino)),
    ]

    for nome, fn in estrategias_diretas:
        print(f"[TENTATIVA] {nome}...")
        try:
            fn()
            historico.append({"estrategia": nome, "status": "ok"})
            return nome, historico
        except Exception as exc:
            print(f"[FALHOU] {nome}: {exc}")
            historico.append({"estrategia": nome, "status": "erro", "detalhe": str(exc)[:300]})

    proxies = buscar_proxies_br(limite=20)
    print(f"[PROXIES BR] {len(proxies)} candidato(s) encontrado(s).")
    for idx, proxy in enumerate(proxies, start=1):
        mascara = proxy.split("@")[-1]
        nome = f"proxy_br_{idx} ({mascara})"
        print(f"[TENTATIVA] {nome}...")
        try:
            tentar_curl_cffi(url, destino, proxy=proxy)
            historico.append({"estrategia": nome, "status": "ok"})
            return nome, historico
        except Exception as exc_cffi:
            try:
                tentar_curl_cli(url, destino, proxy=proxy, max_time=90)
                historico.append({"estrategia": nome, "status": "ok"})
                return nome, historico
            except Exception as exc_curl:
                detalhe = f"cffi: {exc_cffi} | curl: {exc_curl}"[:300]
                print(f"[FALHOU] {nome}: {detalhe}")
                historico.append({"estrategia": nome, "status": "erro", "detalhe": detalhe})

    raise RuntimeError("Todas as estratégias de download falharam (veja tentativas_download).")


# ============================================================
# Descoberta e leitura do dicionário de dados
# ============================================================

def extrair_arquivos_pacote(zip_local: Path, pasta_destino: Path) -> tuple[list[Path], list[Path]]:
    with zipfile.ZipFile(zip_local, "r") as zf:
        zf.extractall(pasta_destino)

    arquivos_dados: list[Path] = []
    arquivos_dicionario: list[Path] = []

    pastas_nao_dados = {
        "dicionario", "dicionarios", "documentacao", "inputs",
        "provas", "gabaritos", "questionarios", "notas tecnicas",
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

        # Candidato a dicionário de dados
        if ext in prioridade_ext and (
            any(t in stem_norm for t in termos_dicionario)
            or any("dicion" in part for part in partes_norm)
        ):
            arquivos_dicionario.append(p)

        # Candidato a arquivo de microdados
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
        partes = PADRAO_SPLIT_PONTO_VIRGULA.split(linha)
        linhas_brutas.extend(p.strip() for p in partes if p.strip())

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
                    "descricao da categoria",
                    "descricao das categorias",
                    "descricao do codigo",
                    "descricao valor",
                    "rotulo da categoria",
                    "legenda da categoria",
                    "significado",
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
            # Cobre cabeçalho "CATEGORIAS" mesclado em duas colunas no Excel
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
    col_nome = cols["col_nome"]
    col_desc = cols["col_desc"]
    col_cat_cod = cols["col_cat_cod"]
    col_cat_desc = cols["col_cat_desc"]
    col_cat_unica = cols["col_cat_unica"]

    var_atual: str | None = None

    def get_cel(row: list[str], idx: int | None) -> str:
        if idx is None or idx >= len(row):
            return ""
        return str(row[idx]).strip()

    for row in linhas[idx_header + 1 :]:
        if not any(c.strip() for c in row if c):
            continue

        cel_nome = get_cel(row, col_nome)
        cel_nome_norm = normalizar_texto(cel_nome)

        # Ignora cabeçalhos repetidos no meio da planilha/PDF
        if cel_nome_norm in {"nome", "variavel", "nome da variavel", "nome variavel", "campo"}:
            var_atual = None
            continue

        if cel_nome and PADRAO_VARIAVEL.fullmatch(cel_nome):
            var_atual = cel_nome.upper()
            dicionario.setdefault(var_atual, {"descricao": "", "valores": {}})
        elif cel_nome and not PADRAO_VARIAVEL.fullmatch(cel_nome):
            # Linha de título de seção
            if not any(get_cel(row, c) for c in (col_cat_cod, col_cat_desc, col_cat_unica)):
                var_atual = None
            continue

        if not var_atual:
            continue

        cel_desc = get_cel(row, col_desc)
        if cel_desc and not dicionario[var_atual]["descricao"]:
            dicionario[var_atual]["descricao"] = re.sub(r"\s+", " ", cel_desc).strip()

        txt_cod = get_cel(row, col_cat_cod)
        txt_cat_desc = get_cel(row, col_cat_desc)
        txt_unica = get_cel(row, col_cat_unica)

        if (
            txt_cod
            and txt_cat_desc
            and txt_cod != txt_cat_desc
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
    # read_only=False é obrigatório para popular ws.merged_cells.ranges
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
        for sep in (";", ",", "\t"):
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
        # Evita ler PDF se já extraiu categorias de planilha estruturada
        if ext == ".pdf" and info["total_variaveis_com_categorias"] > 0:
            continue

        print(f"[DICIONÁRIO] Lendo {arq.name}...")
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
        for nome_aba, linhas in abas:
            extrair_dicionario_de_linhas(linhas, dicionario)

        if len(dicionario) > antes:
            info["arquivos_lidos"].append(arq.name)

        info["total_variaveis_mapeadas"] = len(dicionario)
        info["total_variaveis_com_categorias"] = sum(1 for v in dicionario.values() if v["valores"])

    print(
        f"[DICIONÁRIO] {info['total_variaveis_mapeadas']} variáveis "
        f"({info['total_variaveis_com_categorias']} com categorias)."
    )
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

        if col in ("EXAME", "ANO_EXAME"):
            continue

        chave = col.strip().upper()
        meta = dicionario.get(chave)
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
# Leitura e filtragem das tabelas de microdados (ES)
# ============================================================

def ler_tabela_inep(caminho: Path) -> pd.DataFrame:
    for enc in ("latin-1", "utf-8"):
        try:
            return pd.read_csv(
                caminho,
                sep=";",
                encoding=enc,
                dtype=str,
                low_memory=False,
                on_bad_lines="skip",
            )
        except Exception:
            continue
    raise RuntimeError(f"Não foi possível ler {caminho.name}")


def encontrar_coluna_prioritaria(df: pd.DataFrame, candidatas: list[str]) -> str | None:
    mapa = {c.strip().upper(): c for c in df.columns}
    for cand in candidatas:
        if cand in mapa:
            return mapa[cand]
    return None


def limpar_saidas_antigas():
    for padrao in ("*_es_tabular.json", "*_es_tabular.csv"):
        for antigo in PASTA_SAIDA.glob(padrao):
            antigo.unlink(missing_ok=True)
    (PASTA_SAIDA / "catalogo_es.json").unlink(missing_ok=True)


def salvar_consolidado(payload: dict) -> float:
    with open(ARQUIVO_CONSOLIDADO, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2, allow_nan=False)

    tamanho = ARQUIVO_CONSOLIDADO.stat().st_size
    if tamanho > LIMITE_COMPACTACAO_BYTES:
        print(
            f"[AVISO] JSON indentado ficou com {tamanho / (1024 * 1024):.1f} MiB. "
            "Regravando em formato compacto..."
        )
        with open(ARQUIVO_CONSOLIDADO, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
        tamanho = ARQUIVO_CONSOLIDADO.stat().st_size

    tamanho_mib = round(tamanho / (1024 * 1024), 2)
    print(f"[SAÍDA] {ARQUIVO_CONSOLIDADO} ({tamanho_mib} MiB)")
    if tamanho_mib >= 95:
        print("[ALERTA] Arquivo próximo do limite de 100 MiB do GitHub.")
    return tamanho_mib


def main():
    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)
    agora = datetime.now(timezone.utc).isoformat()

    consolidado = {
        "uf": "ES",
        "exame": EXAME_NOME,
        "ano_exame": ANO_EXAME,
        "url": URL_ZIP,
        "atualizado_em": agora,
        "status": "ok",
        "aviso_metodologico": (
            "O Inep ordena arquivos distintos por variáveis diferentes para proteção "
            "de dados (LGPD). Cada base é mantida separada neste consolidado; não faça "
            "cruzamento linha a linha entre tabelas diferentes."
        ),
        "estrategia_vencedora": None,
        "tentativas_download": [],
        "dicionario_info": {},
        "resumo_tabelas": [],
        "dicionario": {},
        "bases": {},
    }

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        zip_local = tmp_path / "microdados_enamed_2026.zip"

        try:
            vencedora, historico = baixar_em_cascata(URL_ZIP, zip_local)
            consolidado["estrategia_vencedora"] = vencedora
            consolidado["tentativas_download"] = historico
        except Exception as exc:
            erro_payload = {
                "atualizado_em": agora,
                "url": URL_ZIP,
                "status": f"erro_download: {exc}",
            }
            with open(ARQUIVO_ERRO, "w", encoding="utf-8") as f:
                json.dump(erro_payload, f, ensure_ascii=False, indent=2)
            raise SystemExit(f"[ERRO FATAL] {exc}")

        pasta_extraida = tmp_path / "extraido"
        arquivos_dados, arquivos_dicionario = extrair_arquivos_pacote(zip_local, pasta_extraida)
        dicionario_completo, info_dicionario = carregar_dicionario(arquivos_dicionario)
        consolidado["dicionario_info"] = info_dicionario

        tabelas = []
        cursos_es: set[str] = set()
        ies_es: set[str] = set()

        # 1ª passada: lê tabelas e coleta chaves do ES a partir da UF do curso/IES
        for arq in arquivos_dados:
            try:
                df = ler_tabela_inep(arq)
            except Exception as exc:
                print(f"[AVISO] Pulando {arq.name}: {exc}")
                continue

            col_uf = encontrar_coluna_prioritaria(df, COLS_UF_PRIORIDADE)
            col_curso = encontrar_coluna_prioritaria(df, ["CO_CURSO"])
            col_ies = encontrar_coluna_prioritaria(df, ["CO_IES"])

            if col_uf and col_uf.strip().upper() in COLS_UF_PARA_CHAVES:
                mask_es = df[col_uf].astype(str).str.strip().str.upper().isin(VALORES_ES)
                df_es_tmp = df[mask_es]
                if col_curso:
                    cursos_es.update(df_es_tmp[col_curso].dropna().astype(str).str.strip())
                if col_ies:
                    ies_es.update(df_es_tmp[col_ies].dropna().astype(str).str.strip())

            tabelas.append((arq, df, col_uf, col_curso, col_ies))

        # 2ª passada: filtra ES, aplica dicionário e adiciona no JSON consolidado
        colunas_presentes: set[str] = set()

        for arq, df, col_uf, col_curso, col_ies in tabelas:
            nome_limpo = arq.stem.lower().replace(" ", "_")

            if col_uf:
                df_es = df[df[col_uf].astype(str).str.strip().str.upper().isin(VALORES_ES)]
                criterio = f"coluna_uf ({col_uf})"
            elif col_curso and cursos_es:
                df_es = df[df[col_curso].astype(str).str.strip().isin(cursos_es)]
                criterio = "cruzamento_CO_CURSO_ES"
            elif col_ies and ies_es:
                df_es = df[df[col_ies].astype(str).str.strip().isin(ies_es)]
                criterio = "cruzamento_CO_IES_ES"
            else:
                print(f"[AVISO] {arq.name} sem chave de UF/Curso/IES — ignorado.")
                continue

            df_es = df_es.copy()
            colunas_presentes.update(c.strip().upper() for c in df_es.columns)

            df_es.insert(0, "EXAME", EXAME_NOME)
            df_es.insert(1, "ANO_EXAME", ANO_EXAME)

            df_es, colunas_traduzidas, descricoes_colunas = aplicar_dicionario(df_es, dicionario_completo)
            registros = df_es.astype(object).where(pd.notnull(df_es), None).to_dict(orient="records")

            consolidado["resumo_tabelas"].append({
                "base": nome_limpo,
                "arquivo_original": arq.name,
                "criterio_filtro": criterio,
                "total_bruto_brasil": len(df),
                "total_es": len(df_es),
                "total_colunas": len(df_es.columns),
                "total_colunas_traduzidas": len(colunas_traduzidas),
            })

            consolidado["bases"][nome_limpo] = {
                "criterio_filtro": criterio,
                "total_bruto_brasil": len(df),
                "total_es": len(df_es),
                "colunas": list(df_es.columns),
                "colunas_traduzidas": colunas_traduzidas,
                "descricao_colunas": descricoes_colunas,
                "dados": registros,
            }

        # Guarda apenas o dicionário das variáveis que existem nas tabelas extraídas
        consolidado["dicionario"] = {
            var: meta
            for var, meta in sorted(dicionario_completo.items())
            if var in colunas_presentes
        }

    salvar_consolidado(consolidado)
    limpar_saidas_antigas()
    ARQUIVO_ERRO.unlink(missing_ok=True)
    print(
        f"Extração consolidada concluída via '{consolidado['estrategia_vencedora']}' "
        f"({len(consolidado['bases'])} bases)."
    )


if __name__ == "__main__":
    main()
