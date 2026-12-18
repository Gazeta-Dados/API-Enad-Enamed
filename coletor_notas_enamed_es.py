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
import requests
import urllib3
from curl_cffi import requests as cffi_requests
from playwright.sync_api import sync_playwright

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

FONTES_PLANILHAS = [
    {
        "id": "enade_bacharelado_cst_2025",
        "exame": "ENADE",
        "recorte": "bacharelado_cst",
        "ano": 2025,
        "url": "https://download.inep.gov.br/educacao_superior/indicadores/resultados/2025/planilha_de_divulgacao_conceito_enade_bacharelados_e_tecnologos_2025.xlsx",
        "referer": "https://www.gov.br/inep/pt-br/areas-de-atuacao/avaliacao-e-exames-educacionais/enade/resultados/2025",
        "arquivo_local": Path("entrada/planilha_de_divulgacao_conceito_enade_bacharelados_e_tecnologos_2025.xlsx"),
    },
    {
        "id": "enade_licenciaturas_2025",
        "exame": "ENADE",
        "recorte": "licenciaturas",
        "ano": 2025,
        "url": "https://download.inep.gov.br/educacao_superior/indicadores/resultados/2025/conceito_enade_licenciaturas.xlsx",
        "referer": "https://www.gov.br/inep/pt-br/areas-de-atuacao/avaliacao-e-exames-educacionais/enade-das-licenciaturas/resultados",
        "arquivo_local": Path("entrada/conceito_enade_licenciaturas.xlsx"),
    },
    {
        "id": "enade_medicina_2025",
        "exame": "ENADE",
        "recorte": "medicina",
        "ano": 2025,
        "url": "https://download.inep.gov.br/educacao_superior/indicadores/resultados/2025/conceito_enade_medicina_2025.xlsx",
        "referer": "https://www.gov.br/inep/pt-br/acesso-a-informacao/dados-abertos/indicadores-educacionais/indicadores-de-qualidade-da-educacao-superior/2025",
        "arquivo_local": Path("entrada/conceito_enade_medicina_2025.xlsx"),
    },
    {
        "id": "enamed_medicina_2026",
        "exame": "ENAMED",
        "recorte": "medicina",
        "ano": 2026,
        "url": "https://download.inep.gov.br/educacao_superior/indicadores/resultados/2026/conceito_enamed_2026.xlsx",
        "referer": "https://www.gov.br/inep/pt-br/areas-de-atuacao/avaliacao-e-exames-educacionais/enamed/resultados",
        "arquivo_local": Path("entrada/conceito_enamed_2026.xlsx"),
    },
]

PASTA_SAIDA = Path("dados")
ARQUIVO_SAIDA = PASTA_SAIDA / "enade_enamed_es_notas_escolas.json"
ARQUIVO_ANTIGO = PASTA_SAIDA / "enamed_2026_es_notas_escolas.json"
ARQUIVO_ERRO = PASTA_SAIDA / "ultimo_erro_notas_es.json"

UF_ALVO = "ES"
USER_AGENT_BR = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)


# ============================================================
# Utilitários e validação
# ============================================================

def limpar_texto(valor) -> str:
    if valor is None:
        return ""
    s = str(valor)
    s = re.sub(r"[¹²³⁴⁵⁶⁷⁸⁹⁰*]", "", s)
    nfkd = unicodedata.normalize("NFKD", s)
    sem_acento = "".join(c for c in nfkd if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", sem_acento).strip().lower()


def texto_celula(valor) -> str | None:
    if valor is None:
        return None
    s = re.sub(r"\s+", " ", str(valor)).strip()
    return s if s not in ("", "-", "–") else None


def parse_int(valor) -> int | None:
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, int):
        return valor
    if isinstance(valor, float):
        return None if math.isnan(valor) else int(round(valor))
    s = str(valor).strip()
    if not s:
        return None
    if re.fullmatch(r"-?\d+", s):
        return int(s)
    if re.fullmatch(r"-?\d+\.0+", s):
        return int(float(s))
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+", s):
        return int(s.replace(".", ""))
    return None


def parse_float(valor) -> float | None:
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        if isinstance(valor, float) and math.isnan(valor):
            return None
        return float(valor)
    s = str(valor).strip().replace("%", "").replace(",", ".")
    if s.upper() in ("", "-", "–", "SC", "NA", "N/A", "NAN", "NONE"):
        return None
    try:
        num = float(s)
        return None if math.isnan(num) else num
    except ValueError:
        return None


def validar_xlsx(caminho: Path) -> bool:
    if not caminho.exists() or caminho.stat().st_size < 500:
        return False
    try:
        with open(caminho, "rb") as f:
            if f.read(4) != b"PK\x03\x04":
                return False
        if not zipfile.is_zipfile(caminho):
            return False
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
        wb.close()
        return True
    except Exception:
        return False


def limpar_arquivo(caminho: Path):
    if caminho.exists():
        caminho.unlink(missing_ok=True)


# ============================================================
# Download em cascata anti-bloqueio
# ============================================================

def tentar_local(arquivo_local: Path, destino: Path):
    if not arquivo_local.exists():
        raise FileNotFoundError(f"Arquivo não encontrado em {arquivo_local}")
    if not validar_xlsx(arquivo_local):
        raise ValueError(f"{arquivo_local} existe, mas não é um XLSX válido.")
    destino.write_bytes(arquivo_local.read_bytes())


def tentar_curl_cffi(url: str, referer: str, destino: Path, proxy: str | None = None):
    headers = {
        "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": referer,
        "Accept": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/octet-stream,*/*;q=0.8",
    }
    proxies = {"http": proxy, "https": proxy} if proxy else None
    with cffi_requests.Session(impersonate="chrome", verify=False) as s:
        with s.stream("GET", url, headers=headers, proxies=proxies, timeout=120) as r:
            if r.status_code != 200:
                raise RuntimeError(f"HTTP {r.status_code}")
            with open(destino, "wb") as f:
                for chunk in r.iter_content():
                    if chunk:
                        f.write(chunk)

    if not validar_xlsx(destino):
        limpar_arquivo(destino)
        raise RuntimeError("Resposta não é um XLSX válido (possível bloqueio HTML).")


def tentar_curl_cli(url: str, referer: str, destino: Path, proxy: str | None = None, max_time: int = 120):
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

    if not validar_xlsx(destino):
        limpar_arquivo(destino)
        raise RuntimeError("Arquivo baixado não passou na validação XLSX.")


def tentar_playwright(url: str, referer: str, destino: Path, proxy: str | None = None):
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
                page.goto(referer, wait_until="domcontentloaded", timeout=45000)
                page.wait_for_timeout(1500)
            except Exception as exc:
                print(f"[AVISO] Página de referer não abriu totalmente: {exc}")

            with page.expect_download(timeout=120000) as dl_info:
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

    if not validar_xlsx(destino):
        limpar_arquivo(destino)
        raise RuntimeError("Download via Playwright não é um XLSX válido.")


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


def baixar_em_cascata(fonte: dict, destino: Path, cache_proxies: list[str]) -> tuple[str, list[dict]]:
    historico: list[dict] = []
    url = fonte["url"]
    referer = fonte["referer"]
    arquivo_local = fonte["arquivo_local"]

    estrategias_diretas = [
        ("local_ou_release", lambda: tentar_local(arquivo_local, destino)),
        ("curl_cffi_chrome", lambda: tentar_curl_cffi(url, referer, destino)),
        ("curl_http11_ptbr", lambda: tentar_curl_cli(url, referer, destino)),
        ("playwright_ptbr", lambda: tentar_playwright(url, referer, destino)),
    ]

    for nome, fn in estrategias_diretas:
        print(f"[{fonte['id']}] Tentativa {nome}...")
        try:
            fn()
            historico.append({"estrategia": nome, "status": "ok"})
            return nome, historico
        except Exception as exc:
            print(f"[{fonte['id']}] Falhou {nome}: {exc}")
            historico.append({"estrategia": nome, "status": "erro", "detalhe": str(exc)[:250]})

    for idx, proxy in enumerate(cache_proxies, start=1):
        mascara = proxy.split("@")[-1]
        nome = f"proxy_br_{idx} ({mascara})"
        print(f"[{fonte['id']}] Tentativa {nome}...")
        try:
            tentar_curl_cffi(url, referer, destino, proxy=proxy)
            historico.append({"estrategia": nome, "status": "ok"})
            return nome, historico
        except Exception as exc_cffi:
            try:
                tentar_curl_cli(url, referer, destino, proxy=proxy, max_time=90)
                historico.append({"estrategia": nome, "status": "ok"})
                return nome, historico
            except Exception as exc_curl:
                detalhe = f"cffi: {exc_cffi} | curl: {exc_curl}"[:250]
                historico.append({"estrategia": nome, "status": "erro", "detalhe": detalhe})

    raise RuntimeError("Todas as estratégias de download falharam.")


# ============================================================
# Mapeamento e extração das 4 planilhas oficiais
# ============================================================

def mapear_colunas(header_row: tuple) -> dict[str, int]:
    """Cobre os cabeçalhos reais de Enade Bacharelado/CST 2025, Licenciaturas 2025, Medicina 2025 e Enamed 2026."""
    mapa: dict[str, int] = {}
    for idx, cel in enumerate(header_row):
        h = limpar_texto(cel)
        if not h:
            continue
        if h == "ano":
            mapa["ano"] = idx
        elif "codigo da area" in h:
            mapa["codigo_area"] = idx
        elif "area de avaliacao" in h or h == "avaliacao":
            mapa["area_avaliacao"] = idx
        elif "grau academico" in h:
            mapa["grau_academico"] = idx
        elif "codigo da ies" in h:
            mapa["codigo_ies"] = idx
        elif "nome da ies" in h:
            mapa["nome_ies"] = idx
        elif "sigla da ies" in h:
            mapa["sigla_ies"] = idx
        elif "organizacao academica" in h:
            mapa["organizacao_academica"] = idx
        elif "categoria administrativa" in h:
            mapa["categoria_administrativa"] = idx
        elif "codigo do curso" in h:
            mapa["codigo_curso"] = idx
        elif "modalidade de ensino" in h:
            mapa["modalidade_ensino"] = idx
        elif "codigo do municipio" in h:
            mapa["codigo_municipio"] = idx
        elif "municipio do curso" in h:
            mapa["municipio"] = idx
        elif h == "sigla da uf" or h == "uf":
            mapa["uf"] = idx
        elif "concluintes inscritos" in h:
            mapa["concluintes_inscritos"] = idx
        elif "concluintes participantes" in h:
            mapa["concluintes_participantes"] = idx
        elif "nota bruta" in h:
            mapa["nota_bruta"] = idx
        elif "conceito" in h and "continuo" in h:
            mapa["conceito_continuo"] = idx
        elif "padrao" in h and "total" in h:
            mapa["concluintes_no_padrao"] = idx
        elif "padrao" in h and "percentual" in h:
            mapa["percentual_raw"] = idx
        elif "conceito" in h and "faixa" in h:
            mapa["conceito_faixa"] = idx
        elif "conceito" in h and "conceito_faixa" not in mapa:
            mapa["conceito_faixa"] = idx
        elif h == "cebas":
            mapa["cebas"] = idx
    return mapa


def extrair_escolas_es(caminho_xlsx: Path, fonte: dict) -> tuple[list[dict], int, str]:
    wb = openpyxl.load_workbook(caminho_xlsx, data_only=True, read_only=True)
    try:
        aba_escolhida = None
        linhas_aba = None
        mapa_cols = None

        for nome_aba in wb.sheetnames:
            ws = wb[nome_aba]
            amostra = list(ws.iter_rows(max_row=20, values_only=True))
            for i, row in enumerate(amostra):
                candidato = mapear_colunas(row)
                if "uf" in candidato and "codigo_curso" in candidato:
                    aba_escolhida = nome_aba
                    mapa_cols = candidato
                    linhas_aba = list(ws.iter_rows(min_row=i + 2, values_only=True))
                    break
            if aba_escolhida is not None:
                break

        if aba_escolhida is None or mapa_cols is None:
            raise RuntimeError(f"Cabeçalho não localizado em {fonte['id']}.")

        def pegar(row: tuple, chave: str):
            idx = mapa_cols.get(chave)
            if idx is None or idx >= len(row):
                return None
            return row[idx]

        total_brasil = 0
        cursos_es: list[dict] = []

        for row in linhas_aba:
            if not any(v is not None and str(v).strip() != "" for v in row):
                continue

            uf_val = texto_celula(pegar(row, "uf"))
            cod_curso = parse_int(pegar(row, "codigo_curso"))
            if not uf_val or cod_curso is None:
                continue

            total_brasil += 1
            if uf_val.upper() != UF_ALVO:
                continue

            pct_bruto = parse_float(pegar(row, "percentual_raw"))
            if pct_bruto is None:
                proporcao = None
                percentual = None
            elif pct_bruto <= 1.0:
                proporcao = round(pct_bruto, 4)
                percentual = round(pct_bruto * 100, 1)
            else:
                proporcao = round(pct_bruto / 100, 4)
                percentual = round(pct_bruto, 1)

            nota_bruta_val = parse_float(pegar(row, "nota_bruta"))
            continuo_val = parse_float(pegar(row, "conceito_continuo"))
            faixa_raw = texto_celula(pegar(row, "conceito_faixa"))
            faixa_int = parse_int(pegar(row, "conceito_faixa"))

            cursos_es.append({
                "fonte_id": fonte["id"],
                "exame": fonte["exame"],
                "recorte": fonte["recorte"],
                "ano": parse_int(pegar(row, "ano")) or fonte["ano"],
                "codigo_area": parse_int(pegar(row, "codigo_area")),
                "area_avaliacao": texto_celula(pegar(row, "area_avaliacao")),
                "grau_academico": texto_celula(pegar(row, "grau_academico")),
                "codigo_ies": parse_int(pegar(row, "codigo_ies")),
                "nome_ies": texto_celula(pegar(row, "nome_ies")),
                "sigla_ies": texto_celula(pegar(row, "sigla_ies")),
                "organizacao_academica": texto_celula(pegar(row, "organizacao_academica")),
                "categoria_administrativa": texto_celula(pegar(row, "categoria_administrativa")),
                "codigo_curso": cod_curso,
                "modalidade_ensino": texto_celula(pegar(row, "modalidade_ensino")),
                "codigo_municipio": parse_int(pegar(row, "codigo_municipio")),
                "municipio": texto_celula(pegar(row, "municipio")),
                "uf": uf_val.upper(),
                "concluintes_inscritos": parse_int(pegar(row, "concluintes_inscritos")),
                "concluintes_participantes": parse_int(pegar(row, "concluintes_participantes")),
                "nota_bruta": round(nota_bruta_val, 3) if nota_bruta_val is not None else None,
                "conceito_continuo": round(continuo_val, 3) if continuo_val is not None else None,
                "concluintes_no_padrao": parse_int(pegar(row, "concluintes_no_padrao")),
                "proporcao_concluintes_no_padrao": proporcao,
                "percentual_concluintes_no_padrao": percentual,
                "conceito_faixa": faixa_int,
                "conceito_faixa_status": faixa_raw if (faixa_int is None and faixa_raw) else None,
                "cebas": texto_celula(pegar(row, "cebas")),
            })

        return cursos_es, total_brasil, aba_escolhida
    finally:
        wb.close()


def main():
    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)
    agora = datetime.now(timezone.utc).isoformat()
    cache_proxies: list[str] | None = None

    fontes_status: list[dict] = []
    todas_escolas: list[dict] = []
    sucessos = 0

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)

        for fonte in FONTES_PLANILHAS:
            xlsx_local = tmp_path / f"{fonte['id']}.xlsx"
            info_fonte = {
                "id": fonte["id"],
                "exame": fonte["exame"],
                "recorte": fonte["recorte"],
                "ano": fonte["ano"],
                "url": fonte["url"],
                "status": "ok",
                "estrategia_vencedora": None,
                "aba_lida": None,
                "total_cursos_brasil": 0,
                "total_cursos_es": 0,
                "tentativas_download": [],
            }

            try:
                # Busca proxies brasileiros apenas se alguma fonte direta falhar
                if cache_proxies is None:
                    cache_proxies = []

                try:
                    vencedora, historico = baixar_em_cascata(fonte, xlsx_local, cache_proxies)
                except Exception:
                    if not cache_proxies:
                        cache_proxies = buscar_proxies_br(limite=20)
                        print(f"[PROXIES BR] {len(cache_proxies)} candidato(s) encontrado(s).")
                    if not cache_proxies:
                        raise
                    vencedora, historico = baixar_em_cascata(fonte, xlsx_local, cache_proxies)

                info_fonte["estrategia_vencedora"] = vencedora
                info_fonte["tentativas_download"] = historico

                escolas, total_brasil, aba = extrair_escolas_es(xlsx_local, fonte)
                info_fonte["aba_lida"] = aba
                info_fonte["total_cursos_brasil"] = total_brasil
                info_fonte["total_cursos_es"] = len(escolas)

                todas_escolas.extend(escolas)
                sucessos += 1
                print(f"[{fonte['id']}] OK: {len(escolas)} cursos no ES de {total_brasil} no Brasil.")
            except Exception as exc:
                info_fonte["status"] = f"erro: {exc}"
                print(f"[{fonte['id']}] ERRO: {exc}")

            fontes_status.append(info_fonte)

    if sucessos == 0:
        with open(ARQUIVO_ERRO, "w", encoding="utf-8") as f:
            json.dump({"atualizado_em": agora, "fontes": fontes_status}, f, ensure_ascii=False, indent=2)
        raise SystemExit("[ERRO FATAL] Nenhuma planilha oficial pôde ser baixada/lida.")

    # Ordena: mais recente primeiro, depois exame, faixa, conceito contínuo / percentual, área e sigla
    todas_escolas.sort(
        key=lambda x: (
            -(x["ano"] or 0),
            x["exame"],
            x["recorte"],
            x["conceito_faixa"] is None,
            -(x["conceito_faixa"] or 0),
            x["conceito_continuo"] is None,
            -(x["conceito_continuo"] or 0.0),
            x["percentual_concluintes_no_padrao"] is None,
            -(x["percentual_concluintes_no_padrao"] or 0.0),
            (x["area_avaliacao"] or "").lower(),
            (x["sigla_ies"] or x["nome_ies"] or "").lower(),
        )
    )

    saida = {
        "uf": UF_ALVO,
        "atualizado_em": agora,
        "status": "ok" if sucessos == len(FONTES_PLANILHAS) else "parcial",
        "nota_metodologica": (
            "Consolida as planilhas oficiais de Conceito Enade/Enamed do Inep para o ES. "
            "Bacharelado e CST 2025 traz nota_bruta e conceito_continuo; Licenciaturas 2025, "
            "Medicina 2025 e Enamed 2026 trazem concluintes_no_padrao e percentual_concluintes_no_padrao "
            "(campos inexistentes em cada planilha saem como null). Quando a faixa vier como 'SC', "
            "conceito_faixa sai null e conceito_faixa_status preserva 'SC'. "
            "O Enade 2026 (bacharelados e CST) teve prova em 29/11/2026 e ainda não possui conceito divulgado."
        ),
        "fontes": fontes_status,
        "total_registros_es": len(todas_escolas),
        "escolas": todas_escolas,
    }

    with open(ARQUIVO_SAIDA, "w", encoding="utf-8") as f:
        json.dump(saida, f, ensure_ascii=False, indent=2)

    ARQUIVO_ANTIGO.unlink(missing_ok=True)
    ARQUIVO_ERRO.unlink(missing_ok=True)
    print(f"JSON consolidado salvo em {ARQUIVO_SAIDA} ({len(todas_escolas)} registros no ES, {sucessos}/{len(FONTES_PLANILHAS)} fontes).")


if __name__ == "__main__":
    main()
