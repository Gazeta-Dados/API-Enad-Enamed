import io
import json
import os
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# Adicione ou ajuste os anos/links do Inep conforme forem publicados
FONTES = {
    "enamed_2026": "https://download.inep.gov.br/microdados/microdados_enamed_2026.zip",
    "enade_2025": "https://download.inep.gov.br/microdados/microdados_enade_2025.zip",
    # "enade_2024": "https://download.inep.gov.br/microdados/microdados_enade_2024.zip",
}

PASTA_SAIDA = Path("dados")
COLS_UF = {"CO_UF_CURSO", "CO_UF_IES", "CO_UF", "SG_UF_CURSO", "SG_UF_IES", "SG_UF", "UF"}
VALORES_ES = {"32", "ES", "ESPIRITO SANTO", "ESPÍRITO SANTO"}


def baixar_e_extrair(url: str, destino: Path) -> list[Path]:
    print(f"Baixando {url}...")
    headers = {"User-Agent": "Mozilla/5.0 (compatible; Coletor-INEP-ES/1.0)"}
    resp = requests.get(url, headers=headers, timeout=300, verify=False)
    resp.raise_for_status()

    with zipfile.ZipFile(io.BytesIO(resp.content)) as zf:
        zf.extractall(destino)

    arquivos = []
    for ext in ("*.csv", "*.txt", "*.CSV", "*.TXT"):
        for p in destino.rglob(ext):
            if "__MACOSX" in p.parts or p.name.startswith("."):
                continue
            arquivos.append(p)
    return sorted(arquivos)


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


def encontrar_coluna(df: pd.DataFrame, candidatas: set[str]) -> str | None:
    mapa = {c.strip().upper(): c for c in df.columns}
    for cand in candidatas:
        if cand in mapa:
            return mapa[cand]
    return None


def processar_fonte(nome_fonte: str, url: str) -> dict:
    pasta_fonte = PASTA_SAIDA / nome_fonte
    pasta_fonte.mkdir(parents=True, exist_ok=True)

    resumo = {
        "fonte": nome_fonte,
        "url": url,
        "status": "ok",
        "bases": [],
    }

    with tempfile.TemporaryDirectory() as tmp:
        try:
            arquivos = baixar_e_extrair(url, Path(tmp))
        except Exception as exc:
            print(f"[ERRO] Falha ao baixar {nome_fonte}: {exc}")
            resumo["status"] = f"erro_download: {exc}"
            return resumo

        tabelas = []
        cursos_es: set[str] = set()
        ies_es: set[str] = set()

        # 1ª passada: lê tabelas e coleta CO_CURSO e CO_IES do ES
        for arq in arquivos:
            try:
                df = ler_tabela_inep(arq)
            except Exception as exc:
                print(f"[AVISO] Pulando {arq.name}: {exc}")
                continue

            col_uf = encontrar_coluna(df, COLS_UF)
            col_curso = encontrar_coluna(df, {"CO_CURSO"})
            col_ies = encontrar_coluna(df, {"CO_IES"})

            if col_uf:
                mask_es = df[col_uf].astype(str).str.strip().str.upper().isin(VALORES_ES)
                df_es_tmp = df[mask_es]
                if col_curso:
                    cursos_es.update(df_es_tmp[col_curso].dropna().astype(str).str.strip())
                if col_ies:
                    ies_es.update(df_es_tmp[col_ies].dropna().astype(str).str.strip())

            tabelas.append((arq, df, col_uf, col_curso, col_ies))

        # 2ª passada: aplica o filtro do ES e salva CSV + JSON
        for arq, df, col_uf, col_curso, col_ies in tabelas:
            nome_limpo = arq.stem.lower().replace(" ", "_")
            criterio = None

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
                print(f"[AVISO] {arq.name} sem chave de UF/Curso/IES — ignorado para manter apenas ES.")
                continue

            csv_out = pasta_fonte / f"{nome_limpo}_es_tabular.csv"
            json_out = pasta_fonte / f"{nome_limpo}_es_tabular.json"

            df_es.to_csv(csv_out, sep=";", index=False, encoding="utf-8-sig")

            registros = df_es.where(pd.notnull(df_es), None).to_dict(orient="records")
            payload = {
                "fonte": nome_fonte,
                "base": nome_limpo,
                "uf": "ES",
                "criterio_filtro": criterio,
                "atualizado_em": datetime.now(timezone.utc).isoformat(),
                "total_registros": len(df_es),
                "dados": registros,
            }
            with open(json_out, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)

            resumo["bases"].append({
                "nome": nome_limpo,
                "criterio_filtro": criterio,
                "total_bruto_brasil": len(df),
                "total_es": len(df_es),
                "colunas": list(df.columns),
                "arquivos": [
                    f"{nome_fonte}/{csv_out.name}",
                    f"{nome_fonte}/{json_out.name}",
                ],
            })

    return resumo


def main():
    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)
    selecao = os.getenv("FONTES_ATIVAS", "").strip()
    chaves = [k.strip() for k in selecao.split(",") if k.strip()] if selecao else list(FONTES.keys())

    catalogo = {
        "uf": "ES",
        "atualizado_em": datetime.now(timezone.utc).isoformat(),
        "fontes": [],
    }

    for chave in chaves:
        if chave not in FONTES:
            print(f"[AVISO] Fonte '{chave}' não cadastrada.")
            continue
        catalogo["fontes"].append(processar_fonte(chave, FONTES[chave]))

    with open(PASTA_SAIDA / "catalogo_es.json", "w", encoding="utf-8") as f:
        json.dump(catalogo, f, ensure_ascii=False, indent=2)

    print("Extração ES (Enade + Enamed) concluída.")


if __name__ == "__main__":
    main()
