import os
import re
import csv
import json
import hashlib
import asyncio
from io import BytesIO
from datetime import datetime
from urllib.parse import urljoin

import requests
import openpyxl
from bs4 import BeautifulSoup
from playwright.async_api import async_playwright

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "atualizar")  # 'atualizar' ou 'apenas_tabular'

URL_PIB_TRIMESTRAL = "https://ijsn.es.gov.br/publicacoes/boletins/pib-trimestral"

PASTA_DADOS = "dados"
os.makedirs(PASTA_DADOS, exist_ok=True)

ARQUIVO_BRUTO = os.path.join(PASTA_DADOS, "ijsn_pib_trimestral_bruto.json")
ARQUIVO_TABULAR_JSON = os.path.join(PASTA_DADOS, "ijsn_pib_trimestral_tabular.json")
ARQUIVO_TABULAR_CSV = os.path.join(PASTA_DADOS, "ijsn_pib_trimestral_tabular.csv")

ARQUIVO_VISAO_ES_BR_JSON = os.path.join(PASTA_DADOS, "pib_trimestral_es_brasil.json")
ARQUIVO_VISAO_ES_BR_CSV = os.path.join(PASTA_DADOS, "pib_trimestral_es_brasil.csv")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    )
}

MAPA_ROMANO_TRIM = {"I": "1T", "II": "2T", "III": "3T", "IV": "4T"}
GUIAS_IGNORADAS = {"Capa", "Sumário"} | {f"Planilha{i}" for i in range(7, 16)}

TIPOS_GUIA = {
    "Planilha1": "tabela_volume_pib",
    "Planilha2": "variacao_acumulada_ano_setorial",
    "Planilha3": "variacao_mesmo_tri_ano_anterior_setorial",
    "Planilha4": "variacao_acumulada_4_tri_setorial",
    "Planilha5": "resumo_brasil_es",
    "Planilha6": "pib_nominal_trimestral_es",
    "Valores": "series_graficos",
    "Planilha16": "dicionario_dados",
    "Planilha24": "pib_nominal_anual_es",
    "Planilha25": "indicador_pib_trimestral_es",
}


def limpar_texto(txt):
    if txt is None:
        return ""
    return re.sub(r"\s+", " ", str(txt)).strip()


def normalizar_numero(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 6)
    s = limpar_texto(val)
    if not s:
        return None
    negativo = False
    s_limpo = re.sub(r"[R$\s%]", "", s)
    if re.fullmatch(r"\([\d.,]+\)", s_limpo):
        negativo = True
        s_limpo = s_limpo[1:-1]
    if "," in s_limpo and "." in s_limpo:
        s_limpo = s_limpo.replace(".", "").replace(",", ".")
    elif "," in s_limpo:
        s_limpo = s_limpo.replace(",", ".")
    try:
        num = float(s_limpo)
        if negativo:
            num = -abs(num)
        return round(num, 6)
    except ValueError:
        return None


def carregar_json(caminho, padrao):
    if os.path.exists(caminho):
        with open(caminho, "r", encoding="utf-8") as f:
            return json.load(f)
    return padrao


def salvar_json(caminho, dados):
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def salvar_csv(caminho, registros):
    if not registros:
        return
    colunas = list(registros[0].keys())
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=colunas, delimiter=",")
        writer.writeheader()
        for r in registros:
            writer.writerow({k: ("" if v is None else v) for k, v in r.items()})


def extrair_ano_trimestre(texto):
    t = limpar_texto(texto)
    if not t:
        return None, ""

    m_ano_rom = re.search(r"\b(19\d{2}|20\d{2})[./\-_T\s]+(IV|III|II|I)\b", t, re.I)
    if m_ano_rom:
        return int(m_ano_rom.group(1)), MAPA_ROMANO_TRIM.get(m_ano_rom.group(2).upper(), "")

    m_ano_num = re.search(r"\b(19\d{2}|20\d{2})[./\-_T\s]+([1-4])(?:º|°|T|ºT)?\b", t, re.I)
    if m_ano_num:
        return int(m_ano_num.group(1)), f"{m_ano_num.group(2)}T"

    m_ano = re.search(r"\b(19\d{2}|20\d{2})\b", t)
    ano = int(m_ano.group(1)) if m_ano else None

    trim = ""
    m_num = re.search(r"\b([1-4])\s*(?:º|°)?\s*(?:T(?:rim(?:estre)?)?)\b", t, re.I)
    if m_num:
        trim = f"{m_num.group(1)}T"
    else:
        m_rom = re.search(r"\b(IV|III|II|I)\s*(?:Trim(?:estre)?|T)\b", t, re.I)
        if m_rom:
            trim = MAPA_ROMANO_TRIM.get(m_rom.group(1).upper(), "")

    return ano, trim


def linha_e_rodape_ou_nota(texto):
    t = limpar_texto(texto).lower()
    if not t:
        return True
    prefixos_nota = (
        "elaboração:",
        "fonte:",
        "nota:",
        "notas:",
        "* contas regionais",
        "** indicador",
        "*** indicador",
        "dicionário de dados",
    )
    return any(t.startswith(p) for p in prefixos_nota)


def extrair_links_planilha_trimestral(html):
    soup = BeautifulSoup(html, "html.parser")
    candidatos = []
    vistos = set()

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        full_url = urljoin(URL_PIB_TRIMESTRAL, href)
        if full_url in vistos:
            continue

        container = a.find_parent(["tr", "li", "div", "article", "section"])
        contexto = limpar_texto(container.get_text(" | ", strip=True)) if container else ""
        titulo_link = limpar_texto(a.get_text(" ", strip=True))
        texto_combinado = f"{titulo_link} {contexto}".lower()

        eh_planilha = (
            re.search(r"\.(xlsx|xls)(\?|#|$)", full_url.lower()) is not None
            or re.search(r"\b(xlsx|xls|excel)\b", texto_combinado) is not None
        )
        eh_pdf_ppt = re.search(r"\.(pdf|pptx|ppt)(\?|#|$)", full_url.lower()) is not None

        if eh_planilha and not eh_pdf_ppt:
            vistos.add(full_url)
            m_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", contexto)
            dt_pub = datetime.min
            if m_data:
                try:
                    dt_pub = datetime.strptime(m_data.group(1), "%d/%m/%Y")
                except ValueError:
                    dt_pub = datetime.min

            candidatos.append({
                "url": full_url,
                "titulo": titulo_link or contexto[:140],
                "contexto": contexto[:350],
                "data_publicacao": m_data.group(1) if m_data else "",
                "dt_pub": dt_pub,
            })

    candidatos.sort(key=lambda x: x["dt_pub"], reverse=True)
    for c in candidatos:
        c.pop("dt_pub", None)
    return candidatos


async def localizar_planilha_pib_trimestral():
    candidatos = []
    try:
        resp = requests.get(URL_PIB_TRIMESTRAL, headers=HEADERS_HTTP, timeout=30)
        if resp.status_code == 200 and len(resp.text) > 1000:
            candidatos = extrair_links_planilha_trimestral(resp.text)
    except Exception as e:
        print(f"   [AVISO] Falha HTTP direta em PIB Trimestral: {e}")

    if not candidatos:
        async with async_playwright() as p:
            browser = await p.chromium.launch(
                headless=True,
                args=["--disable-blink-features=AutomationControlled", "--no-sandbox"],
            )
            page = await browser.new_page(locale="pt-BR")
            try:
                await page.goto(URL_PIB_TRIMESTRAL, wait_until="networkidle", timeout=60000)
                await asyncio.sleep(3.0)
                candidatos = extrair_links_planilha_trimestral(await page.content())
            finally:
                await browser.close()

    if not candidatos:
        raise RuntimeError("Não foi possível localizar a planilha Excel do PIB Trimestral no portal do IJSN.")

    return candidatos[0]


def ler_todas_as_guias(conteudo_bytes, url_arquivo):
    ext = os.path.splitext(url_arquivo.split("?")[0].lower())[1]
    guias = {}

    if ext == ".xls":
        import pandas as pd
        excel_dict = pd.read_excel(BytesIO(conteudo_bytes), sheet_name=None, header=None)
        for nome_guia, df in excel_dict.items():
            linhas = []
            for _, row in df.iterrows():
                valores = [
                    v.strftime("%Y-%m-%d") if isinstance(v, datetime) else (None if pd.isna(v) else v)
                    for v in row.tolist()
                ]
                if any(v is not None and limpar_texto(v) != "" for v in valores):
                    linhas.append(valores)
            guias[str(nome_guia)] = linhas
        return guias

    wb = openpyxl.load_workbook(BytesIO(conteudo_bytes), data_only=True, read_only=True)
    for nome_guia in wb.sheetnames:
        ws = wb[nome_guia]
        linhas = []
        for row in ws.iter_rows(values_only=True):
            valores = [
                v.strftime("%Y-%m-%d") if isinstance(v, datetime) else v
                for v in row
            ]
            if any(v is not None and limpar_texto(v) != "" for v in valores):
                linhas.append(valores)
        guias[nome_guia] = linhas
    wb.close()
    return guias


def construir_cabecalho_coluna(linhas, c_idx, primeira_num):
    inicio_cab = max(0, primeira_num - 3)
    partes_periodo = []
    partes_desc = []

    for r_idx in range(inicio_cab, primeira_num):
        if c_idx >= len(linhas[r_idx]):
            continue
        t = limpar_texto(linhas[r_idx][c_idx])
        if not t or linha_e_rodape_ou_nota(t):
            continue
        if re.search(r"\b(19\d{2}|20\d{2})[./\-_T\s]+(IV|III|II|I|[1-4])\b", t, re.I):
            if t not in partes_periodo:
                partes_periodo.append(t)
        elif t not in partes_desc:
            partes_desc.append(t)

    if partes_periodo:
        periodo_limpo = partes_periodo[-1]
        if partes_desc:
            return f"{partes_desc[-1]} | {periodo_limpo}"
        return periodo_limpo

    if partes_desc:
        return " | ".join(partes_desc)
    return f"Coluna_{c_idx + 1}"


def extrair_tabular_trimestral(doc_bruto):
    registros = []
    data_pub = doc_bruto.get("data_publicacao", "")
    arquivo_origem = doc_bruto.get("titulo", "")
    url_arquivo = doc_bruto.get("url", "")

    for idx_guia, (nome_guia, linhas) in enumerate(doc_bruto.get("guias", {}).items(), start=1):
        if nome_guia in GUIAS_IGNORADAS or not linhas:
            continue

        tipo_guia = TIPOS_GUIA.get(nome_guia, "outros")
        max_cols = max((len(r) for r in linhas), default=0)
        if max_cols == 0:
            continue

        primeira_num = len(linhas)
        for i, r in enumerate(linhas):
            if any(normalizar_numero(c) is not None for c in r[1:]):
                primeira_num = i
                break

        cabecalhos = {
            c_idx: construir_cabecalho_coluna(linhas, c_idx, primeira_num)
            for c_idx in range(max_cols)
        }

        for r_idx, row in enumerate(linhas):
            rotulos = []
            for c_idx in range(min(len(row), max_cols)):
                val = row[c_idx]
                txt = limpar_texto(val)
                if txt and normalizar_numero(val) is None and txt not in rotulos:
                    rotulos.append(txt)
                elif rotulos:
                    break

            rotulo_linha = " | ".join(rotulos) if rotulos else f"Linha_{r_idx + 1}"
            if linha_e_rodape_ou_nota(rotulo_linha):
                continue

            ano_linha, trim_linha = extrair_ano_trimestre(rotulo_linha)

            for c_idx, val in enumerate(row):
                num_val = normalizar_numero(val)
                if num_val is None:
                    continue

                col_cab = cabecalhos.get(c_idx, f"Coluna_{c_idx + 1}")
                ano_col, trim_col = extrair_ano_trimestre(col_cab)

                if ano_col and limpar_texto(val) == str(ano_col) and r_idx < primeira_num:
                    continue

                ano_final = ano_col or ano_linha
                trim_final = trim_col or trim_linha
                competencia = (
                    f"{ano_final}-{trim_final}"
                    if (ano_final and trim_final)
                    else (str(ano_final) if ano_final else trim_final)
                )

                registros.append({
                    "data_publicacao": data_pub,
                    "arquivo_origem": arquivo_origem,
                    "url_arquivo": url_arquivo,
                    "guia_ordem": idx_guia,
                    "guia": nome_guia,
                    "tipo_guia": tipo_guia,
                    "linha_excel": r_idx + 1,
                    "coluna_excel": c_idx + 1,
                    "indicador_ou_atividade": rotulo_linha,
                    "cabecalho_coluna": col_cab,
                    "ano": ano_final,
                    "trimestre": trim_final,
                    "competencia": competencia,
                    "valor_bruto": limpar_texto(val),
                    "valor_numerico": num_val,
                })

    return registros


def chave_registro_trimestral(reg):
    return (
        limpar_texto(reg.get("guia")),
        limpar_texto(reg.get("indicador_ou_atividade")),
        limpar_texto(reg.get("cabecalho_coluna")),
        str(reg.get("ano") or ""),
        limpar_texto(reg.get("trimestre")),
    )


def mesclar_tabular_preservando_historico(registros_novos):
    existentes = carregar_json(ARQUIVO_TABULAR_JSON, [])
    mapa = {}

    for r in existentes:
        mapa[chave_registro_trimestral(r)] = r

    for r in registros_novos:
        mapa[chave_registro_trimestral(r)] = r

    consolidado = list(mapa.values())
    consolidado.sort(
        key=lambda x: (
            x.get("guia_ordem") or 999,
            x.get("ano") or 0,
            x.get("trimestre") or "",
            x.get("linha_excel") or 0,
            x.get("coluna_excel") or 0,
        )
    )
    return consolidado


def gerar_visao_es_brasil_trimestral(doc_bruto):
    """Gera arquivo derivado enxuto (uma linha por trimestre) comparando ES e Brasil."""
    guias = doc_bruto.get("guias", {})
    por_comp = {}

    def get_row(ano, trim):
        comp = f"{ano}-{trim}"
        return por_comp.setdefault(
            comp,
            {
                "ano": ano,
                "trimestre": trim,
                "competencia": comp,
                "var_trim_sazonal_es_pct": None,
                "var_interanual_es_pct": None,
                "var_interanual_br_pct": None,
                "var_acum_ano_es_pct": None,
                "var_acum_ano_br_pct": None,
                "var_acum_4_tri_es_pct": None,
                "var_acum_4_tri_br_pct": None,
                "pib_nominal_trimestral_es_bi": None,
                "pib_nominal_acum_4_tri_es_bi": None,
            },
        )

    # Planilha1: ajuste sazonal do ES (última linha de dados)
    p1 = guias.get("Planilha1", [])
    if len(p1) >= 2:
        header_p1 = p1[1]
        for r in p1[2:]:
            rot = limpar_texto(r[1] if len(r) > 1 else "").lower()
            if "ajuste para sazonalidade" in rot:
                for c_idx in range(2, len(r)):
                    if c_idx < len(header_p1):
                        ano, trim = extrair_ano_trimestre(header_p1[c_idx])
                        val = normalizar_numero(r[c_idx])
                        if ano and trim and val is not None:
                            get_row(ano, trim)["var_trim_sazonal_es_pct"] = val

    # Planilha2 (acumulado ano), Planilha3 (interanual), Planilha4 (4 trimestres) -> col 5 = PIB ES, col 9 = PIB BR
    mapa_planilhas = {
        "Planilha2": ("var_acum_ano_es_pct", "var_acum_ano_br_pct"),
        "Planilha3": ("var_interanual_es_pct", "var_interanual_br_pct"),
        "Planilha4": ("var_acum_4_tri_es_pct", "var_acum_4_tri_br_pct"),
    }
    for nome_p, (col_es, col_br) in mapa_planilhas.items():
        for r in guias.get(nome_p, []):
            per = limpar_texto(r[1] if len(r) > 1 else "")
            ano, trim = extrair_ano_trimestre(per)
            if ano and trim:
                v_es = normalizar_numero(r[5]) if len(r) > 5 else None
                v_br = normalizar_numero(r[9]) if len(r) > 9 else None
                if v_es is not None:
                    get_row(ano, trim)[col_es] = v_es
                if v_br is not None:
                    get_row(ano, trim)[col_br] = v_br

    # Planilha6: PIB nominal trimestral ES (R$ bilhões)
    for r in guias.get("Planilha6", []):
        per = limpar_texto(r[1] if len(r) > 1 else "")
        ano, trim = extrair_ano_trimestre(per)
        if ano and trim:
            v_tri = normalizar_numero(r[2]) if len(r) > 2 else None
            v_4tri = normalizar_numero(r[3]) if len(r) > 3 else None
            if v_tri is not None:
                get_row(ano, trim)["pib_nominal_trimestral_es_bi"] = v_tri
            if v_4tri is not None:
                get_row(ano, trim)["pib_nominal_acum_4_tri_es_bi"] = v_4tri

    ordenado = [por_comp[k] for k in sorted(por_comp.keys())]
    salvar_json(ARQUIVO_VISAO_ES_BR_JSON, ordenado)
    salvar_csv(ARQUIVO_VISAO_ES_BR_CSV, ordenado)
    print(f"[PIB TRIMESTRAL - VISÃO ES/BR] Gerados {len(ordenado)} trimestres em {ARQUIVO_VISAO_ES_BR_CSV}.")


async def main():
    base_bruta = carregar_json(
        ARQUIVO_BRUTO,
        {
            "ultima_atualizacao": "",
            "ultimo_arquivo": {},
            "historico_arquivos": {},
        },
    )

    if MODO_EXECUCAO == "apenas_tabular":
        ultimo = base_bruta.get("ultimo_arquivo") or {}
        if not ultimo.get("guias") and base_bruta.get("historico_arquivos"):
            ultimo = list(base_bruta["historico_arquivos"].values())[-1]
        novos = extrair_tabular_trimestral(ultimo) if ultimo.get("guias") else []
        consolidado = mesclar_tabular_preservando_historico(novos)
        salvar_json(ARQUIVO_TABULAR_JSON, consolidado)
        salvar_csv(ARQUIVO_TABULAR_CSV, consolidado)
        if ultimo.get("guias"):
            gerar_visao_es_brasil_trimestral(ultimo)
        print(f"[PIB TRIMESTRAL] Tabular regerado com histórico preservado: {len(consolidado)} registros.")
        return

    meta = await localizar_planilha_pib_trimestral()
    resp = requests.get(meta["url"], headers=HEADERS_HTTP, timeout=90)
    resp.raise_for_status()
    conteudo = resp.content
    sha256 = hashlib.sha256(conteudo).hexdigest()

    hist = base_bruta.setdefault("historico_arquivos", {})
    if sha256 in hist and hist[sha256].get("guias"):
        doc_bruto = hist[sha256]
        print(f"[PIB TRIMESTRAL] Planilha sem alterações ({meta['data_publicacao']}). Preservando histórico.")
    else:
        guias = ler_todas_as_guias(conteudo, meta["url"])
        doc_bruto = {
            "coletado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "data_publicacao": meta["data_publicacao"],
            "titulo": meta["titulo"],
            "contexto": meta["contexto"],
            "url": meta["url"],
            "sha256": sha256,
            "total_guias": len(guias),
            "guias": guias,
        }
        hist[sha256] = doc_bruto

    base_bruta["ultima_atualizacao"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    base_bruta["ultimo_arquivo"] = doc_bruto
    salvar_json(ARQUIVO_BRUTO, base_bruta)

    registros_novos = extrair_tabular_trimestral(doc_bruto)
    consolidado = mesclar_tabular_preservando_historico(registros_novos)
    salvar_json(ARQUIVO_TABULAR_JSON, consolidado)
    salvar_csv(ARQUIVO_TABULAR_CSV, consolidado)
    gerar_visao_es_brasil_trimestral(doc_bruto)

    print(
        f"[PIB TRIMESTRAL] Arquivo: {meta['titulo']} ({meta['data_publicacao']}) | "
        f"Guias: {doc_bruto['total_guias']} | Novos/atualizados: {len(registros_novos)} | "
        f"Total tabular: {len(consolidado)}"
    )


if __name__ == "__main__":
    asyncio.run(main())
