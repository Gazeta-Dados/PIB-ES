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

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "atualizar")  # 'atualizar', 'historico_completo' ou 'apenas_tabular'

PASTA_DADOS = "dados"
PASTA_PLANILHAS = os.path.join(PASTA_DADOS, "planilhas_originais")
os.makedirs(PASTA_DADOS, exist_ok=True)
os.makedirs(PASTA_PLANILHAS, exist_ok=True)

URLS_IJSN = {
    "pib_trimestral": "https://ijsn.es.gov.br/publicacoes/boletins/pib-trimestral",
    "pib_estadual": "https://ijsn.es.gov.br/publicacoes/cadernos/pib-estadual",
}

ARQUIVO_BRUTO_TRIMESTRAL = os.path.join(PASTA_DADOS, "ijsn_pib_trimestral_bruto.json")
ARQUIVO_TABULAR_TRIMESTRAL_JSON = os.path.join(PASTA_DADOS, "ijsn_pib_trimestral_tabular.json")
ARQUIVO_TABULAR_TRIMESTRAL_CSV = os.path.join(PASTA_DADOS, "ijsn_pib_trimestral_tabular.csv")

ARQUIVO_BRUTO_ESTADUAL = os.path.join(PASTA_DADOS, "ijsn_pib_estadual_bruto.json")
ARQUIVO_TABULAR_ESTADUAL_JSON = os.path.join(PASTA_DADOS, "ijsn_pib_estadual_tabular.json")
ARQUIVO_TABULAR_ESTADUAL_CSV = os.path.join(PASTA_DADOS, "ijsn_pib_estadual_tabular.csv")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    )
}


def carregar_json(caminho, padrao):
    if os.path.exists(caminho):
        with open(caminho, "r", encoding="utf-8") as f:
            return json.load(f)
    return padrao


def salvar_json(caminho, dados):
    dados["ultima_atualizacao"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def salvar_csv(caminho, registros):
    if not registros:
        with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow([
                "tema", "ano_edicao", "data_publicacao", "arquivo_origem", "url_arquivo",
                "aba", "linha_excel", "coluna_excel", "rotulo_linha", "cabecalho_coluna",
                "ano", "trimestre", "valor_bruto", "valor_numerico"
            ])
        return
    colunas = list(registros[0].keys())
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=colunas, delimiter=",")
        writer.writeheader()
        for r in registros:
            writer.writerow({k: ("" if v is None else v) for k, v in r.items()})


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
    # Remove moeda/símbolos mas preserva sinal negativo
    s_limpo = re.sub(r"[R$\s%]", "", s)
    # Trata parênteses contábeis como negativo, ex.: (123,45)
    negativo = False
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


def extrair_links_planilhas_html(html, base_url):
    soup = BeautifulSoup(html, "html.parser")
    encontrados = []
    vistos = set()

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        full_url = urljoin(base_url, href)
        low_url = full_url.lower()
        texto_link = limpar_texto(a.get_text(" ", strip=True))

        container = a.find_parent(["tr", "li", "div", "article", "section"])
        contexto = limpar_texto(container.get_text(" | ", strip=True)) if container else texto_link

        eh_planilha = (
            re.search(r"\.(xlsx|xls|ods|csv)(\?|#|$)", low_url) is not None
            or re.search(r"\b(xlsx|xls|excel)\b", contexto.lower()) is not None
        )
        eh_documento_nao_planilha = re.search(r"\.(pdf|pptx|ppt|docx|doc)(\?|#|$)", low_url) is not None

        if eh_planilha and not eh_documento_nao_planilha and full_url not in vistos:
            vistos.add(full_url)
            m_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", contexto)
            m_ano = re.search(r"\b(19\d{2}|20\d{2})\b", f"{texto_link} {contexto}")
            encontrados.append({
                "url": full_url,
                "titulo": texto_link or contexto[:150],
                "contexto": contexto[:400],
                "data_publicacao": m_data.group(1) if m_data else "",
                "ano_referencia": int(m_ano.group(1)) if m_ano else None,
            })

    return encontrados


async def obter_links_ijsn(tema, url_pagina):
    print(f"=== Buscando links em {tema}: {url_pagina} ===")
    links = []

    try:
        resp = requests.get(url_pagina, headers=HEADERS_HTTP, timeout=30)
        if resp.status_code == 200 and len(resp.text) > 1000:
            links = extrair_links_planilhas_html(resp.text, url_pagina)
    except Exception as e:
        print(f"   [AVISO] Falha HTTP direta em {tema}: {e}")

    if not links:
        async with async_playwright() as p:
            browser = await p.chromium.launch(
                headless=True,
                args=["--disable-blink-features=AutomationControlled", "--no-sandbox"],
            )
            page = await browser.new_page(locale="pt-BR")
            try:
                await page.goto(url_pagina, wait_until="networkidle", timeout=60000)
                await asyncio.sleep(3.0)
                html = await page.content()
                links = extrair_links_planilhas_html(html, url_pagina)
            finally:
                await browser.close()

    print(f"   [OK] {tema}: {len(links)} planilhas mapeadas.")
    return links


def ler_planilha_bytes(conteudo_bytes, nome_arquivo):
    """Lê todas as abas de .xlsx ou .xls sem descartar abas nem linhas/colunas."""
    abas = {}
    ext = os.path.splitext(nome_arquivo.lower())[1]

    if ext == ".xls":
        try:
            import xlrd
            wb_xls = xlrd.open_workbook(file_contents=conteudo_bytes)
            for sheet_name in wb_xls.sheet_names():
                ws = wb_xls.sheet_by_name(sheet_name)
                linhas_aba = []
                for r_idx in range(ws.nrows):
                    valores = []
                    for c_idx in range(ws.ncols):
                        cell = ws.cell(r_idx, c_idx)
                        if cell.ctype == xlrd.XL_CELL_DATE:
                            dt = xlrd.xldate_as_datetime(cell.value, wb_xls.datemode)
                            valores.append(dt.strftime("%Y-%m-%d"))
                        elif cell.ctype == xlrd.XL_CELL_EMPTY:
                            valores.append(None)
                        else:
                            valores.append(cell.value)
                    if any(v is not None and limpar_texto(v) != "" for v in valores):
                        linhas_aba.append(valores)
                abas[sheet_name] = linhas_aba
            return abas
        except Exception as e_xls:
            print(f"   [AVISO] Falha ao ler .xls '{nome_arquivo}' com xlrd ({e_xls}), tentando pandas...")
            import pandas as pd
            excel_dict = pd.read_excel(BytesIO(conteudo_bytes), sheet_name=None, header=None)
            for sheet_name, df in excel_dict.items():
                linhas_aba = []
                for _, row in df.iterrows():
                    valores = [None if pd.isna(v) else v for v in row.tolist()]
                    if any(v is not None and limpar_texto(v) != "" for v in valores):
                        linhas_aba.append(valores)
                abas[str(sheet_name)] = linhas_aba
            return abas

    # Padrão .xlsx via openpyxl (preserva todas as abas e células com valores)
    wb = openpyxl.load_workbook(BytesIO(conteudo_bytes), data_only=True, read_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        linhas_aba = []
        for row in ws.iter_rows(values_only=True):
            valores = [
                v.strftime("%Y-%m-%d") if isinstance(v, datetime) else v
                for v in row
            ]
            if any(v is not None and limpar_texto(v) != "" for v in valores):
                linhas_aba.append(valores)
        abas[sheet_name] = linhas_aba
    wb.close()
    return abas


def baixar_e_extrair_planilha(item_link, pasta_tema):
    url = item_link["url"]
    resp = requests.get(url, headers=HEADERS_HTTP, timeout=90)
    resp.raise_for_status()
    conteudo = resp.content
    sha256 = hashlib.sha256(conteudo).hexdigest()

    nome_limpo = re.sub(r"[^a-zA-Z0-9._-]", "_", os.path.basename(url.split("?")[0]))
    if not nome_limpo.lower().endswith((".xlsx", ".xls", ".ods", ".csv")):
        nome_limpo += ".xlsx"

    caminho_local = os.path.join(pasta_tema, nome_limpo)
    with open(caminho_local, "wb") as f:
        f.write(conteudo)

    abas = ler_planilha_bytes(conteudo, nome_limpo)
    return {
        "url": url,
        "arquivo_local": caminho_local,
        "titulo": item_link["titulo"],
        "contexto": item_link["contexto"],
        "data_publicacao": item_link["data_publicacao"],
        "ano_referencia": item_link["ano_referencia"],
        "sha256": sha256,
        "coletado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "abas": abas,
    }


def extrair_linhas_tabulares_completas(tema, doc_planilha):
    """Extrai todas as células numéricas de todas as abas sem descartar linhas/colunas."""
    registros = []
    titulo_arq = doc_planilha.get("titulo", "")
    url_arq = doc_planilha.get("url", "")
    data_pub = doc_planilha.get("data_publicacao", "")
    ano_ref = doc_planilha.get("ano_referencia")

    for nome_aba, linhas in doc_planilha.get("abas", {}).items():
        if not linhas:
            continue

        # Identifica a linha mais provável de cabeçalho de coluna (maior quantidade de colunas não vazias)
        max_cols = max((len(r) for r in linhas), default=0)
        if max_cols == 0:
            continue

        # Monta o cabeçalho de cada coluna combinando textos de cabeçalho acima da primeira linha numérica
        primeira_linha_numerica = len(linhas)
        for idx_r, r in enumerate(linhas):
            if any(normalizar_numero(c) is not None for c in r[1:]):
                primeira_linha_numerica = idx_r
                break

        inicio_cabecalho = max(0, primeira_linha_numerica - 3)
        cabecalhos_col = {}
        for c_idx in range(max_cols):
            partes_col = []
            for r_idx in range(inicio_cabecalho, primeira_linha_numerica):
                if c_idx < len(linhas[r_idx]):
                    t = limpar_texto(linhas[r_idx][c_idx])
                    if t and t not in partes_col and normalizar_numero(t) is None:
                        partes_col.append(t)
                    elif t and re.fullmatch(r"(19\d{2}|20\d{2})", t) and t not in partes_col:
                        partes_col.append(t)
                    elif t and re.search(r"([1-4]\s*[º°]?\s*T|Trim)", t, re.I) and t not in partes_col:
                        partes_col.append(t)
            cabecalhos_col[c_idx] = " | ".join(partes_col) if partes_col else f"Coluna_{c_idx + 1}"

        for r_idx, row in enumerate(linhas):
            # Coleta rótulos textuais à esquerda da linha para preservar hierarquia (ex.: setor + subsetor)
            rotulos_linha = []
            for c_idx in range(min(len(row), max_cols)):
                val = row[c_idx]
                txt = limpar_texto(val)
                if txt and normalizar_numero(val) is None and txt not in rotulos_linha:
                    rotulos_linha.append(txt)
                elif rotulos_linha:
                    # A partir do primeiro dado numérico da linha, para de juntar como rótulo esquerdo
                    break

            rotulo_str = " | ".join(rotulos_linha) if rotulos_linha else f"Linha_{r_idx + 1}"

            for c_idx, val in enumerate(row):
                num_val = normalizar_numero(val)
                if num_val is None:
                    continue

                col_cab = cabecalhos_col.get(c_idx, f"Coluna_{c_idx + 1}")
                m_ano = re.search(r"(19\d{2}|20\d{2})", col_cab) or re.search(r"(19\d{2}|20\d{2})", rotulo_str)
                m_trim = re.search(r"([1-4])\s*[º°]?\s*T|^(I{1,3}|IV)\b", col_cab, re.I)

                trim_str = ""
                if m_trim:
                    mapa_rom = {"I": "1T", "II": "2T", "III": "3T", "IV": "4T"}
                    g1 = m_trim.group(1)
                    g2 = (m_trim.group(2) or "").upper()
                    trim_str = f"{g1}T" if g1 else mapa_rom.get(g2, col_cab)

                reg = {
                    "tema": tema,
                    "ano_edicao": ano_ref,
                    "data_publicacao": data_pub,
                    "arquivo_origem": titulo_arq,
                    "url_arquivo": url_arq,
                    "aba": nome_aba,
                    "linha_excel": r_idx + 1,
                    "coluna_excel": c_idx + 1,
                    "rotulo_linha": rotulo_str,
                    "cabecalho_coluna": col_cab,
                    "ano": int(m_ano.group(1)) if m_ano else ano_ref,
                }
                if tema == "pib_trimestral":
                    reg["trimestre"] = trim_str
                reg["valor_bruto"] = limpar_texto(val)
                reg["valor_numerico"] = num_val
                registros.append(reg)

    return registros


def exportar_tabular_tema(tema, base_bruta, caminho_json, caminho_csv):
    todos_registros = []
    docs = sorted(
        base_bruta.get("arquivos", {}).values(),
        key=lambda d: (d.get("ano_referencia") or 0, d.get("data_publicacao") or ""),
        reverse=True,
    )
    for doc in docs:
        todos_registros.extend(extrair_linhas_tabulares_completas(tema, doc))

    with open(caminho_json, "w", encoding="utf-8") as f:
        json.dump(todos_registros, f, ensure_ascii=False, indent=2)
    salvar_csv(caminho_csv, todos_registros)
    print(f"[TABULAR IJSN] {tema}: {len(todos_registros)} registros completos exportados.")


async def atualizar_tema(tema, url_pagina, caminho_bruto, caminho_tab_json, caminho_tab_csv):
    base_bruta = carregar_json(caminho_bruto, {"ultima_atualizacao": "", "arquivos": {}})

    if MODO_EXECUCAO == "apenas_tabular":
        exportar_tabular_tema(tema, base_bruta, caminho_tab_json, caminho_tab_csv)
        return

    links = await obter_links_ijsn(tema, url_pagina)
    pasta_tema = os.path.join(PASTA_PLANILHAS, tema)
    os.makedirs(pasta_tema, exist_ok=True)

    for item in links:
        url = item["url"]
        existente = base_bruta["arquivos"].get(url)
        if (
            existente
            and existente.get("data_publicacao") == item.get("data_publicacao")
            and item.get("data_publicacao")
            and existente.get("abas")
        ):
            print(f"   -> [CHECKPOINT] Pulando {item['titulo']} ({item['data_publicacao']}) - sem alterações.")
            continue

        try:
            print(f"   -> Baixando e extraindo: {item['titulo']}...")
            doc = baixar_e_extrair_planilha(item, pasta_tema)
            base_bruta["arquivos"][url] = doc
            salvar_json(caminho_bruto, base_bruta)
        except Exception as e:
            print(f"   [ERRO] Falha ao processar {url}: {e}")

    exportar_tabular_tema(tema, base_bruta, caminho_tab_json, caminho_tab_csv)


async def main():
    await atualizar_tema(
        "pib_trimestral",
        URLS_IJSN["pib_trimestral"],
        ARQUIVO_BRUTO_TRIMESTRAL,
        ARQUIVO_TABULAR_TRIMESTRAL_JSON,
        ARQUIVO_TABULAR_TRIMESTRAL_CSV,
    )
    await atualizar_tema(
        "pib_estadual",
        URLS_IJSN["pib_estadual"],
        ARQUIVO_BRUTO_ESTADUAL,
        ARQUIVO_TABULAR_ESTADUAL_JSON,
        ARQUIVO_TABULAR_ESTADUAL_CSV,
    )


if __name__ == "__main__":
    asyncio.run(main())
