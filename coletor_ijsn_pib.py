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

# Arquivos separados por tema: PIB Trimestral vs. PIB Estadual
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
    if not s or s in ("-", "--", "...", "n.d.", "ND", "X"):
        return None
    s_limpo = re.sub(r"[R$\s%]", "", s)
    if "," in s_limpo and "." in s_limpo:
        s_limpo = s_limpo.replace(".", "").replace(",", ".")
    elif "," in s_limpo:
        s_limpo = s_limpo.replace(",", ".")
    try:
        return round(float(s_limpo), 6)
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

        # Captura contexto da linha da tabela ou container pai
        container = a.find_parent(["tr", "li", "div", "article"])
        contexto = limpar_texto(container.get_text(" | ", strip=True)) if container else texto_link

        eh_planilha = (
            ".xlsx" in low_url
            or ".xls" in low_url
            or "excel" in contexto.lower()
            or "xlsx" in contexto.lower()
            or "xls" in contexto.lower()
        )
        eh_pdf_ou_ppt = low_url.endswith(".pdf") or low_url.endswith(".pptx") or low_url.endswith(".ppt")

        if eh_planilha and not eh_pdf_ou_ppt and full_url not in vistos:
            vistos.add(full_url)
            m_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", contexto)
            m_ano = re.search(r"\b(20\d{2})\b", contexto)
            encontrados.append({
                "url": full_url,
                "titulo": texto_link or contexto[:120],
                "contexto": contexto[:300],
                "data_publicacao": m_data.group(1) if m_data else "",
                "ano_referencia": int(m_ano.group(1)) if m_ano else None,
            })

    return encontrados


async def obter_links_ijsn(tema, url_pagina):
    print(f"=== Buscando links em {tema}: {url_pagina} ===")
    links = []

    # Tentativa 1: requisição HTTP direta
    try:
        resp = requests.get(url_pagina, headers=HEADERS_HTTP, timeout=30)
        if resp.status_code == 200 and len(resp.text) > 1000:
            links = extrair_links_planilhas_html(resp.text, url_pagina)
    except Exception as e:
        print(f"   [AVISO] Falha HTTP direta em {tema}: {e}")

    # Tentativa 2: Playwright caso a página exija JS ou expanda tabelas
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
    """Lê todas as abas de um .xlsx (ou converte .xls se necessário) em estrutura serializável."""
    wb = openpyxl.load_workbook(BytesIO(conteudo_bytes), data_only=True, read_only=True)
    abas = {}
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
    resp = requests.get(url, headers=HEADERS_HTTP, timeout=60)
    resp.raise_for_status()
    conteudo = resp.content
    sha256 = hashlib.sha256(conteudo).hexdigest()

    nome_limpo = re.sub(r"[^a-zA-Z0-9._-]", "_", os.path.basename(url.split("?")[0]))
    if not nome_limpo.lower().endswith((".xlsx", ".xls")):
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


def detectar_cabecalho_e_normalizar(tema, doc_planilha):
    """Converte abas de planilhas do IJSN em linhas tabulares padronizadas."""
    registros = []
    titulo_arq = doc_planilha.get("titulo", "")
    data_pub = doc_planilha.get("data_publicacao", "")
    ano_ref = doc_planilha.get("ano_referencia")

    for nome_aba, linhas in doc_planilha.get("abas", {}).items():
        aba_low = nome_aba.lower()
        if any(p in aba_low for p in ("índice", "indice", "capa", "nota", "sumário", "sumario")):
            continue

        # Localiza a linha de cabeçalho que contém anos (2002..2030) ou trimestres (1T, I Trim, etc.)
        idx_header = None
        colunas_periodo = {}

        for i, row in enumerate(linhas[:25]):
            matches_periodo = {}
            for c_idx, cell in enumerate(row):
                txt = limpar_texto(cell)
                if re.fullmatch(r"(19\d{2}|20\d{2})", txt):
                    matches_periodo[c_idx] = txt
                elif re.search(r"\b([1-4]\s*[º°]?\s*T(rim)?|[I|V]{1,3}\s*Trim)", txt, re.I):
                    matches_periodo[c_idx] = txt
            if len(matches_periodo) >= 3:
                idx_header = i
                colunas_periodo = matches_periodo
                break

        if idx_header is None:
            continue

        # Identifica unidade/descrição nas linhas acima do cabeçalho
        titulo_tabela = " | ".join(
            limpar_texto(r[0]) for r in linhas[:idx_header] if r and limpar_texto(r[0])
        )[:220]

        for row in linhas[idx_header + 1:]:
            if not row:
                continue
            desc = limpar_texto(row[0]) if len(row) > 0 else ""
            if not desc and len(row) > 1:
                desc = limpar_texto(row[1])
            if not desc or desc.lower().startswith(("fonte:", "elaboração:", "nota:")):
                continue

            for c_idx, periodo_label in colunas_periodo.items():
                if c_idx >= len(row):
                    continue
                val_num = normalizar_numero(row[c_idx])
                if val_num is None:
                    continue

                m_ano = re.search(r"(19\d{2}|20\d{2})", periodo_label)
                m_trim = re.search(r"([1-4])\s*[º°]?\s*T|^(I{1,3}|IV)\b", periodo_label, re.I)
                trim_str = ""
                if m_trim:
                    mapa_rom = {"I": "1T", "II": "2T", "III": "3T", "IV": "4T"}
                    g1 = m_trim.group(1)
                    g2 = (m_trim.group(2) or "").upper()
                    trim_str = f"{g1}T" if g1 else mapa_rom.get(g2, periodo_label)

                reg = {
                    "tema": tema,
                    "ano_edicao": ano_ref,
                    "data_publicacao": data_pub,
                    "arquivo_origem": titulo_arq,
                    "aba": nome_aba,
                    "titulo_tabela": titulo_tabela,
                    "indicador_ou_atividade": desc,
                    "periodo": periodo_label,
                    "ano": int(m_ano.group(1)) if m_ano else ano_ref,
                }
                if tema == "pib_trimestral":
                    reg["trimestre"] = trim_str or periodo_label
                reg["valor"] = val_num
                registros.append(reg)

    return registros


def exportar_tabular_tema(tema, base_bruta, caminho_json, caminho_csv):
    todos_registros = []
    # Ordena do mais recente para o mais antigo para priorizar revisões mais novas
    docs = sorted(
        base_bruta.get("arquivos", {}).values(),
        key=lambda d: (d.get("ano_referencia") or 0, d.get("data_publicacao") or ""),
        reverse=True,
    )
    for doc in docs:
        todos_registros.extend(detectar_cabecalho_e_normalizar(tema, doc))

    with open(caminho_json, "w", encoding="utf-8") as f:
        json.dump(todos_registros, f, ensure_ascii=False, indent=2)
    salvar_csv(caminho_csv, todos_registros)
    print(f"[TABULAR IJSN] {tema}: {len(todos_registros)} registros exportados.")


async def atualizar_tema(tema, url_pagina, caminho_bruto, caminho_tab_json, caminho_tab_csv):
    base_bruta = carregar_json(caminho_bruto, {"ultima_atualizacao": "", "arquivos": {}})

    if MODO_EXECUCAO == "apenas_tabular":
        exportar_tabular_tema(tema, base_bruta, caminho_tab_json, caminho_tab_csv)
        return

    links = await obter_links_ijsn(tema, url_pagina)
    if MODO_EXECUCAO != "historico_completo" and tema == "pib_estadual" and len(links) > 4:
        # No modo atualizar padrão, pega as 2 edições mais recentes do PIB Estadual (ex.: 2024 e 2023)
        links = sorted(links, key=lambda x: x.get("ano_referencia") or 0, reverse=True)[:4]

    pasta_tema = os.path.join(PASTA_PLANILHAS, tema)
    os.makedirs(pasta_tema, exist_ok=True)

    for item in links:
        url = item["url"]
        existente = base_bruta["arquivos"].get(url)
        if existente and existente.get("data_publicacao") == item.get("data_publicacao") and item.get("data_publicacao"):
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
