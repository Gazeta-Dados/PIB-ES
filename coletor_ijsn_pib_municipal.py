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

URL_PIB_MUNICIPAL = "https://ijsn.es.gov.br/publicacoes/cadernos/pib-municipal"

PASTA_DADOS = "dados"
os.makedirs(PASTA_DADOS, exist_ok=True)

ARQUIVO_BRUTO = os.path.join(PASTA_DADOS, "ijsn_pib_municipal_bruto.json")
ARQUIVO_MUN_JSON = os.path.join(PASTA_DADOS, "ijsn_pib_municipal_tabular.json")
ARQUIVO_MUN_CSV = os.path.join(PASTA_DADOS, "ijsn_pib_municipal_tabular.csv")

ARQUIVO_MICRO_JSON = os.path.join(PASTA_DADOS, "pib_microrregioes_es.json")
ARQUIVO_MICRO_CSV = os.path.join(PASTA_DADOS, "pib_microrregioes_es.csv")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    )
}


def limpar_texto(txt):
    if txt is None:
        return ""
    return re.sub(r"\s+", " ", str(txt)).strip()


def normalizar_numero(val, casas=6):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return round(float(val), casas)
    s = limpar_texto(val)
    if not s or s.lower() in ("(vazio)", "nan", "none", "-"):
        return None
    s_limpo = re.sub(r"[R$\s%]", "", s)
    if "," in s_limpo and "." in s_limpo:
        s_limpo = s_limpo.replace(".", "").replace(",", ".")
    elif "," in s_limpo:
        s_limpo = s_limpo.replace(",", ".")
    try:
        return round(float(s_limpo), casas)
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
    colunas = []
    for r in registros:
        for k in r.keys():
            if k not in colunas:
                colunas.append(k)
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=colunas, delimiter=",", extrasaction="ignore")
        writer.writeheader()
        for r in registros:
            writer.writerow({k: ("" if r.get(k) is None else r.get(k)) for k in colunas})


def extrair_links_planilha_municipal(html):
    soup = BeautifulSoup(html, "html.parser")
    candidatos = []
    vistos = set()

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        full_url = urljoin(URL_PIB_MUNICIPAL, href)
        if full_url in vistos:
            continue

        container = a.find_parent(["tr", "li", "div", "article", "section"])
        contexto = limpar_texto(container.get_text(" | ", strip=True)) if container else ""
        titulo_link = limpar_texto(a.get_text(" ", strip=True))
        texto_combinado = f"{titulo_link} {contexto}".lower()

        eh_excel = (
            re.search(r"\.(xlsx|xls)(\?|#|$)", full_url.lower()) is not None
            or re.search(r"\b(xlsx|xls|excel|base 2010)\b", texto_combinado) is not None
        )
        eh_pdf = re.search(r"\.(pdf|pptx|ppt)(\?|#|$)", full_url.lower()) is not None

        if eh_excel and not eh_pdf:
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


async def localizar_planilha_pib_municipal():
    candidatos = []
    try:
        resp = requests.get(URL_PIB_MUNICIPAL, headers=HEADERS_HTTP, timeout=30)
        if resp.status_code == 200 and len(resp.text) > 1000:
            candidatos = extrair_links_planilha_municipal(resp.text)
    except Exception as e:
        print(f"   [AVISO] Falha HTTP direta em PIB Municipal: {e}")

    if not candidatos:
        async with async_playwright() as p:
            browser = await p.chromium.launch(
                headless=True,
                args=["--disable-blink-features=AutomationControlled", "--no-sandbox"],
            )
            page = await browser.new_page(locale="pt-BR")
            try:
                await page.goto(URL_PIB_MUNICIPAL, wait_until="networkidle", timeout=60000)
                await asyncio.sleep(3.0)
                candidatos = extrair_links_planilha_municipal(await page.content())
            finally:
                await browser.close()

    if not candidatos:
        raise RuntimeError("Não foi possível localizar a planilha Excel do PIB Municipal no portal do IJSN.")

    return candidatos[0]


def ler_todas_as_guias(conteudo_bytes):
    wb = openpyxl.load_workbook(BytesIO(conteudo_bytes), data_only=True, read_only=True)
    guias = {}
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
        guias[limpar_texto(nome_guia)] = linhas
    wb.close()
    return guias


def mapear_participacao_tabela4(linhas_t4):
    """Extrai participação (%) no PIB estadual por (codigo_ibge, ano) e (microrregiao, ano)."""
    part_mun = {}
    part_micro = {}
    if not linhas_t4:
        return part_mun, part_micro

    header_idx = None
    for idx, r in enumerate(linhas_t4):
        if len(r) > 2 and limpar_texto(r[1]).lower().startswith("microrregiões"):
            header_idx = idx
            break
    if header_idx is None:
        return part_mun, part_micro

    anos_cols = {}
    for c_idx, val in enumerate(linhas_t4[header_idx]):
        num = normalizar_numero(val, 0)
        if num and 1990 <= int(num) <= 2100:
            anos_cols[c_idx] = int(num)

    for r in linhas_t4[header_idx + 1:]:
        nome = limpar_texto(r[1] if len(r) > 1 else "")
        if not nome or nome.upper().startswith(("TOTAL", "FONTE:")):
            continue
        cod_ibge_raw = normalizar_numero(r[0] if len(r) > 0 else None, 0)
        cod_ibge = str(int(cod_ibge_raw)) if cod_ibge_raw and int(cod_ibge_raw) > 100000 else ""

        for c_idx, ano in anos_cols.items():
            if c_idx < len(r):
                pct = normalizar_numero(r[c_idx], 6)
                if pct is not None:
                    if cod_ibge:
                        part_mun[(cod_ibge, ano)] = pct
                    else:
                        part_micro[(nome.lower(), ano)] = pct

    return part_mun, part_micro


def mapear_percapita_micro(linhas_pc):
    """Extrai PIB per capita (R$) por (microrregiao, ano) a partir de BASE_percapita."""
    pc_micro = {}
    if not linhas_pc:
        return pc_micro

    header_idx = None
    for idx, r in enumerate(linhas_pc):
        anos_encontrados = [
            int(normalizar_numero(c, 0))
            for c in r
            if normalizar_numero(c, 0) and 1990 <= int(normalizar_numero(c, 0)) <= 2100
        ]
        if len(anos_encontrados) >= 5:
            header_idx = idx
            break
    if header_idx is None:
        return pc_micro

    anos_cols = {}
    for c_idx, val in enumerate(linhas_pc[header_idx]):
        num = normalizar_numero(val, 0)
        if num and 1990 <= int(num) <= 2100:
            anos_cols[c_idx] = int(num)

    micro_atual = ""
    for r in linhas_pc[header_idx + 1:]:
        col0 = limpar_texto(r[0] if len(r) > 0 else "")
        col1 = limpar_texto(r[1] if len(r) > 1 else "")
        if not col0 and not col1:
            continue
        if col1.lower().startswith("total"):
            break

        # Linhas de microrregião têm código numérico (1..10) na coluna 0 e nome na coluna 1
        cod_micro = normalizar_numero(col0, 0)
        if cod_micro is not None and 1 <= int(cod_micro) <= 20 and col1:
            micro_atual = col1.lower()
            for c_idx, ano in anos_cols.items():
                if c_idx < len(r):
                    val_pc = normalizar_numero(r[c_idx], 2)
                    if val_pc is not None:
                        pc_micro[(micro_atual, ano)] = val_pc

    return pc_micro


def processar_tabelas_municipais(doc_bruto):
    guias = doc_bruto.get("guias", {})
    data_pub = doc_bruto.get("data_publicacao", "")
    url_arquivo = doc_bruto.get("url", "")

    part_mun, part_micro = mapear_participacao_tabela4(guias.get("Tabela 4", []))
    pc_micro = mapear_percapita_micro(guias.get("BASE_percapita", []))

    # 1. Processa BASE (78 municípios x todos os anos)
    registros_mun = []
    linhas_base = guias.get("BASE", [])
    header_idx = None
    for idx, r in enumerate(linhas_base):
        if len(r) > 7 and limpar_texto(r[3]) == "Ano de referência":
            header_idx = idx
            break

    if header_idx is not None:
        for r in linhas_base[header_idx + 1:]:
            if len(r) < 20:
                continue
            ano_num = normalizar_numero(r[3], 0)
            cod_mun_num = normalizar_numero(r[6], 0)
            municipio = limpar_texto(r[7])
            if not ano_num or not cod_mun_num or not municipio:
                continue

            ano = int(ano_num)
            cod_ibge = str(int(cod_mun_num))
            microrregiao = limpar_texto(r[12] if len(r) > 12 else "")

            vab_agro_mil = normalizar_numero(r[13], 4)
            vab_ind_mil = normalizar_numero(r[14], 4)
            vab_serv_incl_adm_mil = normalizar_numero(r[15], 4)
            vab_serv_excl_adm_mil = normalizar_numero(r[16], 4)
            vab_adm_pub_mil = normalizar_numero(r[17], 4)
            impostos_liq_mil = normalizar_numero(r[18], 4)
            pib_mil = normalizar_numero(r[19], 4)
            pop = int(normalizar_numero(r[20], 0)) if len(r) > 20 and normalizar_numero(r[20], 0) is not None else None
            pib_per_capita = normalizar_numero(r[21], 2) if len(r) > 21 else None

            pib_mi = round(pib_mil / 1000.0, 6) if pib_mil is not None else None
            part_pct = part_mun.get((cod_ibge, ano))

            registros_mun.append({
                "data_publicacao": data_pub,
                "url_arquivo": url_arquivo,
                "codigo_ibge": cod_ibge,
                "municipio": municipio,
                "regiao_metropolitana": limpar_texto(r[8]) or None,
                "codigo_mesorregiao": str(int(normalizar_numero(r[9], 0))) if normalizar_numero(r[9], 0) else "",
                "mesorregiao": limpar_texto(r[10]),
                "codigo_microrregiao": int(normalizar_numero(r[11], 0)) if normalizar_numero(r[11], 0) else None,
                "microrregiao": microrregiao,
                "ano": ano,
                "pib_mil_rs": pib_mil,
                "pib_mi_rs": pib_mi,
                "participacao_estado_pct": part_pct,
                "populacao": pop,
                "pib_per_capita_rs": pib_per_capita,
                "vab_agropecuaria_mil_rs": vab_agro_mil,
                "vab_industria_mil_rs": vab_ind_mil,
                "vab_servicos_total_mil_rs": vab_serv_incl_adm_mil,
                "vab_servicos_privados_mil_rs": vab_serv_excl_adm_mil,
                "vab_adm_publica_mil_rs": vab_adm_pub_mil,
                "impostos_liquidos_mil_rs": impostos_liq_mil,
            })

    # 2. Processa BASE_Micro (10 microrregiões x todos os anos)
    registros_micro = []
    linhas_micro = guias.get("BASE_Micro", [])
    header_micro_idx = None
    for idx, r in enumerate(linhas_micro):
        if len(r) > 2 and limpar_texto(r[0]) == "Ano de referência":
            header_micro_idx = idx
            break

    if header_micro_idx is not None:
        for r in linhas_micro[header_micro_idx + 1:]:
            if len(r) < 10:
                continue
            ano_str = limpar_texto(r[0])
            if "total" in ano_str.lower():
                continue
            ano_num = normalizar_numero(ano_str, 0)
            cod_micro = normalizar_numero(r[1], 0)
            nome_micro = limpar_texto(r[2])
            if not ano_num or not cod_micro or not nome_micro:
                continue

            ano = int(ano_num)
            pib_mil = normalizar_numero(r[9], 4)
            pib_mi = round(pib_mil / 1000.0, 6) if pib_mil is not None else None

            registros_micro.append({
                "data_publicacao": data_pub,
                "codigo_microrregiao": int(cod_micro),
                "microrregiao": nome_micro,
                "ano": ano,
                "pib_mil_rs": pib_mil,
                "pib_mi_rs": pib_mi,
                "participacao_estado_pct": part_micro.get((nome_micro.lower(), ano)),
                "pib_per_capita_rs": pc_micro.get((nome_micro.lower(), ano)),
                "vab_agropecuaria_mil_rs": normalizar_numero(r[3], 4),
                "vab_industria_mil_rs": normalizar_numero(r[4], 4),
                "vab_servicos_total_mil_rs": normalizar_numero(r[5], 4),
                "vab_servicos_privados_mil_rs": normalizar_numero(r[6], 4),
                "vab_adm_publica_mil_rs": normalizar_numero(r[7], 4),
                "impostos_liquidos_mil_rs": normalizar_numero(r[8], 4),
            })

    return registros_mun, registros_micro


def mesclar_por_chave(caminho_existente, novos, fn_chave, fn_sort):
    existentes = carregar_json(caminho_existente, [])
    mapa = {fn_chave(r): r for r in existentes}
    for r in novos:
        mapa[fn_chave(r)] = r
    consolidado = list(mapa.values())
    consolidado.sort(key=fn_sort)
    return consolidado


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
        novos_mun, novos_micro = processar_tabelas_municipais(ultimo) if ultimo.get("guias") else ([], [])
    else:
        meta = await localizar_planilha_pib_municipal()
        resp = requests.get(meta["url"], headers=HEADERS_HTTP, timeout=90)
        resp.raise_for_status()
        conteudo = resp.content
        sha256 = hashlib.sha256(conteudo).hexdigest()

        hist = base_bruta.setdefault("historico_arquivos", {})
        if sha256 in hist and hist[sha256].get("guias"):
            doc_bruto = hist[sha256]
            print(f"[PIB MUNICIPAL] Planilha sem alterações ({meta['titulo']}). Preservando histórico.")
        else:
            guias = ler_todas_as_guias(conteudo)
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

        novos_mun, novos_micro = processar_tabelas_municipais(doc_bruto)

    consolidado_mun = mesclar_por_chave(
        ARQUIVO_MUN_JSON,
        novos_mun,
        lambda r: (str(r.get("codigo_ibge")), int(r.get("ano") or 0)),
        lambda r: (int(r.get("ano") or 0), str(r.get("codigo_ibge") or "")),
    )
    salvar_json(ARQUIVO_MUN_JSON, consolidado_mun)
    salvar_csv(ARQUIVO_MUN_CSV, consolidado_mun)

    consolidado_micro = mesclar_por_chave(
        ARQUIVO_MICRO_JSON,
        novos_micro,
        lambda r: (int(r.get("codigo_microrregiao") or 0), int(r.get("ano") or 0)),
        lambda r: (int(r.get("ano") or 0), int(r.get("codigo_microrregiao") or 0)),
    )
    salvar_json(ARQUIVO_MICRO_JSON, consolidado_micro)
    salvar_csv(ARQUIVO_MICRO_CSV, consolidado_micro)

    print(
        f"[PIB MUNICIPAL] Municípios: {len(consolidado_mun)} registros ({ARQUIVO_MUN_CSV}) | "
        f"Microrregiões: {len(consolidado_micro)} registros ({ARQUIVO_MICRO_CSV})"
    )


if __name__ == "__main__":
    asyncio.run(main())
