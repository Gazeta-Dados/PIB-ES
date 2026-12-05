import os
import re
import csv
import unicodedata
import json
import hashlib
from io import BytesIO
from datetime import datetime
from urllib.parse import urljoin

import requests
import openpyxl
from bs4 import BeautifulSoup

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "atualizar")  # 'atualizar' ou 'apenas_tabular'

URL_PIB_ESTADUAL = "https://ijsn.es.gov.br/publicacoes/cadernos/pib-estadual"

PASTA_DADOS = "dados"
os.makedirs(PASTA_DADOS, exist_ok=True)

ARQUIVO_BRUTO = os.path.join(PASTA_DADOS, "ijsn_pib_estadual_bruto.json")
ARQUIVO_TABULAR_JSON = os.path.join(PASTA_DADOS, "ijsn_pib_estadual_tabular.json")
ARQUIVO_TABULAR_CSV = os.path.join(PASTA_DADOS, "ijsn_pib_estadual_tabular.csv")

ARQUIVO_VISAO_ES_BR_JSON = os.path.join(PASTA_DADOS, "pib_estadual_es_brasil_anual.json")
ARQUIVO_VISAO_ES_BR_CSV = os.path.join(PASTA_DADOS, "pib_estadual_es_brasil_anual.csv")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    )
}

GUIAS_IGNORADAS_PREFIXOS = ("capa", "sumario", "indice", "nota", "metodologia", "glossario", "metadados")


def eh_guia_ignorada(nome):
    g = "".join(c for c in unicodedata.normalize("NFD", str(nome or "")) if unicodedata.category(c) != "Mn").strip().lower()
    return not g or g.startswith(GUIAS_IGNORADAS_PREFIXOS)

TITULOS_GUIAS_PIB_ESTADUAL = {
    "Planilha1": "Resumo dos resultados do PIB do Espírito Santo",
    "Planilha2": "PIB (valores correntes R$ milhões) - Brasil, Regiões e UFs",
    "Planilha3": "Participação (%) das Regiões e UFs no PIB do Brasil",
    "Planilha4": "Série encadeada do volume do PIB (base 2002=100) - Brasil, Regiões e UFs",
    "Planilha5": "Variação (%) real do PIB - Brasil, Regiões e UFs",
    "Planilha6": "Valor Adicionado Bruto (R$ milhões) - Brasil, Regiões e UFs",
    "Planilha7": "PIB per capita (R$) - Brasil, Regiões e UFs",
    "Planilha8": "Série encadeada do volume do VAB do ES por atividades econômicas",
    "Planilha9": "Variação real (%) do VAB do ES por atividade econômica",
    "Planilha10": "Participação (%) das atividades do ES no VAB das atividades do Brasil",
    "Planilha11": "Participação (%) das atividades econômicas no VAB do ES",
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


def extrair_ano_cabecalho(val):
    """Extrai o ano (1990..2100) mesmo se a célula tiver asterisco ou letra (ex: '2022*', '2023p')."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        if float(val).is_integer() and 1990 <= int(val) <= 2100:
            return int(val)
        return None
    s = limpar_texto(val)
    # Aceita '2022', '2022*', '2022p', '2022 (1)', 'Ano 2022', mas rejeita números decimais como '2022,5'
    if re.search(r"\d[.,]\d", s):
        return None
    m = re.fullmatch(r"(?:ano\s*[:\-]?\s*)?(19\d{2}|20\d{2})\s*[*ᵖpP¹²³\(\)\d\s]*", s)
    if m:
        return int(m.group(1))
    return None


def eh_ano_inteiro(val):
    return extrair_ano_cabecalho(val) is not None


def carregar_json(caminho, padrao):
    if os.path.exists(caminho):
        with open(caminho, "r", encoding="utf-8") as f:
            return json.load(f)
    return padrao


def salvar_json(caminho, dados):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def formatar_valor_csv_pt_br(val, col=""):
    """CSV no padrão brasileiro: vírgula decimal, 2 casas; anos e códigos inteiros."""
    if val is None or val == "":
        return ""
    if isinstance(val, bool):
        return "Sim" if val else "Não"
    c = str(col).lower()
    inteiro = any(k in c for k in ("ano", "codigo", "linha_excel", "coluna_excel", "ordem", "trimestre", "populacao"))
    if isinstance(val, (int, float)):
        if inteiro and float(val).is_integer():
            return str(int(val))
        return f"{float(val):.2f}".replace(".", ",")
    return str(val).strip()


def salvar_csv(caminho, registros):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    if not registros:
        return
    colunas = []
    for r in registros:
        for k in r.keys():
            if k not in colunas and k != "valor_bruto":  # texto cru confunde no Excel; fica no JSON
                colunas.append(k)
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=colunas, delimiter=";", extrasaction="ignore")
        writer.writeheader()
        for r in registros:
            writer.writerow({k: formatar_valor_csv_pt_br(r.get(k), k) for k in colunas})


def linha_e_rodape_ou_nota(texto):
    t = limpar_texto(texto).lower()
    if not t:
        return True
    return t.startswith(("fonte:", "elaboração:", "elaboracao:", "nota:", "notas:", "* ", "** "))


def localizar_ultima_planilha_pib_estadual():
    """Localiza a planilha mais recente do PIB Estadual (que já contém toda a série revisada 2002..último ano)."""
    resp = requests.get(URL_PIB_ESTADUAL, headers=HEADERS_HTTP, timeout=30)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")

    candidatos = []
    vistos = set()

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        full_url = urljoin(URL_PIB_ESTADUAL, href)
        if full_url in vistos:
            continue

        container = a.find_parent(["tr", "li", "div", "article", "section"])
        contexto = limpar_texto(container.get_text(" | ", strip=True)) if container else ""
        titulo_link = limpar_texto(a.get_text(" ", strip=True))
        texto_combinado = f"{titulo_link} {contexto}".lower()

        eh_excel = re.search(r"\.(xlsx|xls)(\?|#|$)", full_url.lower()) is not None or "xlsx" in texto_combinado
        eh_pib_estadual = "pib estadual" in texto_combinado or "pib_estadual" in full_url.lower()
        eh_conta_producao = "conta" in texto_combinado and "produ" in texto_combinado

        if eh_excel and eh_pib_estadual and not eh_conta_producao:
            vistos.add(full_url)
            m_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", contexto)
            # Ano de referência só do nome do arquivo/pasta ou do título do link,
            # nunca da data de publicação ("14/11/2025" não é o ano do PIB).
            from urllib.parse import unquote
            caminho_url = unquote(full_url.split("?")[0]).lower()
            m_ano = (re.search(r"(?<!\d)(20\d{2})(?!\d)", caminho_url.rsplit("/", 1)[-1])
                     or re.search(r"(?<!\d)(20\d{2})(?!\d)", titulo_link)
                     or re.search(r"/(20\d{2})/", caminho_url))
            dt_pub = None
            if m_data:
                try:
                    dt_pub = datetime.strptime(m_data.group(1), "%d/%m/%Y")
                except ValueError:
                    dt_pub = None

            candidatos.append({
                "url": full_url,
                "titulo": titulo_link or contexto[:140],
                "contexto": contexto[:350],
                "data_publicacao": m_data.group(1) if m_data else "",
                "dt_pub": dt_pub or datetime.min,
                "ano_edicao": int(m_ano.group(1)) if m_ano else 0,
            })

    if not candidatos:
        raise RuntimeError("Não foi possível localizar a planilha do PIB Estadual na página do IJSN.")

    # Mais nova primeiro: data oficial de publicação, depois ano de referência.
    candidatos.sort(key=lambda x: (x["dt_pub"], x["ano_edicao"]), reverse=True)
    escolhida = candidatos[0]
    escolhida.pop("dt_pub", None)
    return escolhida


def ler_todas_as_guias_xlsx(conteudo_bytes):
    wb = openpyxl.load_workbook(BytesIO(conteudo_bytes), data_only=True, read_only=True)
    guias = {}
    for nome_guia in wb.sheetnames:
        nome_limpo = limpar_texto(nome_guia)
        ws = wb[nome_guia]
        linhas = []
        for row in ws.iter_rows(values_only=True):
            valores = [
                v.strftime("%Y-%m-%d") if isinstance(v, datetime) else v
                for v in row
            ]
            if any(v is not None and limpar_texto(v) != "" for v in valores):
                linhas.append(valores)
        if nome_limpo and linhas:
            guias[nome_limpo] = linhas
    wb.close()
    return guias


def extrair_tabular_de_guia(doc_bruto):
    registros = []
    ano_edicao = doc_bruto.get("ano_edicao")
    data_pub = doc_bruto.get("data_publicacao", "")
    arquivo_origem = doc_bruto.get("titulo", "")
    url_arquivo = doc_bruto.get("url", "")

    for idx_guia, (nome_guia_raw, linhas) in enumerate(doc_bruto.get("guias", {}).items(), start=1):
        nome_guia = limpar_texto(nome_guia_raw)
        if not nome_guia or eh_guia_ignorada(nome_guia) or not linhas:
            continue

        titulo_guia = TITULOS_GUIAS_PIB_ESTADUAL.get(nome_guia, nome_guia)
        max_cols = max((len(r) for r in linhas), default=0)
        if max_cols == 0:
            continue

        # Localiza a linha que contém anos (aceitando sufixos como '2022*', '2023p', etc.)
        linha_anos_idx = None
        for i, r in enumerate(linhas):
            anos_na_linha = [c for c in r if eh_ano_inteiro(c)]
            if len(anos_na_linha) >= 3:
                linha_anos_idx = i
                break

        start_search = (linha_anos_idx + 1) if linha_anos_idx is not None else 0
        primeira_num = len(linhas)
        for i in range(start_search, len(linhas)):
            r = linhas[i]
            if any(normalizar_numero(c) is not None and not eh_ano_inteiro(c) for c in r[1:]):
                primeira_num = i
                break

        ref_cab = linha_anos_idx if linha_anos_idx is not None else primeira_num
        inicio_cab = max(0, ref_cab - 2)
        fim_cab = max(primeira_num, ref_cab + 1)

        cabecalhos = {}
        anos_por_coluna = {}
        for c_idx in range(max_cols):
            partes = []
            ano_col_detectado = None
            for r_idx in range(inicio_cab, fim_cab):
                if r_idx < len(linhas) and c_idx < len(linhas[r_idx]):
                    val_cell = linhas[r_idx][c_idx]
                    ano_c = extrair_ano_cabecalho(val_cell)
                    if ano_c is not None:
                        ano_col_detectado = ano_c
                        t = str(ano_c)
                    else:
                        t = limpar_texto(val_cell)
                    if t and not linha_e_rodape_ou_nota(t) and t not in partes:
                        partes.append(t)
            cabecalhos[c_idx] = " | ".join(partes) if partes else f"Coluna_{c_idx + 1}"
            anos_por_coluna[c_idx] = ano_col_detectado

        for r_idx, row in enumerate(linhas):
            if linha_anos_idx is not None and r_idx <= linha_anos_idx:
                continue

            rotulos = []
            ano_na_linha = None
            for c_idx in range(min(len(row), max_cols)):
                val = row[c_idx]
                txt = limpar_texto(val)
                ano_cel_rot = extrair_ano_cabecalho(val) if c_idx == 0 else None
                if ano_cel_rot is not None and c_idx == 0:
                    ano_na_linha = ano_cel_rot
                    rotulos.append(str(ano_cel_rot))
                elif txt and normalizar_numero(val) is None and txt not in rotulos:
                    rotulos.append(txt)
                elif rotulos:
                    break

            rotulo_linha = " | ".join(rotulos) if rotulos else f"Linha_{r_idx + 1}"
            if linha_e_rodape_ou_nota(rotulo_linha):
                continue

            for c_idx, val in enumerate(row):
                if c_idx == 0 and ano_na_linha is not None:
                    continue

                num_val = normalizar_numero(val)
                if num_val is None:
                    continue

                col_cab = cabecalhos.get(c_idx, f"Coluna_{c_idx + 1}")
                ano_final = anos_por_coluna.get(c_idx) or ano_na_linha
                if ano_final is None:
                    m_ano = re.search(r"\b(19\d{2}|20\d{2})\b", col_cab)
                    if m_ano:
                        ano_final = int(m_ano.group(1))

                # Sem ano válido não é série histórica (ex.: números de seção, notas)
                if ano_final is None or not (1990 <= int(ano_final) <= 2100):
                    continue

                if ano_final and limpar_texto(val) == str(ano_final) and c_idx > 0:
                    continue

                registros.append({
                    "ano_edicao": ano_edicao,
                    "data_publicacao": data_pub,
                    "arquivo_origem": arquivo_origem,
                    "url_arquivo": url_arquivo,
                    "guia_ordem": idx_guia,
                    "guia": nome_guia,
                    "titulo_guia": titulo_guia,
                    "linha_excel": r_idx + 1,
                    "coluna_excel": c_idx + 1,
                    "indicador_ou_atividade": rotulo_linha,
                    "cabecalho_coluna": col_cab,
                    "ano": ano_final,
                    "valor_bruto": limpar_texto(val),
                    "valor_numerico": round(num_val, 4),
                })

    return registros


def chave_registro_estadual(reg):
    # Usa (guia, indicador_ou_atividade, ano) para consolidar séries históricas entre múltiplas edições
    return (
        limpar_texto(reg.get("guia")),
        limpar_texto(reg.get("indicador_ou_atividade")).lower(),
        str(reg.get("ano") or f"col_{reg.get('coluna_excel')}"),
    )


def mesclar_tabular_preservando_historico(registros_novos):
    existentes = carregar_json(ARQUIVO_TABULAR_JSON, [])
    mapa = {}

    for r in existentes:
        mapa[chave_registro_estadual(r)] = r

    for r in registros_novos:
        mapa[chave_registro_estadual(r)] = r

    consolidado = list(mapa.values())
    consolidado.sort(
        key=lambda x: (
            x.get("guia_ordem") or 999,
            x.get("ano") or 0,
            x.get("linha_excel") or 0,
            x.get("coluna_excel") or 0,
        )
    )
    return consolidado


# O IJSN numera as abas como "2.1", "2.2"...; edições antigas usavam "Planilha2"...
GUIAS_VISAO_ES_BR = {
    "2.1": "pib", "Planilha2": "pib",
    "2.2": "participacao", "Planilha3": "participacao",
    "2.4": "variacao", "Planilha5": "variacao",
    "2.5": "vab", "Planilha6": "vab",
    "2.6": "per_capita", "Planilha7": "per_capita",
}


def nome_ente(txt):
    t = limpar_texto(txt).lower().split("|")[0].strip()
    return re.sub(r"[^a-zà-ú ]", "", t).strip()


def gerar_visao_es_brasil_anual(registros_consolidados):
    """Gera arquivo derivado enxuto (uma linha por ano) comparando ES e Brasil."""
    por_ano = {}

    for r in registros_consolidados:
        ano = r.get("ano")
        if not ano:
            continue

        guia = GUIAS_VISAO_ES_BR.get(limpar_texto(r.get("guia")))
        if not guia:
            continue
        atividade = nome_ente(r.get("indicador_ou_atividade"))
        val = r.get("valor_numerico")
        if val is None:
            continue
        val = round(float(val), 2)

        linha = por_ano.setdefault(
            int(ano),
            {
                "ano": int(ano),
                "pib_corrente_es_mi": None,
                "pib_corrente_br_mi": None,
                "participacao_es_br_pct": None,
                "variacao_real_es_pct": None,
                "variacao_real_br_pct": None,
                "vab_corrente_es_mi": None,
                "vab_corrente_br_mi": None,
                "pib_per_capita_es_rs": None,
                "pib_per_capita_br_rs": None,
            },
        )

        if guia == "pib":
            if atividade == "espírito santo":
                linha["pib_corrente_es_mi"] = val
            elif atividade == "brasil":
                linha["pib_corrente_br_mi"] = val
        elif guia == "participacao":
            if atividade == "espírito santo":
                linha["participacao_es_br_pct"] = val
        elif guia == "variacao":
            if atividade == "espírito santo":
                linha["variacao_real_es_pct"] = val
            elif atividade == "brasil":
                linha["variacao_real_br_pct"] = val
        elif guia == "vab":
            if atividade == "espírito santo":
                linha["vab_corrente_es_mi"] = val
            elif atividade == "brasil":
                linha["vab_corrente_br_mi"] = val
        elif guia == "per_capita":
            if atividade == "espírito santo":
                linha["pib_per_capita_es_rs"] = val
            elif atividade == "brasil":
                linha["pib_per_capita_br_rs"] = val

    ordenado = [por_ano[a] for a in sorted(por_ano.keys())]
    salvar_json(ARQUIVO_VISAO_ES_BR_JSON, ordenado)
    salvar_csv(ARQUIVO_VISAO_ES_BR_CSV, ordenado)
    print(f"[PIB ESTADUAL - VISÃO ES/BR] Gerados {len(ordenado)} anos em {ARQUIVO_VISAO_ES_BR_CSV}.")


def main():
    os.makedirs(PASTA_DADOS, exist_ok=True)
    base_bruta = carregar_json(
        ARQUIVO_BRUTO,
        {
            "ultima_atualizacao": "",
            "ultimo_arquivo": {},
            "historico_arquivos": {},
        },
    )

    hist = base_bruta.setdefault("historico_arquivos", {})

    if MODO_EXECUCAO == "apenas_tabular":
        ultimo = base_bruta.get("ultimo_arquivo") or {}
        if not ultimo.get("guias") and hist:
            ultimo = list(hist.values())[-1]
        registros_novos = extrair_tabular_de_guia(ultimo) if ultimo.get("guias") else []
    else:
        meta = localizar_ultima_planilha_pib_estadual()
        resp = requests.get(meta["url"], headers=HEADERS_HTTP, timeout=90)
        resp.raise_for_status()
        conteudo = resp.content
        sha256 = hashlib.sha256(conteudo).hexdigest()

        if sha256 in hist and hist[sha256].get("guias"):
            doc_bruto = hist[sha256]
            print(f"[PIB ESTADUAL] Planilha sem alterações ({meta['titulo']}). Reprocessando série completa.")
        else:
            guias = ler_todas_as_guias_xlsx(conteudo)
            doc_bruto = {
                "coletado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "ano_edicao": meta["ano_edicao"],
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

        registros_novos = extrair_tabular_de_guia(doc_bruto)

    # Reconstrói a tabela limpa a partir da série completa da última edição oficial (evita lixo antigo)
    consolidado = sorted(
        registros_novos,
        key=lambda x: (
            x.get("guia_ordem") or 999,
            x.get("ano") or 0,
            x.get("linha_excel") or 0,
            x.get("coluna_excel") or 0,
        ),
    )
    salvar_json(ARQUIVO_TABULAR_JSON, consolidado)
    salvar_csv(ARQUIVO_TABULAR_CSV, consolidado)
    gerar_visao_es_brasil_anual(consolidado)

    anos_unicos = sorted({r["ano"] for r in consolidado if r.get("ano")})
    arquivos_gerados = [
        fn for fn in (
            ARQUIVO_BRUTO,
            ARQUIVO_TABULAR_JSON,
            ARQUIVO_TABULAR_CSV,
            ARQUIVO_VISAO_ES_BR_JSON,
            ARQUIVO_VISAO_ES_BR_CSV,
        )
        if os.path.exists(fn)
    ]
    print(
        f"[PIB ESTADUAL] Total tabular: {len(consolidado)} registros | "
        f"Anos cobertos ({len(anos_unicos)}): {anos_unicos} | "
        f"Arquivos em {PASTA_DADOS}/: {arquivos_gerados}"
    )


if __name__ == "__main__":
    main()
