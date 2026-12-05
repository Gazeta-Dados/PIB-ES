import re
"""Coletor do PIB dos Municípios do ES (IJSN, base IBGE 2010).

Baixa a planilha mais recente publicada em
https://ijsn.es.gov.br/paineis-interativos/pib-municipal, lê a aba BASE
(78 municípios x anos) e grava:
  dados/pib_municipal_es_bruto.json   (metadados + hash do arquivo)
  dados/pib_municipal_es_tabular.json / .csv
Anos já gravados são preservados; uma nova edição substitui só os anos que trouxer.
"""
import os
import csv
import json
import hashlib
import unicodedata
from io import BytesIO
from datetime import datetime, timezone
from urllib.parse import urljoin

import requests
import openpyxl
from bs4 import BeautifulSoup

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "atualizar")  # 'atualizar' ou 'apenas_tabular'
URL_PAGINA = "https://ijsn.es.gov.br/paineis-interativos/pib-municipal"
PASTA_DADOS = "dados"
ARQUIVO_BRUTO = os.path.join(PASTA_DADOS, "pib_municipal_es_bruto.json")
ARQUIVO_XLSX = os.path.join(PASTA_DADOS, "pib_municipal_es_ultimo.xlsx")
ARQUIVO_JSON = os.path.join(PASTA_DADOS, "pib_municipal_es_tabular.json")
ARQUIVO_CSV = os.path.join(PASTA_DADOS, "pib_municipal_es_tabular.csv")
HEADERS_HTTP = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/129.0 Safari/537.36"}

CAMPOS = [
    "ano", "codigo_ibge", "municipio", "microrregiao", "mesorregiao", "regiao_metropolitana",
    "pib_mil_reais", "pib_milhoes", "populacao", "pib_per_capita",
    "vab_agropecuaria_mil", "vab_industria_mil", "vab_servicos_total_mil",
    "vab_servicos_privados_mil", "vab_administracao_publica_mil", "impostos_liquidos_mil",
    "participacao_estado_pct", "fonte", "edicao_arquivo",
]


def sem_acento(txt):
    t = unicodedata.normalize("NFKD", str(txt or "")).encode("ascii", "ignore").decode()
    return " ".join(t.lower().split())


def num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace(".", "").replace(",", ".")
    if t in ("", "-", "...", "x"):
        return None
    try:
        return float(t)
    except ValueError:
        return None


def carregar_json(caminho, padrao):
    try:
        with open(caminho, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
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
    colunas = CAMPOS
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=colunas, delimiter=";", extrasaction="ignore")
        writer.writeheader()
        for r in registros:
            writer.writerow({k: formatar_valor_csv_pt_br(r.get(k), k) for k in colunas})


def localizar_planilha():
    """Retorna (titulo, url) da planilha 'Base 2010' mais recente, pela data de publicação."""
    r = requests.get(URL_PAGINA, headers=HEADERS_HTTP, timeout=60)
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")
    candidatos = {}
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if not re.search(r"\.xlsx?(\?|#|$)", href.lower()):
            continue
        url = urljoin(URL_PAGINA, href)
        titulo = " ".join(a.get_text().split())
        bloco = a.find_parent(["tr", "li", "div", "article"])
        ctx = " ".join(bloco.get_text(" ", strip=True).split()) if bloco else titulo
        m = re.search(r"(\d{2}/\d{2}/\d{4})", ctx)
        try:
            dt = datetime.strptime(m.group(1), "%d/%m/%Y") if m else datetime.min
        except ValueError:
            dt = datetime.min
        base2010 = "2010" in ctx
        atual = candidatos.get(url)
        if not atual or titulo.lower() not in ("baixar", ""):
            candidatos[url] = (base2010, dt, titulo if titulo.lower() not in ("baixar", "") else ctx[:80], url)
    if not candidatos:
        raise RuntimeError("Nenhuma planilha encontrada na página do PIB Municipal.")
    melhor = sorted(candidatos.values(), key=lambda c: (c[0], c[1]), reverse=True)[0]
    return melhor[2], melhor[3]


def mapear_colunas(cabecalho):
    """Encontra cada coluna pelo texto do cabeçalho, não pela posição."""
    h = [sem_acento(c) for c in cabecalho]

    def achar(*termos, excluir=()):
        for i, t in enumerate(h):
            if all(x in t for x in termos) and not any(x in t for x in excluir):
                return i
        return None

    return {
        "ano": achar("ano de referencia"),
        "codigo_ibge": achar("codigo do municipio"),
        "municipio": achar("nome do municipio"),
        "regiao_metropolitana": achar("regiao metropolitana"),
        "mesorregiao": achar("nome da mesorregiao"),
        "microrregiao": achar("nome da microrregiao"),
        "vab_agropecuaria_mil": achar("agropecuaria"),
        "vab_industria_mil": achar("industria"),
        "vab_servicos_total_mil": achar("servicos", "inclusive"),
        "vab_servicos_privados_mil": achar("servicos", "exclusive"),
        "vab_administracao_publica_mil": achar("administracao", excluir=("servicos",)),
        "impostos_liquidos_mil": achar("impostos"),
        "pib_mil_reais": achar("pibpm") if achar("pibpm") is not None else achar("produto interno bruto", "preco", excluir=("per capita",)),
        "populacao": achar("pop") if "pop" in h else achar("populacao"),
        "pib_per_capita": achar("per capita"),
    }


def ler_base(conteudo, titulo, url):
    wb = openpyxl.load_workbook(BytesIO(conteudo), data_only=True, read_only=True)
    if "BASE" not in wb.sheetnames:
        raise RuntimeError(f"Aba BASE ausente. Abas: {wb.sheetnames}")
    linhas = list(wb["BASE"].iter_rows(values_only=True))
    wb.close()

    idx_cab = next(i for i, r in enumerate(linhas) if any(sem_acento(c) == "ano de referencia" for c in r))
    col = mapear_colunas(linhas[idx_cab])
    faltando = [k for k in ("ano", "codigo_ibge", "municipio", "pib_mil_reais") if col[k] is None]
    if faltando:
        raise RuntimeError(f"Colunas não encontradas na aba BASE: {faltando}")

    def pega(r, k):
        i = col.get(k)
        return r[i] if i is not None and i < len(r) else None

    registros = []
    for r in linhas[idx_cab + 1:]:
        ano, muni = pega(r, "ano"), pega(r, "municipio")
        if ano is None or not muni:
            continue
        pib = num(pega(r, "pib_mil_reais"))
        pop = num(pega(r, "populacao"))
        txt = lambda k: (str(pega(r, k)).strip() if pega(r, k) not in (None, "") else None)
        reg = {
            "ano": int(ano),
            "codigo_ibge": str(pega(r, "codigo_ibge")).split(".")[0],
            "municipio": str(muni).strip(),
            "microrregiao": txt("microrregiao"),
            "mesorregiao": txt("mesorregiao"),
            "regiao_metropolitana": txt("regiao_metropolitana"),
            "pib_mil_reais": round(pib, 3) if pib is not None else None,
            "pib_milhoes": round(pib / 1000, 2) if pib is not None else None,
            "populacao": int(pop) if pop is not None else None,
            "pib_per_capita": None,
            "fonte": "IJSN/IBGE - PIB dos Municípios (base 2010)",
            "edicao_arquivo": titulo,
        }
        pc = num(pega(r, "pib_per_capita"))
        reg["pib_per_capita"] = round(pc, 2) if pc is not None else (round(pib * 1000 / pop, 2) if pib and pop else None)
        # Abertura setorial: o IBGE publica com defasagem; anos sem abertura ficam vazios (não zero).
        for k in ("vab_agropecuaria_mil", "vab_industria_mil", "vab_servicos_total_mil",
                  "vab_servicos_privados_mil", "vab_administracao_publica_mil", "impostos_liquidos_mil"):
            v = num(pega(r, k))
            reg[k] = round(v, 3) if v is not None else None
        registros.append(reg)

    # Participação no total do Estado (soma dos 78 municípios = PIB estadual).
    totais = {}
    for reg in registros:
        if reg["pib_mil_reais"] is not None:
            totais[reg["ano"]] = totais.get(reg["ano"], 0) + reg["pib_mil_reais"]
    for reg in registros:
        t = totais.get(reg["ano"])
        reg["participacao_estado_pct"] = round(reg["pib_mil_reais"] / t * 100, 4) if t and reg["pib_mil_reais"] is not None else None
    return registros


def mesclar(novos):
    """Preserva anos antigos; a nova edição substitui apenas (ano, município) que trouxer."""
    mapa = {(r["ano"], r["codigo_ibge"]): r for r in carregar_json(ARQUIVO_JSON, [])}
    for r in novos:
        mapa[(r["ano"], r["codigo_ibge"])] = r
    return sorted(mapa.values(), key=lambda r: (r["ano"], r["municipio"]))


def validar(registros):
    anos = sorted({r["ano"] for r in registros})
    for ano in anos:
        n = sum(1 for r in registros if r["ano"] == ano)
        if n != 78:
            print(f"[PIB MUNICIPAL] Atenção: {ano} tem {n} municípios (esperado 78).")
    print(f"[PIB MUNICIPAL] {len(registros)} linhas, anos {anos[0]}–{anos[-1]}.")


def main():
    os.makedirs(PASTA_DADOS, exist_ok=True)
    bruto = carregar_json(ARQUIVO_BRUTO, {})

    if MODO_EXECUCAO == "apenas_tabular":
        if not os.path.exists(ARQUIVO_XLSX):
            raise SystemExit("Modo apenas_tabular sem planilha salva. Rode em 'atualizar' primeiro.")
        with open(ARQUIVO_XLSX, "rb") as f:
            conteudo = f.read()
        titulo, url = bruto.get("titulo", ""), bruto.get("url", "")
    else:
        titulo, url = localizar_planilha()
        print(f"[PIB MUNICIPAL] Baixando: {titulo} -> {url}")
        resp = requests.get(url, headers=HEADERS_HTTP, timeout=120)
        resp.raise_for_status()
        conteudo = resp.content
        sha = hashlib.sha256(conteudo).hexdigest()
        if sha == bruto.get("sha256") and os.path.exists(ARQUIVO_JSON):
            print("[PIB MUNICIPAL] Planilha sem alterações. Reprocessando mesmo assim.")
        with open(ARQUIVO_XLSX, "wb") as f:
            f.write(conteudo)
        bruto = {
            "coletado_em": datetime.now(timezone.utc).isoformat(),
            "titulo": titulo, "url": url, "sha256": sha, "pagina": URL_PAGINA,
        }
        salvar_json(ARQUIVO_BRUTO, bruto)

    novos = ler_base(conteudo, titulo, url)
    if not novos:
        raise SystemExit("[PIB MUNICIPAL] Nenhuma linha lida; arquivos existentes mantidos.")
    consolidado = mesclar(novos)
    validar(consolidado)
    salvar_json(ARQUIVO_JSON, consolidado)
    salvar_csv(ARQUIVO_CSV, consolidado)


if __name__ == "__main__":
    main()
