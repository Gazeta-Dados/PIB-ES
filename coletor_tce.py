import os
import re
import csv
import json
import asyncio
import unicodedata
from datetime import datetime
from playwright.async_api import async_playwright

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "mensal")
BLOCO_ID = os.getenv("BLOCO", "todos")  # Pode ser '1' a '8' ou 'todos'
GERAR_PRINTS = os.getenv("GERAR_PRINTS", "false").lower() == "true"

ANO_ATUAL = datetime.now().year
PASTA_DADOS = "dados"
PASTA_MUNICIPIOS = os.path.join(PASTA_DADOS, "por_ente")
PASTA_PRINTS = "prints_edicao_impressa"
ARQUIVO_JSON_CONSOLIDADO = os.path.join(PASTA_DADOS, "tce_es_consolidado.json")
ARQUIVO_JSON_TABULAR = os.path.join(PASTA_DADOS, "tce_es_tabular.json")
ARQUIVO_CSV_TABULAR = os.path.join(PASTA_DADOS, "tce_es_tabular.csv")

os.makedirs(PASTA_MUNICIPIOS, exist_ok=True)
if GERAR_PRINTS:
    os.makedirs(PASTA_PRINTS, exist_ok=True)

MUNICIPIOS_ES_IBGE = [
    ("3200102", "Afonso Cláudio"), ("3200169", "Água Doce do Norte"), ("3200136", "Águia Branca"),
    ("3200201", "Alegre"), ("3200300", "Alfredo Chaves"), ("3200359", "Alto Rio Novo"),
    ("3200409", "Anchieta"), ("3200508", "Apiacá"), ("3200607", "Aracruz"),
    ("3200706", "Atílio Vivácqua"), ("3200805", "Baixo Guandu"), ("3200904", "Barra de São Francisco"),
    ("3201001", "Boa Esperança"), ("3201100", "Bom Jesus do Norte"), ("3201159", "Brejetuba"),
    ("3201209", "Cachoeiro de Itapemirim"), ("3201308", "Cariacica"), ("3201407", "Castelo"),
    ("3201506", "Colatina"), ("3201605", "Conceição da Barra"), ("3201704", "Conceição do Castelo"),
    ("3201803", "Divino de São Lourenço"), ("3201902", "Domingos Martins"), ("3202009", "Dores do Rio Preto"),
    ("3202108", "Ecoporanga"), ("3202207", "Fundão"), ("3202256", "Governador Lindenberg"),
    ("3202306", "Guaçuí"), ("3202405", "Guarapari"), ("3202454", "Ibatiba"),
    ("3202504", "Ibiraçu"), ("3202553", "Ibitirama"), ("3202603", "Iconha"),
    ("3202652", "Irupi"), ("3202702", "Itaguaçu"), ("3202801", "Itapemirim"),
    ("3202900", "Itarana"), ("3203007", "Iúna"), ("3203056", "Jaguaré"),
    ("3203106", "Jerônimo Monteiro"), ("3203130", "João Neiva"), ("3203163", "Laranja da Terra"),
    ("3203205", "Linhares"), ("3203304", "Mantenópolis"), ("3203320", "Marataízes"),
    ("3203346", "Marechal Floriano"), ("3203353", "Marilândia"), ("3203403", "Mimoso do Sul"),
    ("3203502", "Montanha"), ("3203601", "Mucurici"), ("3203700", "Muniz Freire"),
    ("3203809", "Muqui"), ("3203908", "Nova Venécia"), ("3204005", "Pancas"),
    ("3204054", "Pedro Canário"), ("3204104", "Pinheiros"), ("3204203", "Piúma"),
    ("3204252", "Ponto Belo"), ("3204302", "Presidente Kennedy"), ("3204351", "Rio Bananal"),
    ("3204401", "Rio Novo do Sul"), ("3204500", "Santa Leopoldina"), ("3204559", "Santa Maria de Jetibá"),
    ("3204609", "Santa Teresa"), ("3204658", "São Domingos do Norte"), ("3204708", "São Gabriel da Palha"),
    ("3204807", "São José do Calçado"), ("3204906", "São Mateus"), ("3204955", "São Roque do Canaã"),
    ("3205002", "Serra"), ("3205010", "Sooretama"), ("3205036", "Vargem Alta"),
    ("3205069", "Venda Nova do Imigrante"), ("3205101", "Viana"), ("3205150", "Vila Pavão"),
    ("3205176", "Vila Valério"), ("3205200", "Vila Velha"), ("3205309", "Vitória")
]

MUNICIPIOS_ES = [nome for _, nome in MUNICIPIOS_ES_IBGE]

PAGINAS_ALVO = {
    "visaoGeral": "visaoGeral",
    "receitas": "gestaoOrcamentaria/receitas",
    "despesas": "gestaoOrcamentaria/despesas",
    "dividaConsolidada": "gestaoFiscal/endividamento",
    "fundeb": "gestaoFiscal/educacaoFundeb",
    "receitaCorrenteLiquida": "gestaoFiscal/receitaCorrenteLiquida"
}

REGEX_NUMEROS_BR = re.compile(r"(?:R\$\s*)?-?\d{1,3}(?:\.\d{3})*(?:,\d+)?%?")

def gerar_slug(nome):
    sem_acento = "".join(c for c in unicodedata.normalize("NFD", nome) if unicodedata.category(c) != "Mn")
    slug = re.sub(r"[^a-zA-Z0-9\s-]", "", sem_acento).strip().lower()
    return re.sub(r"[\s]+", "-", slug)

MAPA_SLUG_IBGE = {"estado-es": "32"}
for cod, nome in MUNICIPIOS_ES_IBGE:
    MAPA_SLUG_IBGE[gerar_slug(nome)] = cod

def converter_numero_br(texto):
    if isinstance(texto, (int, float)):
        return texto
    if not isinstance(texto, str):
        return None
    limpo = re.sub(r"[R$\s%]", "", texto).replace(".", "").replace(",", ".")
    try:
        return float(limpo)
    except ValueError:
        return None

def extrair_metricas_de_texto(texto):
    encontrados = REGEX_NUMEROS_BR.findall(texto or "")
    metricas = []
    for val_str in encontrados:
        val_str_limpo = val_str.strip()
        if not val_str_limpo:
            continue
        num_float = converter_numero_br(val_str_limpo)
        if num_float is not None:
            metricas.append({
                "valor": num_float,
                "formatado": val_str_limpo,
                "unidade": "%" if "%" in val_str_limpo else ("R$" if "R$" in val_str_limpo else "numero")
            })
    return metricas

def exportar_tabular(base_consolidada):
    linhas = []
    for slug, dados_ente in base_consolidada.get("entes", {}).items():
        nome_ente = dados_ente.get("nome", slug)
        tipo_ente = dados_ente.get("tipo", "Município")
        codigo_ibge = MAPA_SLUG_IBGE.get(slug, "")

        for ano_str, paginas in sorted(dados_ente.get("anos", {}).items()):
            ano_int = int(ano_str) if ano_str.isdigit() else ano_str
            for secao, conteudo_pagina in paginas.items():
                for q_idx, quadro in enumerate(conteudo_pagina.get("quadros", []), start=1):
                    titulo_quadro = quadro.get("titulo", f"Quadro {q_idx}")
                    for m_idx, metrica in enumerate(quadro.get("metricas", []), start=1):
                        linhas.append({
                            "codigo_ibge": codigo_ibge,
                            "ente": nome_ente,
                            "slug": slug,
                            "tipo": tipo_ente,
                            "ano": ano_int,
                            "secao": secao,
                            "quadro": titulo_quadro,
                            "metrica_ordem": m_idx,
                            "valor": metrica.get("valor"),
                            "formatado": metrica.get("formatado", ""),
                            "unidade": metrica.get("unidade", "numero")
                        })

    with open(ARQUIVO_JSON_TABULAR, "w", encoding="utf-8") as f:
        json.dump(linhas, f, ensure_ascii=False)

    if linhas:
        colunas = list(linhas[0].keys())
        with open(ARQUIVO_CSV_TABULAR, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=colunas, delimiter=";")
            writer.writeheader()
            writer.writerows(linhas)

    print(f"Tabular exportado: {len(linhas)} linhas em {ARQUIVO_JSON_TABULAR} e {ARQUIVO_CSV_TABULAR}")

async def coletar_pagina_json(context, tipo_ente, slug_ente, ano, chave_pagina, rota):
    tirar_print = GERAR_PRINTS and (ano == ANO_ATUAL)

    if tipo_ente == "Estado":
        url = f"https://paineldecontrole.tcees.tc.br/estado/{ano}/{rota}"
        pasta_ente_print = os.path.join(PASTA_PRINTS, "estado-es")
    else:
        url = f"https://paineldecontrole.tcees.tc.br/municipio/{ano}/{slug_ente}/{rota}"
        pasta_ente_print = os.path.join(PASTA_PRINTS, slug_ente)

    resultado_pagina = {
        "url_fonte": url,
        "quadros": []
    }

    if tirar_print:
        os.makedirs(pasta_ente_print, exist_ok=True)
        caminho_print = os.path.join(pasta_ente_print, f"{chave_pagina}_{ano}.jpg")
        resultado_pagina["print_auditoria"] = caminho_print

    page = await context.new_page()

    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=60000)

        try:
            await page.wait_for_function(
                r"""() => {
                    const txt = document.body ? document.body.innerText : '';
                    const carregando = txt.includes('Obtendo os dados') || txt.includes('Carregando');
                    const temNumeros = /(\d+[,.]\d+)|R\$|%/.test(txt);
                    return !carregando && temNumeros && txt.length > 200;
                }""",
                timeout=25000
            )
        except Exception:
            await asyncio.sleep(6.0)

        await page.evaluate(r"""async () => {
            await new Promise((resolve) => {
                let totalHeight = 0, distance = 600;
                let timer = setInterval(() => {
                    window.scrollBy(0, distance);
                    totalHeight += distance;
                    if(totalHeight >= document.body.scrollHeight || totalHeight > 10000){
                        clearInterval(timer);
                        window.scrollTo(0, 0);
                        resolve();
                    }
                }, 150);
            });
        }""")
        await asyncio.sleep(2.0)

        if tirar_print:
            await page.screenshot(path=caminho_print, full_page=True, type="jpeg", quality=85)

        quadros_dom = await page.evaluate(r"""() => {
            const blocos = [];
            const vistos = new Set();
            const seletores = 'mat-card, .card, .painel, .box, section, table, article, [class*="card"], [class*="quadro"], [class*="indicador"]';
            
            document.querySelectorAll(seletores).forEach(el => {
                const texto = (el.innerText || '').trim();
                if (texto.length > 5 && texto.length < 1500 && !vistos.has(texto)) {
                    vistos.add(texto);
                    const linhas = texto.split('\n').map(l => l.trim()).filter(l => l.length > 0);
                    if (linhas.length > 0) {
                        blocos.push({
