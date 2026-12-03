import os
import re
import csv
import json
import asyncio
import unicodedata
from datetime import datetime
from playwright.async_api import async_playwright

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "mensal")  # 'mensal', 'historico_completo', 'teste_rapido' ou 'apenas_tabular'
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

REGEX_NUMEROS_BR = re.compile(r"(?:R\$\s*)?-?\d{1,3}(?:\.\d{3})*(?:,\d+)?(?:\s*[BMKbmk])?%?")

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
    limpo = re.sub(r"[R$\s%BMKbmk]", "", texto).replace(".", "").replace(",", ".")
    try:
        return float(limpo)
    except ValueError:
        return None

def parse_valor_com_escala_mi(texto):
    """Converte valores com sufixo K, M ou B para milhões de reais (ou retorna float puro se for %)."""
    if not texto:
        return None
    m = re.search(r"(-?\d{1,3}(?:\.\d{3})*(?:,\d+)?|\-?\d+(?:\.\d+)?)\s*([BMKbmk])?", str(texto))
    if not m:
        return None
    num_str = m.group(1)
    if "," in num_str:
        num_str = num_str.replace(".", "").replace(",", ".")
    try:
        val = float(num_str)
    except ValueError:
        return None
    suf = (m.group(2) or "").upper()
    if suf == "B":
        val *= 1000.0
    elif suf == "M":
        val *= 1.0
    elif suf == "K":
        val /= 1000.0
    return round(val, 4)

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
    """Gera dados/tce_es_tabular.json e dados/tce_es_tabular.csv no formato limpo (1 linha por ente/ano)."""
    linhas = []

    for slug, ent in sorted(base_consolidada.get("entes", {}).items()):
        nome = ent.get("nome", slug)
        tipo = ent.get("tipo", "Município")
        ibge = MAPA_SLUG_IBGE.get(slug, "")

        for ano_str, pags in sorted(ent.get("anos", {}).items()):
            ano_int = int(ano_str) if str(ano_str).isdigit() else ano_str
            row = {
                "codigo_ibge": ibge,
                "ente": nome,
                "tipo": tipo,
                "ano": ano_int,
                "receita_arrecadada_mi": None,
                "despesa_liquidada_mi": None,
                "saude_pct": None,
                "educacao_pct": None,
                "pessoal_consolidado_pct": None,
                "pessoal_executivo_pct": None,
                "pessoal_legislativo_pct": None,
                "desp_x_rec_correntes_pct": None,
                "divida_consolidada_liquida_pct": None,
                "fundeb_magisterio_pct": None,
            }

            # 1. visaoGeral
            vg = pags.get("visaoGeral", {})
            for q in (vg.get("quadros") or vg.get("quadros_extraidos_tela") or []):
                t = q.get("titulo", "")
                parts = [p.strip() for p in t.split("|")]
                if len(parts) < 2:
                    continue
                label, val_str = parts[0], parts[1]
                v_num = parse_valor_com_escala_mi(val_str)
                if label == "Saúde":
                    row["saude_pct"] = v_num
                elif label == "Educação":
                    row["educacao_pct"] = v_num
                elif label == "Pessoal - Consolidado":
                    row["pessoal_consolidado_pct"] = v_num
                elif label == "Pessoal - Executivo":
                    row["pessoal_executivo_pct"] = v_num
                elif label == "Pessoal - Legislativo":
                    row["pessoal_legislativo_pct"] = v_num
                elif label == "Desp. x receitas correntes":
                    row["desp_x_rec_correntes_pct"] = v_num
                elif label == "Dívida Consolidada Líquida":
                    row["divida_consolidada_liquida_pct"] = v_num

            # 2. receitas (prioriza valor exato da API se existir; senão usa quadro com escala B/M/K)
            rec = pags.get("receitas", {})
            for k_api, v_api in rec.get("series_api", {}).items():
                if "GetSumario" in k_api and isinstance(v_api, dict) and v_api.get("valor") is not None:
                    row["receita_arrecadada_mi"] = round(float(v_api["valor"]) / 1_000_000.0, 4)
                    break
            if row["receita_arrecadada_mi"] is None:
                for q in (rec.get("quadros") or rec.get("quadros_extraidos_tela") or []):
                    parts = [p.strip() for p in q.get("titulo", "").split("|")]
                    if len(parts) >= 2 and parts[0] == "Receitas Arrecadadas":
                        row["receita_arrecadada_mi"] = parse_valor_com_escala_mi(parts[1])
                        break

            # 3. despesas (prioriza valor exato da API se existir; senão usa quadro com escala B/M/K)
            desp = pags.get("despesas", {})
            for k_api, v_api in desp.get("series_api", {}).items():
                if "GetSumarioLiquidada" in k_api and isinstance(v_api, dict) and v_api.get("valor") is not None:
                    row["despesa_liquidada_mi"] = round(float(v_api["valor"]) / 1_000_000.0, 4)
                    break
            if row["despesa_liquidada_mi"] is None:
                for q in (desp.get("quadros") or desp.get("quadros_extraidos_tela") or []):
                    parts = [p.strip() for p in q.get("titulo", "").split("|")]
                    if len(parts) >= 2 and parts[0].lower() == "despesa liquidada":
                        row["despesa_liquidada_mi"] = parse_valor_com_escala_mi(parts[1])
                        break

            # 4. dividaConsolidada (fallback caso não esteja na visaoGeral)
            if row["divida_consolidada_liquida_pct"] is None:
                div = pags.get("dividaConsolidada", {})
                for q in (div.get("quadros") or div.get("quadros_extraidos_tela") or []):
                    parts = [p.strip() for p in q.get("titulo", "").split("|")]
                    if len(parts) >= 2 and parts[0] == "Limite da LRF":
                        row["divida_consolidada_liquida_pct"] = parse_valor_com_escala_mi(parts[1])
                        break

            # 5. fundeb
            fun = pags.get("fundeb", {})
            for q in (fun.get("quadros") or fun.get("quadros_extraidos_tela") or []):
                parts = [p.strip() for p in q.get("titulo", "").split("|")]
                if len(parts) >= 2 and parts[0] == "Aplicação no Magistério":
                    row["fundeb_magisterio_pct"] = parse_valor_com_escala_mi(parts[1])
                    break

            linhas.append(row)

    with open(ARQUIVO_JSON_TABULAR, "w", encoding="utf-8") as f:
        json.dump(linhas, f, ensure_ascii=False, indent=2)

    if linhas:
        colunas = list(linhas[0].keys())
        with open(ARQUIVO_CSV_TABULAR, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=colunas, delimiter=",")
            writer.writeheader()
            writer.writerows(linhas)

    print(f"Tabular limpo exportado: {len(linhas)} linhas em {ARQUIVO_JSON_TABULAR} e {ARQUIVO_CSV_TABULAR}")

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
                            titulo: linhas.slice(0, 2).join(' | '),
                            linhas: linhas
                        });
                    }
                }
            });
            return blocos;
        }""")

        for q in quadros_dom:
            texto_bloco = " ".join(q["linhas"])
            metricas = extrair_metricas_de_texto(texto_bloco)
            if metricas:
                resultado_pagina["quadros"].append({
                    "titulo": q["titulo"],
                    "metricas": metricas
                })

        print(f"   [OK] [{ano}] {slug_ente} | {chave_pagina}: {len(resultado_pagina['quadros'])} quadros limpos.")

    except Exception as e:
        print(f"   [ERRO] {slug_ente} ({ano}) - {chave_pagina}: {e}")
    finally:
        await page.close()

    return resultado_pagina

async def main():
    if os.path.exists(ARQUIVO_JSON_CONSOLIDADO):
        with open(ARQUIVO_JSON_CONSOLIDADO, "r", encoding="utf-8") as f:
            base_consolidada = json.load(f)
    else:
        base_consolidada = {"ultima_atualizacao": "", "entes": {}}

    # Modo rápido apenas para reprocessar o JSON consolidado já existente em CSV + JSON tabular
    if MODO_EXECUCAO == "apenas_tabular":
        print("MODO APENAS_TABULAR: Gerando JSON e CSV tabulares a partir dos dados já coletados...")
        exportar_tabular(base_consolidada)
        return

    if MODO_EXECUCAO == "teste_rapido":
        print("MODO TESTE RAPIDO: Coletando Estado do ES e Afonso Claudio (2025 e 2026)...")
        anos_alvo = [2025, ANO_ATUAL]
        entes_alvo = [
            {"tipo": "Estado", "nome": "Espírito Santo", "slug": "estado-es"},
            {"tipo": "Município", "nome": "Afonso Cláudio", "slug": "afonso-claudio"}
        ]
    elif MODO_EXECUCAO == "historico_completo":
        anos_alvo = list(range(2019, ANO_ATUAL + 1))
        total_mun = len(MUNICIPIOS_ES)
        tamanho_bloco = total_mun // 8
        
        mun_selecionados = MUNICIPIOS_ES
        if BLOCO_ID == "1":
            mun_selecionados = MUNICIPIOS_ES[:tamanho_bloco]
        elif BLOCO_ID == "2":
            mun_selecionados = MUNICIPIOS_ES[tamanho_bloco:tamanho_bloco*2]
        elif BLOCO_ID == "3":
            mun_selecionados = MUNICIPIOS_ES[tamanho_bloco*2:tamanho_bloco*3]
        elif BLOCO_ID == "4":
            mun_selecionados = MUNICIPIOS_ES[tamanho_bloco*3:tamanho_bloco*4]
        elif BLOCO_ID == "5":
            mun_selecionados = MUNICIPIOS_ES[tamanho_bloco*4:tamanho_bloco*5]
        elif BLOCO_ID == "6":
            mun_selecionados = MUNICIPIOS_ES[tamanho_bloco*5:tamanho_bloco*6]
        elif BLOCO_ID == "7":
            mun_selecionados = MUNICIPIOS_ES[tamanho_bloco*6:tamanho_bloco*7]
        elif BLOCO_ID == "8":
            mun_selecionados = MUNICIPIOS_ES[tamanho_bloco*7:]

        entes_alvo = []
        if BLOCO_ID in ["1", "todos"]:
            entes_alvo.append({"tipo": "Estado", "nome": "Espírito Santo", "slug": "estado-es"})
            
        for m in mun_selecionados:
            entes_alvo.append({"tipo": "Município", "nome": m, "slug": gerar_slug(m)})
            
        print(f"--- EXECUTANDO BLOCO: {BLOCO_ID} ({len(mun_selecionados)} municipios selecionados) ---")
    else:
        anos_alvo = [ANO_ATUAL]
        entes_alvo = [{"tipo": "Estado", "nome": "Espírito Santo", "slug": "estado-es"}] + [
            {"tipo": "Município", "nome": m, "slug": gerar_slug(m)} for m in MUNICIPIOS_ES
        ]

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--disable-blink-features=AutomationControlled", "--no-sandbox"]
        )
        context = await browser.new_context(
            viewport={"width": 1440, "height": 1080},
            locale="pt-BR",
            timezone_id="America/Sao_Paulo",
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
        )

        for ente in entes_alvo:
            slug = ente["slug"]
            
            if slug not in base_consolidada["entes"]:
                base_consolidada["entes"][slug] = {
                    "nome": ente["nome"],
                    "tipo": ente["tipo"],
                    "anos": {}
                }

            for ano in anos_alvo:
                ano_str = str(ano)
                forcar_atualizacao_ano = (ano == ANO_ATUAL)
                
                anos_salvos = base_consolidada["entes"][slug].get("anos", {})
                if not forcar_atualizacao_ano:
                    if ano_str in anos_salvos and len(anos_salvos[ano_str]) >= len(PAGINAS_ALVO):
                        print(f"-> [CHECKPOINT] Pulando {ente['nome']} ({ano_str}) - ja coletado.")
                        continue

                print(f"--- Coletando {ente['nome']} ({ano_str}) ---")
                
                if ano_str not in base_consolidada["entes"][slug]["anos"]:
                    base_consolidada["entes"][slug]["anos"][ano_str] = {}

                dados_ano = base_consolidada["entes"][slug]["anos"][ano_str]

                for chave_pagina, rota in PAGINAS_ALVO.items():
                    if not forcar_atualizacao_ano:
                        if chave_pagina in dados_ano and dados_ano[chave_pagina].get("quadros"):
                            continue

                    dados_ano[chave_pagina] = await coletar_pagina_json(
                        context, ente["tipo"], slug, ano, chave_pagina, rota
                    )

                base_consolidada["entes"][slug]["anos"][ano_str] = dados_ano

                caminho_ente_json = os.path.join(PASTA_MUNICIPIOS, f"{slug}.json")
                with open(caminho_ente_json, "w", encoding="utf-8") as f:
                    json.dump(base_consolidada["entes"][slug], f, ensure_ascii=False, indent=2)

                base_consolidada["ultima_atualizacao"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                with open(ARQUIVO_JSON_CONSOLIDADO, "w", encoding="utf-8") as f:
                    json.dump(base_consolidada, f, ensure_ascii=False)

        await browser.close()

    exportar_tabular(base_consolidada)
    print(f"Concluido! Arquivos salvos em: {ARQUIVO_JSON_CONSOLIDADO}, {ARQUIVO_JSON_TABULAR} e {ARQUIVO_CSV_TABULAR}")

if __name__ == "__main__":
    asyncio.run(main())
