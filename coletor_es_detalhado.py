import os
import re
import csv
import json
import asyncio
from datetime import datetime
from playwright.async_api import async_playwright

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "mensal")  # 'mensal', 'historico_completo', 'apenas_tabular'
ANO_ATUAL = datetime.now().year

PASTA_DADOS = "dados"
os.makedirs(PASTA_DADOS, exist_ok=True)

ARQUIVO_BRUTO_ES = os.path.join(PASTA_DADOS, "es_mensal_previdencia_bruto.json")
ARQUIVO_TABULAR_MENSAL_JSON = os.path.join(PASTA_DADOS, "es_execucao_mensal_tabular.json")
ARQUIVO_TABULAR_MENSAL_CSV = os.path.join(PASTA_DADOS, "es_execucao_mensal_tabular.csv")
ARQUIVO_TABULAR_PREV_JSON = os.path.join(PASTA_DADOS, "es_previdencia_tabular.json")
ARQUIVO_TABULAR_PREV_CSV = os.path.join(PASTA_DADOS, "es_previdencia_tabular.csv")

ROTAS_ES = {
    "receitas": "gestaoOrcamentaria/receitas",
    "despesas": "gestaoOrcamentaria/despesas",
    "previdencia": "gestaoFiscal/previdencia",
}

MESES_MAP = {
    "jan": 1, "janeiro": 1,
    "fev": 2, "fevereiro": 2,
    "mar": 3, "marco": 3, "março": 3,
    "abr": 4, "abril": 4,
    "mai": 5, "maio": 5,
    "jun": 6, "junho": 6,
    "jul": 7, "julho": 7,
    "ago": 8, "agosto": 8,
    "set": 9, "setembro": 9,
    "out": 10, "outubro": 10,
    "nov": 11, "novembro": 11,
    "dez": 12, "dezembro": 12,
}

MESES_NOME = {
    1: "Jan", 2: "Fev", 3: "Mar", 4: "Abr", 5: "Mai", 6: "Jun",
    7: "Jul", 8: "Ago", 9: "Set", 10: "Out", 11: "Nov", 12: "Dez"
}

def normalizar_mes(label):
    if not label:
        return None
    limpo = str(label).strip().lower().split("/")[0].strip()
    return MESES_MAP.get(limpo)

def to_mi(valor):
    if valor is None:
        return None
    try:
        return round(float(valor) / 1_000_000.0, 4)
    except (ValueError, TypeError):
        return None

async def coletar_rota_es_api(context, ano, chave, rota):
    url = f"https://paineldecontrole.tcees.tc.br/estado/{ano}/{rota}"
    page = await context.new_page()
    api_capturada = {}
    quadros_tela = []

    async def on_response(response):
        try:
            req_url = response.url
            if "/api/" in req_url and response.status == 200:
                ct = response.headers.get("content-type", "")
                if "application/json" in ct:
                    body = await response.json()
                    endpoint = req_url.split("/api/")[-1].split("?")[0].replace("/", "_")
                    if "Settings_GetAll" not in endpoint:
                        api_capturada[endpoint] = body
        except Exception:
            pass

    page.on("response", on_response)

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

        # Scroll para disparar gráficos lazy-load (como Estágios da Despesa e Fundos Previdenciários)
        await page.evaluate(r"""async () => {
            await new Promise((resolve) => {
                let totalHeight = 0, distance = 500;
                let timer = setInterval(() => {
                    window.scrollBy(0, distance);
                    totalHeight += distance;
                    if (totalHeight >= document.body.scrollHeight || totalHeight > 12000) {
                        clearInterval(timer);
                        window.scrollTo(0, 0);
                        resolve();
                    }
                }, 150);
            });
        }""")
        await asyncio.sleep(2.5)

        quadros_tela = await page.evaluate(r"""() => {
            const out = [];
            const vistos = new Set();
            document.querySelectorAll('mat-card, .card, .painel, section, [class*="card"]').forEach(el => {
                const txt = (el.innerText || '').trim();
                if (txt.length > 5 && txt.length < 1500 && !vistos.has(txt)) {
                    vistos.add(txt);
                    out.push(txt.split('\n').map(l => l.trim()).filter(Boolean));
                }
            });
            return out;
        }""")

        print(f"   [OK] ES {ano} | {chave}: {len(api_capturada)} endpoints API capturados.")
    except Exception as e:
        print(f"   [ERRO] ES {ano} | {chave}: {e}")
    finally:
        await page.close()

    return {
        "url_fonte": url,
        "series_api": api_capturada,
        "quadros_tela": quadros_tela
    }

def exportar_tabelas_es(base_bruta):
    linhas_mensais = []
    linhas_prev = []

    for ano_str, secoes in sorted(base_bruta.get("anos", {}).items()):
        ano_int = int(ano_str)

        # =========================================================
        # 1. TABELA MENSAL (RECEITAS + ESTÁGIOS DA DESPESA)
        # =========================================================
        meses_dict = {
            m: {
                "codigo_ibge": "32",
                "ente": "Espírito Santo",
                "ano": ano_int,
                "mes_num": m,
                "mes": MESES_NOME[m],
                "competencia": f"{MESES_NOME[m]}/{ano_int}",
                "receita_prevista_mensal_mi": None,
                "receita_realizada_mensal_mi": None,
                "receita_prevista_acumulada_mi": None,
                "receita_realizada_acumulada_mi": None,
                "despesa_empenhada_mensal_mi": None,
                "despesa_liquidada_mensal_mi": None,
                "despesa_paga_mensal_mi": None,
                "despesa_corrente_mensal_mi": None,
                "despesa_capital_mensal_mi": None,
            }
            for m in range(1, 13)
        }

        rec_api = secoes.get("receitas", {}).get("series_api", {})
        for ep, payload in rec_api.items():
            # Sazonalidade Mensal (Previsto vs Realizado)
            if "GetEvolucaoMensalReceitaArrecadadaXPrevisaoAtualizada" in ep and "Acumulada" not in ep:
                if isinstance(payload, dict):
                    labels = [l.lower() for l in payload.get("labels", [])]
                    idx_prev = next((i for i, l in enumerate(labels) if "prev" in l), None)
                    idx_real = next((i for i, l in enumerate(labels) if "real" in l or "arrec" in l), None)
                    for s in payload.get("series", []):
                        m_num = normalizar_mes(s.get("name"))
                        vals = s.get("values", [])
                        if m_num and idx_prev is not None and len(vals) > idx_prev:
                            meses_dict[m_num]["receita_prevista_mensal_mi"] = to_mi(vals[idx_prev])
                        if m_num and idx_real is not None and len(vals) > idx_real:
                            meses_dict[m_num]["receita_realizada_mensal_mi"] = to_mi(vals[idx_real])

            # Desempenho Acumulado (YTD)
            elif "GetEvolucaoMensalReceitaArrecadadaXPrevisaoAtualizadaAcumulada" in ep:
                if isinstance(payload, dict):
                    labels = [l.lower() for l in payload.get("labels", [])]
                    idx_prev = next((i for i, l in enumerate(labels) if "prev" in l), None)
                    idx_real = next((i for i, l in enumerate(labels) if "real" in l or "arrec" in l), None)
                    for s in payload.get("series", []):
                        m_num = normalizar_mes(s.get("name"))
                        vals = s.get("values", [])
                        if m_num and idx_prev is not None and len(vals) > idx_prev:
                            meses_dict[m_num]["receita_prevista_acumulada_mi"] = to_mi(vals[idx_prev])
                        if m_num and idx_real is not None and len(vals) > idx_real:
                            meses_dict[m_num]["receita_realizada_acumulada_mi"] = to_mi(vals[idx_real])

        desp_api = secoes.get("despesas", {}).get("series_api", {})
        for ep, payload in desp_api.items():
            # Estágios da Despesa (Empenhada, Liquidada, Paga)
            if "GetEvolucaoMensalReceitaDespesaMultiseries" in ep and isinstance(payload, dict):
                labels = [l.lower() for l in payload.get("labels", [])]
                idx_emp = next((i for i, l in enumerate(labels) if "empenh" in l), None)
                idx_liq = next((i for i, l in enumerate(labels) if "liquid" in l), None)
                idx_pag = next((i for i, l in enumerate(labels) if "pag" in l), None)
                for s in payload.get("series", []):
                    m_num = normalizar_mes(s.get("name"))
                    vals = s.get("values", [])
                    if m_num:
                        if idx_emp is not None and len(vals) > idx_emp:
                            meses_dict[m_num]["despesa_empenhada_mensal_mi"] = to_mi(vals[idx_emp])
                        if idx_liq is not None and len(vals) > idx_liq:
                            meses_dict[m_num]["despesa_liquidada_mensal_mi"] = to_mi(vals[idx_liq])
                        if idx_pag is not None and len(vals) > idx_pag:
                            meses_dict[m_num]["despesa_paga_mensal_mi"] = to_mi(vals[idx_pag])

            # Despesas Correntes mensais
            elif "GetEvolucaoMensalDespesasCorrente" in ep and isinstance(payload, list):
                for item in payload:
                    m_num = normalizar_mes(item.get("nome"))
                    if m_num and item.get("valor") is not None:
                        meses_dict[m_num]["despesa_corrente_mensal_mi"] = to_mi(item.get("valor"))

            # Despesas de Capital mensais
            elif "GetEvolucaoMensalDespesasCapital" in ep and "Grupo" not in ep and isinstance(payload, list):
                for item in payload:
                    m_num = normalizar_mes(item.get("nome"))
                    if m_num and item.get("valor") is not None:
                        meses_dict[m_num]["despesa_capital_mensal_mi"] = to_mi(item.get("valor"))

        for m in range(1, 13):
            row_m = meses_dict[m]
            # Só adiciona meses que tenham pelo menos um dado coletado
            if any(row_m[k] is not None for k in row_m if k not in ("codigo_ibge", "ente", "ano", "mes_num", "mes", "competencia")):
                linhas_mensais.append(row_m)

        # =========================================================
        # 2. TABELA PREVIDÊNCIA (FUNDO FINANCEIRO vs PREVIDENCIÁRIO)
        # =========================================================
        prev_api = secoes.get("previdencia", {}).get("series_api", {})
        for ep, payload in prev_api.items():
            # Captura tanto listas quanto dicionários de séries (Fundo Financeiro / Fundo Previdenciário)
            if isinstance(payload, dict) and "series" in payload and "labels" in payload:
                labels = payload.get("labels", [])
                for s in payload.get("series", []):
                    serie_nome = s.get("name", "")
                    vals = s.get("values", [])
                    for idx, lbl in enumerate(labels):
                        if idx < len(vals) and vals[idx] is not None:
                            linhas_prev.append({
                                "codigo_ibge": "32",
                                "ente": "Espírito Santo",
                                "ano": ano_int,
                                "indicador_endpoint": ep.split("_")[-1],
                                "fundo_ou_categoria": serie_nome,
                                "metrica_ou_periodo": str(lbl),
                                "valor_rs": round(float(vals[idx]), 2) if isinstance(vals[idx], (int, float)) else vals[idx],
                                "valor_mi": to_mi(vals[idx]) if isinstance(vals[idx], (int, float)) else None,
                            })
            elif isinstance(payload, list):
                for item in payload:
                    if isinstance(item, dict):
                        val_bruto = item.get("valor") if item.get("valor") is not None else item.get("value")
                        nome_item = item.get("nome") or item.get("name") or item.get("descricao") or ""
                        fundo_nome = item.get("fundo") or item.get("tipoFundo") or ep.split("_")[-1]
                        if val_bruto is not None:
                            linhas_prev.append({
                                "codigo_ibge": "32",
                                "ente": "Espírito Santo",
                                "ano": ano_int,
                                "indicador_endpoint": ep.split("_")[-1],
                                "fundo_ou_categoria": str(fundo_nome),
                                "metrica_ou_periodo": str(nome_item),
                                "valor_rs": round(float(val_bruto), 2) if isinstance(val_bruto, (int, float)) else val_bruto,
                                "valor_mi": to_mi(val_bruto) if isinstance(val_bruto, (int, float)) else None,
                            })
            elif isinstance(payload, dict):
                for k_sub, v_sub in payload.items():
                    if isinstance(v_sub, (int, float)):
                        linhas_prev.append({
                            "codigo_ibge": "32",
                            "ente": "Espírito Santo",
                            "ano": ano_int,
                            "indicador_endpoint": ep.split("_")[-1],
                            "fundo_ou_categoria": ep.split("_")[-1],
                            "metrica_ou_periodo": str(k_sub),
                            "valor_rs": round(float(v_sub), 2),
                            "valor_mi": to_mi(v_sub),
                        })

    # Salvar Execução Mensal (JSON + CSV)
    with open(ARQUIVO_TABULAR_MENSAL_JSON, "w", encoding="utf-8") as f:
        json.dump(linhas_mensais, f, ensure_ascii=False, indent=2)
    if linhas_mensais:
        with open(ARQUIVO_TABULAR_MENSAL_CSV, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=list(linhas_mensais[0].keys()), delimiter=",")
            writer.writeheader()
            writer.writerows(linhas_mensais)

    # Salvar Previdência (JSON + CSV)
    with open(ARQUIVO_TABULAR_PREV_JSON, "w", encoding="utf-8") as f:
        json.dump(linhas_prev, f, ensure_ascii=False, indent=2)
    if linhas_prev:
        with open(ARQUIVO_TABULAR_PREV_CSV, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=list(linhas_prev[0].keys()), delimiter=",")
            writer.writeheader()
            writer.writerows(linhas_prev)

    print(f"Exportado ES Mensal: {len(linhas_mensais)} linhas | Previdencia: {len(linhas_prev)} linhas.")

async def main():
    if os.path.exists(ARQUIVO_BRUTO_ES):
        with open(ARQUIVO_BRUTO_ES, "r", encoding="utf-8") as f:
            base_bruta = json.load(f)
    else:
        base_bruta = {"ultima_atualizacao": "", "ente": "Espírito Santo", "anos": {}}

    if MODO_EXECUCAO == "apenas_tabular":
        exportar_tabelas_es(base_bruta)
        return

    anos_alvo = list(range(2019, ANO_ATUAL + 1)) if MODO_EXECUCAO == "historico_completo" else [ANO_ATUAL]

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

        for ano in anos_alvo:
            ano_str = str(ano)
            if ano != ANO_ATUAL and ano_str in base_bruta["anos"] and len(base_bruta["anos"][ano_str]) >= len(ROTAS_ES):
                print(f"-> [CHECKPOINT] Pulando ES {ano_str} - ja coletado.")
                continue

            print(f"=== Coletando ES Detalhado ({ano_str}) ===")
            base_bruta["anos"].setdefault(ano_str, {})

            for chave, rota in ROTAS_ES.items():
                base_bruta["anos"][ano_str][chave] = await coletar_rota_es_api(context, ano, chave, rota)

            base_bruta["ultima_atualizacao"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with open(ARQUIVO_BRUTO_ES, "w", encoding="utf-8") as f:
                json.dump(base_bruta, f, ensure_ascii=False)

        await browser.close()

    exportar_tabelas_es(base_bruta)

if __name__ == "__main__":
    asyncio.run(main())
