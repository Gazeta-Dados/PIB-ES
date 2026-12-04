import os
import re
import csv
import json
import asyncio
import unicodedata
from datetime import datetime
from playwright.async_api import async_playwright

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "mensal")  # 'mensal', 'historico_completo', 'teste_rapido' ou 'apenas_tabular'
BLOCO_ID = os.getenv("BLOCO", "todos")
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

COLUNAS_ID = ["codigo_ibge", "ente", "tipo", "ano"]

GRUPOS_TABULARES = {
    "tce_es_orcamento_geral": [
        "receita_prevista_mi", "receita_arrecadada_mi", "receita_media_mensal_mi",
        "receita_per_capita_rs", "receita_participacao_mun_pct", "receita_ranking_mun",
        "despesa_prevista_mi", "despesa_empenhada_mi", "despesa_liquidada_mi",
        "despesa_paga_mi", "despesa_media_mensal_mi", "despesa_per_capita_rs",
        "despesa_participacao_mun_pct", "despesa_ranking_mun", "saldo_orcamentario_mi"
    ],
    "tce_es_receitas_destaque": [
        "rec_iptu_mi", "rec_itbi_mi", "rec_iss_mi", "rec_icms_mi", "rec_ipva_mi",
        "rec_itcd_mi", "rec_fpm_mi", "rec_fpe_ipi_cide_mi", "rec_sus_mi", "rec_fundeb_mi",
        "rec_royalties_estado_mi", "rec_royalties_uniao_mi", "rec_royalties_total_mi",
        "rec_convenios_estado_mi", "rec_convenios_uniao_mi"
    ],
    "tce_es_receitas_grupos_contabeis": [
        "rec_propria_mi", "rec_transf_estado_mi", "rec_transf_uniao_mi",
        "rec_operacoes_credito_mi", "rec_intraorcamentaria_mi", "rec_outras_transf_mi",
        "rec_correntes_total_mi", "rec_impostos_taxas_total_mi", "rec_contribuicoes_total_mi",
        "rec_patrimonial_total_mi", "rec_servicos_total_mi", "rec_transf_correntes_total_mi",
        "rec_outras_correntes_total_mi", "rec_capital_total_mi"
    ],
    "tce_es_despesas": [
        "desp_pessoal_encargos_mi", "desp_designacao_temporaria_mi",
        "desp_servicos_terceiros_pj_mi", "desp_material_consumo_mi",
        "desp_material_permanente_mi", "desp_obras_mi", "desp_diarias_mi",
        "desp_divida_juros_mi", "desp_func_educacao_mi", "desp_func_saude_mi",
        "desp_func_administracao_mi", "desp_func_urbanismo_mi",
        "desp_func_assistencia_social_mi", "desp_func_outras_mi"
    ],
    "tce_es_indicadores_fiscais": [
        "saude_pct", "educacao_pct", "pessoal_consolidado_pct",
        "pessoal_executivo_pct", "pessoal_legislativo_pct", "pessoal_judiciario_pct",
        "pessoal_mp_pct", "pessoal_tce_pct", "desp_x_rec_correntes_pct",
        "divida_consolidada_liquida_pct", "fundeb_magisterio_pct",
        "fundeb_recebido_mi", "fundeb_destinado_magisterio_mi",
        "rcl_mi", "rcl_ajustada_endividamento_mi", "rcl_ajustada_pessoal_mi"
    ]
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
    if texto is None:
        return None
    if isinstance(texto, (int, float)):
        return round(float(texto), 4)
    m = re.search(r"(-?\d{1,3}(?:\.\d{3})*(?:,\d+)?|-?\d+(?:\.\d+)?)\s*([BMKbmk])?", str(texto))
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


def parse_valor_em_reais(texto):
    if texto is None:
        return None
    if isinstance(texto, (int, float)):
        return round(float(texto), 2)
    m = re.search(r"(-?\d{1,3}(?:\.\d{3})*(?:,\d+)?|-?\d+(?:\.\d+)?)\s*([BMKbmk])?", str(texto))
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
        val *= 1e9
    elif suf == "M":
        val *= 1e6
    elif suf == "K":
        val *= 1e3
    return round(val, 2)


def inferir_valor_mi_sem_sufixo(val_bruto, referencia_mi):
    if val_bruto is None:
        return None
    val = float(val_bruto)
    if val == 0:
        return 0.0
    if not referencia_mi or referencia_mi <= 0:
        return round(val, 4)
    candidatos = [val, val * 1000.0, val / 1000.0]
    validos = [c for c in candidatos if c <= referencia_mi * 1.15]
    if validos:
        return round(max(validos), 4)
    return round(min(candidatos), 4)


def metric_mi(metricas, idx, referencia_mi=None):
    if not metricas or idx >= len(metricas):
        return None
    fmt = metricas[idx].get("formatado", "")
    if re.search(r"[BMKbmk]", fmt):
        return parse_valor_com_escala_mi(fmt)
    return inferir_valor_mi_sem_sufixo(metricas[idx].get("valor"), referencia_mi)


def metric_reais(metricas, idx):
    if not metricas or idx >= len(metricas):
        return None
    fmt = metricas[idx].get("formatado")
    if fmt:
        return parse_valor_em_reais(fmt)
    val = metricas[idx].get("valor")
    return round(float(val), 2) if val is not None else None


def preencher_se_nulo(row, campo, valor):
    if campo in row and row[campo] is None and valor is not None:
        row[campo] = valor


def extrair_pares_detalhes_com_contexto(detalhes, titulo_quadro=""):
    res = {}
    if not detalhes:
        return res
    is_estado_card = "do estado" in titulo_quadro.lower()

    for i, item in enumerate(detalhes[:-1]):
        item_clean = item.strip()
        val = parse_valor_com_escala_mi(detalhes[i + 1])
        low = item_clean.lower()

        if low in ("receita prevista", "receita prevista inicial"):
            res["receita_prevista_mi"] = val
        elif low == "receita arrecadada":
            res["receita_arrecadada_mi"] = val
        elif low == "receita média mensal":
            res["receita_media_mensal_mi"] = val
        elif low in ("despesa prevista", "despesa anual prevista"):
            res["despesa_prevista_mi"] = val
        elif low == "despesa empenhada":
            res["despesa_empenhada_mi"] = val
        elif low == "despesa liquidada":
            res["despesa_liquidada_mi"] = val
        elif low == "despesa paga":
            res["despesa_paga_mi"] = val
        elif low == "despesa média mensal":
            res["despesa_media_mensal_mi"] = val
        elif low == "iptu":
            res["rec_iptu_mi"] = val
        elif low == "itbi":
            res["rec_itbi_mi"] = val
        elif low == "iss":
            res["rec_iss_mi"] = val
        elif low == "icms":
            res["rec_icms_mi"] = val
        elif low == "ipva":
            res["rec_ipva_mi"] = val
        elif low == "itcd":
            res["rec_itcd_mi"] = val
        elif low in ("fmp", "fpm"):
            res["rec_fpm_mi"] = val
        elif low == "fpe + ipi + cide":
            res["rec_fpe_ipi_cide_mi"] = val
        elif low == "sus":
            res["rec_sus_mi"] = val
        elif low == "fundeb":
            res["rec_fundeb_mi"] = val
        elif low in ("convênios", "convênio"):
            if is_estado_card:
                res["rec_convenios_estado_mi"] = val
            else:
                res["rec_convenios_uniao_mi"] = val
        elif low in ("royalties", "petróleo"):
            if is_estado_card:
                res["rec_royalties_estado_mi"] = val
            else:
                res["rec_royalties_uniao_mi"] = val
        elif low == "diárias":
            res["desp_diarias_mi"] = val
        elif low == "material permanente":
            res["desp_material_permanente_mi"] = val
        elif low in ("obras", "obras e instalações"):
            res["desp_obras_mi"] = val
        elif low == "material de consumo":
            res["desp_material_consumo_mi"] = val
        elif low == "amortização/juros/encargos da dívida":
            res["desp_divida_juros_mi"] = val
        elif low == "designação temporária":
            res["desp_designacao_temporaria_mi"] = val
        elif low in ("serviços de terceiros – pj", "serviços de terceiros - pj"):
            res["desp_servicos_terceiros_pj_mi"] = val
        elif low == "pessoal e encargos sociais":
            res["desp_pessoal_encargos_mi"] = val
    return res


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


def salvar_tabela(linhas, colunas, caminho_json, caminho_csv):
    registros = [{c: row.get(c) for c in colunas} for row in linhas]

    with open(caminho_json, "w", encoding="utf-8") as f:
        json.dump(registros, f, ensure_ascii=False, indent=2)

    with open(caminho_csv, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=colunas)
        writer.writeheader()
        for r in registros:
            writer.writerow({k: ("" if v is None else v) for k, v in r.items()})

    colunas_dados = [c for c in colunas if c not in COLUNAS_ID]
    total_celulas = len(registros) * len(colunas_dados)
    preenchidas = sum(1 for r in registros for c in colunas_dados if r[c] is not None)
    pct = (preenchidas / total_celulas * 100.0) if total_celulas else 0.0
    print(f"[TABULAR] {os.path.basename(caminho_csv)}: {len(registros)} linhas | preenchimento: {pct:.1f}%")


def exportar_tabular(base_consolidada):
    """Gera os 5 arquivos tabulares separados + tce_es_tabular.json/csv completos."""
    todas_colunas = COLUNAS_ID + [c for cols in GRUPOS_TABULARES.values() for c in cols]
    linhas = []

    for slug, ent in sorted(base_consolidada.get("entes", {}).items()):
        nome = ent.get("nome", slug)
        tipo = ent.get("tipo", "Município")
        ibge = MAPA_SLUG_IBGE.get(slug, "")

        for ano_str, pags in sorted(ent.get("anos", {}).items()):
            ano_int = int(ano_str) if str(ano_str).isdigit() else ano_str
            row = {c: None for c in todas_colunas}
            row.update({
                "codigo_ibge": ibge,
                "ente": nome,
                "tipo": tipo,
                "ano": ano_int,
            })

            rec = pags.get("receitas", {})
            desp = pags.get("despesas", {})
            vg = pags.get("visaoGeral", {})
            div = pags.get("dividaConsolidada", {})
            fun = pags.get("fundeb", {})
            rcl = pags.get("receitaCorrenteLiquida", {})

            # 1. APIs exatas
            for k_api, v_api in rec.get("series_api", {}).items():
                if "GetReceitaXDespesaPorEsferaAdministrativa" in k_api and isinstance(v_api, dict):
                    r_obj = v_api.get("receita", {})
                    d_obj = v_api.get("despesa", {})
                    if r_obj.get("previsaoInicial") is not None:
                        row["receita_prevista_mi"] = round(float(r_obj["previsaoInicial"]) / 1e6, 4)
                    if r_obj.get("arrecadada") is not None:
                        row["receita_arrecadada_mi"] = round(float(r_obj["arrecadada"]) / 1e6, 4)
                    if d_obj.get("previsaoInicial") is not None:
                        row["despesa_prevista_mi"] = round(float(d_obj["previsaoInicial"]) / 1e6, 4)
                    if d_obj.get("empenhada") is not None:
                        row["despesa_empenhada_mi"] = round(float(d_obj["empenhada"]) / 1e6, 4)
                    if d_obj.get("liquidada") is not None:
                        row["despesa_liquidada_mi"] = round(float(d_obj["liquidada"]) / 1e6, 4)
                    if d_obj.get("paga") is not None:
                        row["despesa_paga_mi"] = round(float(d_obj["paga"]) / 1e6, 4)
                elif "Receita_GetSumario" in k_api and isinstance(v_api, dict):
                    if v_api.get("mediaMensal") is not None:
                        row["receita_media_mensal_mi"] = round(float(v_api["mediaMensal"]) / 1e6, 4)
                    pc = v_api.get("valorPerCapita") or v_api.get("arrecadadaPerCapita")
                    if pc is not None:
                        row["receita_per_capita_rs"] = round(float(pc), 2)
                    if v_api.get("participacaoMunicipal") is not None:
                        row["receita_participacao_mun_pct"] = round(float(v_api["participacaoMunicipal"]), 4)
                    if v_api.get("rankingMunicipal") is not None:
                        row["receita_ranking_mun"] = int(v_api["rankingMunicipal"])
                elif "GetValoresComposicaoDonut" in k_api and isinstance(v_api, list):
                    for item in v_api:
                        nm = (item.get("name") or "").lower()
                        val_mi = round(float(item.get("value", 0)) / 1e6, 4)
                        if "próprias" in nm:
                            row["rec_propria_mi"] = val_mi
                        elif "do estado" in nm:
                            row["rec_transf_estado_mi"] = val_mi
                        elif "da união" in nm:
                            row["rec_transf_uniao_mi"] = val_mi
                        elif "crédito" in nm:
                            row["rec_operacoes_credito_mi"] = val_mi
                        elif "intraorçamentárias" in nm:
                            row["rec_intraorcamentaria_mi"] = val_mi
                        elif "outras transferências" in nm:
                            row["rec_outras_transf_mi"] = val_mi
                elif "GetTreemapReceitaArrecadadaPorClassificacaoNatureza" in k_api and isinstance(v_api, list):
                    for n1 in v_api:
                        c1 = str(n1.get("codigo", ""))
                        v1_mi = round(float(n1.get("value", 0)) / 1e6, 4)
                        if c1 == "1":
                            row["rec_correntes_total_mi"] = v1_mi
                        elif c1 == "2":
                            row["rec_capital_total_mi"] = v1_mi
                        for n2 in n1.get("data", []) or []:
                            c2 = str(n2.get("codigo", ""))
                            v2_mi = round(float(n2.get("value", 0)) / 1e6, 4)
                            if c2 == "11":
                                row["rec_impostos_taxas_total_mi"] = v2_mi
                            elif c2 == "12":
                                row["rec_contribuicoes_total_mi"] = v2_mi
                            elif c2 == "13":
                                row["rec_patrimonial_total_mi"] = v2_mi
                            elif c2 == "16":
                                row["rec_servicos_total_mi"] = v2_mi
                            elif c2 == "17":
                                row["rec_transf_correntes_total_mi"] = v2_mi
                            elif c2 == "19":
                                row["rec_outras_correntes_total_mi"] = v2_mi

            for k_api, v_api in desp.get("series_api", {}).items():
                if "GetSumarioLiquidada" in k_api and isinstance(v_api, dict):
                    if v_api.get("mediaMensal") is not None:
                        row["despesa_media_mensal_mi"] = round(float(v_api["mediaMensal"]) / 1e6, 4)
                    pc = v_api.get("valorPerCapita") or v_api.get("liquidadaPerCapita")
                    if pc is not None:
                        row["despesa_per_capita_rs"] = round(float(pc), 2)
                    if v_api.get("participacaoMunicipal") is not None:
                        row["despesa_participacao_mun_pct"] = round(float(v_api["participacaoMunicipal"]), 4)
                    if v_api.get("rankingMunicipal") is not None:
                        row["despesa_ranking_mun"] = int(v_api["rankingMunicipal"])
                elif "GetMaioresDespesasLiquidadasPorFuncao" in k_api and isinstance(v_api, list):
                    for item in v_api:
                        nm = (item.get("name") or "").lower()
                        val_mi = round(float(item.get("value", 0)) / 1e6, 4)
                        if "educação" in nm:
                            row["desp_func_educacao_mi"] = val_mi
                        elif "saúde" in nm:
                            row["desp_func_saude_mi"] = val_mi
                        elif "administração" in nm:
                            row["desp_func_administracao_mi"] = val_mi
                        elif "urbanismo" in nm:
                            row["desp_func_urbanismo_mi"] = val_mi
                        elif "assistência social" in nm:
                            row["desp_func_assistencia_social_mi"] = val_mi
                        elif "outras" in nm:
                            row["desp_func_outras_mi"] = val_mi

            # 2. Quadros da Tela (todos os entes e anos)
            for q in (rec.get("quadros") or rec.get("quadros_extraidos_tela") or []):
                parts = [p.strip() for p in q.get("titulo", "").split("|")]
                metricas = q.get("metricas") or []
                if len(parts) >= 2 and parts[0] == "Receitas Arrecadadas":
                    preencher_se_nulo(row, "receita_arrecadada_mi", parse_valor_com_escala_mi(parts[1]))
                    if tipo == "Município" and len(metricas) >= 6:
                        preencher_se_nulo(row, "receita_participacao_mun_pct", metricas[1]["valor"])
                        preencher_se_nulo(row, "receita_ranking_mun", int(metricas[2]["valor"]))
                        preencher_se_nulo(row, "receita_per_capita_rs", metric_reais(metricas, 3))
                    elif tipo == "Estado" and len(metricas) >= 4:
                        preencher_se_nulo(row, "receita_prevista_mi", metric_mi(metricas, 1))
                        preencher_se_nulo(row, "receita_media_mensal_mi", metric_mi(metricas, 2))
                        preencher_se_nulo(row, "receita_per_capita_rs", metric_reais(metricas, 3))

            for q in (desp.get("quadros") or desp.get("quadros_extraidos_tela") or []):
                parts = [p.strip() for p in q.get("titulo", "").split("|")]
                metricas = q.get("metricas") or []
                if len(parts) >= 2 and parts[0].lower() == "despesa liquidada":
                    preencher_se_nulo(row, "despesa_liquidada_mi", parse_valor_com_escala_mi(parts[1]))
                    if tipo == "Município" and len(metricas) >= 6:
                        preencher_se_nulo(row, "despesa_participacao_mun_pct", metricas[1]["valor"])
                        preencher_se_nulo(row, "despesa_ranking_mun", int(metricas[2]["valor"]))
                        preencher_se_nulo(row, "despesa_per_capita_rs", metric_reais(metricas, 3))
                    elif tipo == "Estado" and len(metricas) >= 4:
                        preencher_se_nulo(row, "despesa_prevista_mi", metric_mi(metricas, 1))
                        preencher_se_nulo(row, "despesa_media_mensal_mi", metric_mi(metricas, 2))
                        preencher_se_nulo(row, "despesa_per_capita_rs", metric_reais(metricas, 3))

            ref_mi = row["receita_arrecadada_mi"]

            for q in (vg.get("quadros") or vg.get("quadros_extraidos_tela") or []):
                titulo = q.get("titulo", "")
                parts = [p.strip() for p in titulo.split("|")]
                detalhes = q.get("detalhes") or []
                metricas = q.get("metricas") or []

                if parts[0] in ("Receita X Despesa", "Receita prevista", "Receita prevista inicial"):
                    if detalhes:
                        for k, v in extrair_pares_detalhes_com_contexto(detalhes, titulo).items():
                            preencher_se_nulo(row, k, v)
                    elif len(metricas) >= 4 and parts[0] == "Receita X Despesa":
                        preencher_se_nulo(row, "receita_prevista_mi", metric_mi(metricas, 0, ref_mi))
                        preencher_se_nulo(row, "despesa_prevista_mi", metric_mi(metricas, 2, ref_mi))

                if len(parts) >= 2:
                    label, val_str = parts[0], parts[1]
                    v_num = parse_valor_com_escala_mi(val_str)
                    mapa_vg = {
                        "Saúde": "saude_pct",
                        "Educação": "educacao_pct",
                        "Pessoal - Consolidado": "pessoal_consolidado_pct",
                        "Pessoal - Executivo": "pessoal_executivo_pct",
                        "Pessoal - Legislativo": "pessoal_legislativo_pct",
                        "Pessoal - Judiciário": "pessoal_judiciario_pct",
                        "Pessoal - Ministério Público": "pessoal_mp_pct",
                        "Pessoal - Tribunal de Contas": "pessoal_tce_pct",
                        "Desp. x receitas correntes": "desp_x_rec_correntes_pct",
                        "Dívida Consolidada Líquida": "divida_consolidada_liquida_pct",
                    }
                    if label in mapa_vg:
                        preencher_se_nulo(row, mapa_vg[label], v_num)

            for q in (rec.get("quadros") or rec.get("quadros_extraidos_tela") or []):
                titulo = q.get("titulo", "")
                parts = [p.strip() for p in titulo.split("|")]
                detalhes = q.get("detalhes") or []
                metricas = q.get("metricas") or []

                if detalhes:
                    for k, v in extrair_pares_detalhes_com_contexto(detalhes, titulo).items():
                        preencher_se_nulo(row, k, v)
                else:
                    if parts[0] == "Receitas próprias do Município em destaque" and len(metricas) >= 3:
                        preencher_se_nulo(row, "rec_iptu_mi", metric_mi(metricas, 0, ref_mi))
                        preencher_se_nulo(row, "rec_itbi_mi", metric_mi(metricas, 1, ref_mi))
                        preencher_se_nulo(row, "rec_iss_mi", metric_mi(metricas, 2, ref_mi))
                    elif parts[0] == "Receitas próprias do Estado em destaque" and len(metricas) >= 3:
                        preencher_se_nulo(row, "rec_icms_mi", metric_mi(metricas, 0, ref_mi))
                        preencher_se_nulo(row, "rec_ipva_mi", metric_mi(metricas, 1, ref_mi))
                        preencher_se_nulo(row, "rec_itcd_mi", metric_mi(metricas, 2, ref_mi))
                    elif parts[0] == "Transferências do Estado em destaque" and len(metricas) >= 3:
                        preencher_se_nulo(row, "rec_icms_mi", metric_mi(metricas, 0, ref_mi))
                        preencher_se_nulo(row, "rec_ipva_mi", metric_mi(metricas, 1, ref_mi))
                        preencher_se_nulo(row, "rec_convenios_estado_mi", metric_mi(metricas, 2, ref_mi))
                        if len(metricas) >= 4:
                            preencher_se_nulo(row, "rec_royalties_estado_mi", metric_mi(metricas, 3, ref_mi))
                    elif parts[0] == "Transferências da União em destaque" and len(metricas) >= 3:
                        if tipo == "Estado" and len(metricas) >= 4:
                            preencher_se_nulo(row, "rec_fpe_ipi_cide_mi", metric_mi(metricas, 0, ref_mi))
                            preencher_se_nulo(row, "rec_sus_mi", metric_mi(metricas, 1, ref_mi))
                            preencher_se_nulo(row, "rec_fundeb_mi", metric_mi(metricas, 2, ref_mi))
                            preencher_se_nulo(row, "rec_royalties_uniao_mi", metric_mi(metricas, 3, ref_mi))
                        else:
                            preencher_se_nulo(row, "rec_fpm_mi", metric_mi(metricas, 0, ref_mi))
                            preencher_se_nulo(row, "rec_convenios_uniao_mi", metric_mi(metricas, 1, ref_mi))
                            preencher_se_nulo(row, "rec_royalties_uniao_mi", metric_mi(metricas, 2, ref_mi))

            for q in (desp.get("quadros") or desp.get("quadros_extraidos_tela") or []):
                titulo = q.get("titulo", "")
                parts = [p.strip() for p in titulo.split("|")]
                detalhes = q.get("detalhes") or []
                metricas = q.get("metricas") or []

                if detalhes:
                    for k, v in extrair_pares_detalhes_com_contexto(detalhes, titulo).items():
                        preencher_se_nulo(row, k, v)
                else:
                    if parts[0] == "Despesas em destaque" and len(metricas) >= 4:
                        preencher_se_nulo(row, "desp_diarias_mi", metric_mi(metricas, 0, ref_mi))
                        preencher_se_nulo(row, "desp_material_permanente_mi", metric_mi(metricas, 1, ref_mi))
                        preencher_se_nulo(row, "desp_obras_mi", metric_mi(metricas, 2, ref_mi))
                        preencher_se_nulo(row, "desp_material_consumo_mi", metric_mi(metricas, 3, ref_mi))
                    elif parts[0] == "Despesas liquidadas em destaque" and len(metricas) >= 6:
                        preencher_se_nulo(row, "desp_divida_juros_mi", metric_mi(metricas, 0, ref_mi))
                        preencher_se_nulo(row, "desp_designacao_temporaria_mi", metric_mi(metricas, 1, ref_mi))
                        preencher_se_nulo(row, "desp_diarias_mi", metric_mi(metricas, 2, ref_mi))
                        preencher_se_nulo(row, "desp_obras_mi", metric_mi(metricas, 3, ref_mi))
                        preencher_se_nulo(row, "desp_servicos_terceiros_pj_mi", metric_mi(metricas, 4, ref_mi))
                        preencher_se_nulo(row, "desp_pessoal_encargos_mi", metric_mi(metricas, 5, ref_mi))

            if row["divida_consolidada_liquida_pct"] is None:
                for q in (div.get("quadros") or div.get("quadros_extraidos_tela") or []):
                    parts = [p.strip() for p in q.get("titulo", "").split("|")]
                    if len(parts) >= 2 and parts[0] == "Limite da LRF":
                        row["divida_consolidada_liquida_pct"] = parse_valor_com_escala_mi(parts[1])
                        break

            # FUNDEB: leitura separada por rótulo em 'detalhes' com fallback por posição
            for q in (fun.get("quadros") or fun.get("quadros_extraidos_tela") or []):
                parts = [p.strip() for p in q.get("titulo", "").split("|")]
                detalhes = q.get("detalhes") or []
                metricas = q.get("metricas") or []

                if len(parts) >= 2 and parts[0] == "Aplicação no Magistério":
                    preencher_se_nulo(row, "fundeb_magisterio_pct", parse_valor_com_escala_mi(parts[1]))

                    if detalhes:
                        for i, item in enumerate(detalhes[:-1]):
                            low = item.strip().lower()
                            val = parse_valor_com_escala_mi(detalhes[i + 1])
                            if any(k in low for k in ("recebido", "receita do fundeb", "total recebido")):
                                preencher_se_nulo(row, "fundeb_recebido_mi", val)
                            elif any(k in low for k in ("destinado", "aplicado", "magistério", "remuneração")):
                                preencher_se_nulo(row, "fundeb_destinado_magisterio_mi", val)

                    if tipo == "Município" and len(metricas) >= 4:
                        preencher_se_nulo(row, "fundeb_recebido_mi", metric_mi(metricas, 2, ref_mi))
                        preencher_se_nulo(row, "fundeb_destinado_magisterio_mi", metric_mi(metricas, 3, ref_mi))
                    elif tipo == "Estado" and len(metricas) >= 3:
                        if len(metricas) >= 4:
                            preencher_se_nulo(row, "fundeb_recebido_mi", metric_mi(metricas, 2, ref_mi))
                            preencher_se_nulo(row, "fundeb_destinado_magisterio_mi", metric_mi(metricas, 3, ref_mi))
                        else:
                            preencher_se_nulo(row, "fundeb_destinado_magisterio_mi", metric_mi(metricas, 2, ref_mi))
                    break

            for q in (rcl.get("quadros") or rcl.get("quadros_extraidos_tela") or []):
                parts = [p.strip() for p in q.get("titulo", "").split("|")]
                detalhes = q.get("detalhes") or []
                if len(detalhes) >= 3:
                    if parts[0] == "Receita Corrente Líquida":
                        preencher_se_nulo(row, "rcl_mi", parse_valor_com_escala_mi(detalhes[2]))
                    elif parts[0] == "Receita Corrente Líquida Ajustada (Endividamento)":
                        preencher_se_nulo(row, "rcl_ajustada_endividamento_mi", parse_valor_com_escala_mi(detalhes[2]))
                    elif parts[0] == "Receita Corrente Líquida Ajustada (Pessoal)":
                        preencher_se_nulo(row, "rcl_ajustada_pessoal_mi", parse_valor_com_escala_mi(detalhes[2]))

            # 3. Campos calculados
            if row["receita_arrecadada_mi"] is not None and row["despesa_liquidada_mi"] is not None:
                row["saldo_orcamentario_mi"] = round(
                    row["receita_arrecadada_mi"] - row["despesa_liquidada_mi"], 4
                )

            roy_est = row["rec_royalties_estado_mi"]
            roy_uni = row["rec_royalties_uniao_mi"]
            if roy_est is not None or roy_uni is not None:
                row["rec_royalties_total_mi"] = round((roy_est or 0.0) + (roy_uni or 0.0), 4)

            linhas.append(row)

    # 4. Salva os 5 arquivos separados por categoria
    for nome_grupo, cols_grupo in GRUPOS_TABULARES.items():
        salvar_tabela(
            linhas,
            COLUNAS_ID + cols_grupo,
            os.path.join(PASTA_DADOS, f"{nome_grupo}.json"),
            os.path.join(PASTA_DADOS, f"{nome_grupo}.csv"),
        )

    # 5. Mantém o arquivo consolidado completo
    salvar_tabela(linhas, todas_colunas, ARQUIVO_JSON_TABULAR, ARQUIVO_CSV_TABULAR)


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
                    "detalhes": q["linhas"],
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
