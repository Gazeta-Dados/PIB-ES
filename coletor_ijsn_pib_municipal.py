# ... existing code ...
GUIAS_IGNORADAS_PREFIXOS = ("capa", "sumário", "sumario", "gráfico", "grafico")


def limpar_texto(txt):
    if txt is None:
        return ""
    return re.sub(r"\s+", " ", str(txt)).strip()


def normalizar_chave_col(txt):
    import unicodedata
    s = "".join(
        c for c in unicodedata.normalize("NFD", limpar_texto(txt).lower())
        if unicodedata.category(c) != "Mn"
    )
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def eh_guia_ignorada(nome_guia):
    n = normalizar_chave_col(nome_guia)
    return not n or any(n.startswith(p) for p in GUIAS_IGNORADAS_PREFIXOS)


def normalizar_numero(val, casas=6):
# ... existing code ...
def mapear_participacao_tabela4(linhas_t4):
    """Extrai participação (%) no PIB estadual por (codigo_ibge, ano) e (microrregiao, ano)."""
    part_mun = {}
    part_micro = {}
    if not linhas_t4:
        return part_mun, part_micro

    header_idx = None
    for idx, r in enumerate(linhas_t4):
        linha_txt = " ".join(normalizar_chave_col(c) for c in r[:6])
        if "microrregioes" in linha_txt or "microrregiao" in linha_txt or "municipio" in linha_txt:
            anos_cnt = sum(1 for c in r if normalizar_numero(c, 0) and 1990 <= int(normalizar_numero(c, 0)) <= 2100)
            if anos_cnt >= 2:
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
        vals_str = [limpar_texto(c) for c in r]
        if not any(vals_str):
            continue
        nome = ""
        cod_ibge = ""
        for c_i, v_str in enumerate(vals_str[:4]):
            n_int = normalizar_numero(v_str, 0)
            if n_int is not None and int(n_int) > 100000:
                cod_ibge = str(int(n_int))
            elif v_str and not nome and (n_int is None or int(n_int) > 2100):
                nome = v_str

        if not nome or normalizar_chave_col(nome).startswith(("total", "fonte")):
            continue

        for c_idx, ano in anos_cols.items():
            if c_idx < len(r):
                pct = normalizar_numero(r[c_idx], 6)
                if pct is not None:
                    if cod_ibge:
                        part_mun[(cod_ibge, ano)] = pct
                    else:
                        part_micro[(normalizar_chave_col(nome), ano)] = pct

    return part_mun, part_micro


def mapear_percapita_micro(linhas_pc):
    """Extrai PIB per capita (R$) por (microrregiao, ano) a partir de BASE_percapita ou Tabela 3/4."""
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
        if len(anos_encontrados) >= 3:
            header_idx = idx
            break
    if header_idx is None:
        return pc_micro

    anos_cols = {}
    for c_idx, val in enumerate(linhas_pc[header_idx]):
        num = normalizar_numero(val, 0)
        if num and 1990 <= int(num) <= 2100:
            anos_cols[c_idx] = int(num)

    for r in linhas_pc[header_idx + 1:]:
        col0 = limpar_texto(r[0] if len(r) > 0 else "")
        col1 = limpar_texto(r[1] if len(r) > 1 else "")
        if not col0 and not col1:
            continue
        if normalizar_chave_col(col1).startswith("total"):
            continue

        cod_micro = normalizar_numero(col0, 0)
        if cod_micro is not None and 1 <= int(cod_micro) <= 20 and col1:
            micro_chave = normalizar_chave_col(col1)
            for c_idx, ano in anos_cols.items():
                if c_idx < len(r):
                    val_pc = normalizar_numero(r[c_idx], 2)
                    if val_pc is not None:
                        pc_micro[(micro_chave, ano)] = val_pc

    return pc_micro


def localizar_guia_por_nomes(guias, nomes_candidatos, fallback_palavras=None):
    for nm in nomes_candidatos:
        for k, v in guias.items():
            if normalizar_chave_col(k) == normalizar_chave_col(nm) and v:
                return k, v
    if fallback_palavras:
        for k, v in guias.items():
            if eh_guia_ignorada(k) or not v:
                continue
            topo = " ".join(
                normalizar_chave_col(c)
                for linha in v[:6]
                for c in linha
                if c is not None
            )
            if all(p in topo for p in fallback_palavras):
                return k, v
    return "", []


def encontrar_indice_coluna(header_row, termos_possiveis, padrao_idx=None):
    for idx, cell in enumerate(header_row):
        ch = normalizar_chave_col(cell)
        if not ch:
            continue
        for termo in termos_possiveis:
            if termo in ch:
                return idx
    return padrao_idx


def processar_tabelas_municipais(doc_bruto):
    guias = {
        k: v for k, v in (doc_bruto.get("guias") or {}).items()
        if not eh_guia_ignorada(k)
    }
    data_pub = doc_bruto.get("data_publicacao", "")
    url_arquivo = doc_bruto.get("url", "")

    _, linhas_t4 = localizar_guia_por_nomes(
        guias,
        ["Tabela 4", "Tabela 3"],
        fallback_palavras=["participacao", "microrregiao"],
    )
    _, linhas_pc = localizar_guia_por_nomes(
        guias,
        ["BASE_percapita", "Tabela 3"],
        fallback_palavras=["per capita", "microrregiao"],
    )

    part_mun, part_micro = mapear_participacao_tabela4(linhas_t4)
    pc_micro = mapear_percapita_micro(linhas_pc)

    # 1. Processa BASE ou Tabela 2 (séries históricas por município)
    registros_mun = []
    _, linhas_base = localizar_guia_por_nomes(
        guias,
        ["BASE", "Tabela 2"],
        fallback_palavras=["municipio", "pib"],
    )

    header_idx = None
    for idx, r in enumerate(linhas_base):
        linha_norm = " ".join(normalizar_chave_col(c) for c in r)
        if ("ano" in linha_norm) and ("municipio" in linha_norm or "ibge" in linha_norm or "pib" in linha_norm):
            header_idx = idx
            break

    if header_idx is not None:
        hdr = linhas_base[header_idx]
        idx_ano = encontrar_indice_coluna(hdr, ["ano de referencia", "ano"], 3)
        idx_cod_mun = encontrar_indice_coluna(hdr, ["codigo do municipio", "cod ibge", "ibge", "codigo"], 6)
        idx_mun = encontrar_indice_coluna(hdr, ["municipio", "nome do municipio"], 7)
        idx_rm = encontrar_indice_coluna(hdr, ["regiao metropolitana", "rm"], 8)
        idx_cod_meso = encontrar_indice_coluna(hdr, ["cod mesorregiao", "codigo da mesorregiao"], 9)
        idx_meso = encontrar_indice_coluna(hdr, ["mesorregiao"], 10)
        idx_cod_micro = encontrar_indice_coluna(hdr, ["cod microrregiao", "codigo da microrregiao"], 11)
        idx_micro = encontrar_indice_coluna(hdr, ["microrregiao"], 12)
        idx_agro = encontrar_indice_coluna(hdr, ["agropecuaria"], 13)
        idx_ind = encontrar_indice_coluna(hdr, ["industria"], 14)
        idx_serv_tot = encontrar_indice_coluna(hdr, ["servicos inclusive", "servicos total", "servicos"], 15)
        idx_serv_priv = encontrar_indice_coluna(hdr, ["servicos exclusive", "servicos privados"], 16)
        idx_adm = encontrar_indice_coluna(hdr, ["administracao", "defesa", "saude e educacao publicas"], 17)
        idx_imp = encontrar_indice_coluna(hdr, ["impostos", "liquidos de subsidios"], 18)
        idx_pib = encontrar_indice_coluna(hdr, ["produto interno bruto", "pib"], 19)
        idx_pop = encontrar_indice_coluna(hdr, ["populacao"], 20)
        idx_pc = encontrar_indice_coluna(hdr, ["per capita"], 21)

        def val_at(r, idx):
            return r[idx] if (idx is not None and 0 <= idx < len(r)) else None

        for r in linhas_base[header_idx + 1:]:
            ano_num = normalizar_numero(val_at(r, idx_ano), 0)
            cod_mun_num = normalizar_numero(val_at(r, idx_cod_mun), 0)
            municipio = limpar_texto(val_at(r, idx_mun))
            if not ano_num or not cod_mun_num or not municipio:
                continue

            ano = int(ano_num)
            cod_ibge = str(int(cod_mun_num))
            microrregiao = limpar_texto(val_at(r, idx_micro))

            vab_agro_mil = normalizar_numero(val_at(r, idx_agro), 4)
            vab_ind_mil = normalizar_numero(val_at(r, idx_ind), 4)
            vab_serv_incl_adm_mil = normalizar_numero(val_at(r, idx_serv_tot), 4)
            vab_serv_excl_adm_mil = normalizar_numero(val_at(r, idx_serv_priv), 4)
            vab_adm_pub_mil = normalizar_numero(val_at(r, idx_adm), 4)
            impostos_liq_mil = normalizar_numero(val_at(r, idx_imp), 4)
            pib_mil = normalizar_numero(val_at(r, idx_pib), 4)
            pop_num = normalizar_numero(val_at(r, idx_pop), 0)
            pop = int(pop_num) if pop_num is not None else None
            pib_per_capita = normalizar_numero(val_at(r, idx_pc), 2)

            pib_mi = round(pib_mil / 1000.0, 6) if pib_mil is not None else None
            part_pct = part_mun.get((cod_ibge, ano))

            cod_meso_num = normalizar_numero(val_at(r, idx_cod_meso), 0)
            cod_micro_num = normalizar_numero(val_at(r, idx_cod_micro), 0)

            registros_mun.append({
                "data_publicacao": data_pub,
                "url_arquivo": url_arquivo,
                "codigo_ibge": cod_ibge,
                "municipio": municipio,
                "regiao_metropolitana": limpar_texto(val_at(r, idx_rm)) or None,
                "codigo_mesorregiao": str(int(cod_meso_num)) if cod_meso_num else "",
                "mesorregiao": limpar_texto(val_at(r, idx_meso)),
                "codigo_microrregiao": int(cod_micro_num) if cod_micro_num else None,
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

    # 2. Processa BASE_Micro ou Tabela 1.2 (10 microrregiões x todos os anos)
    registros_micro = []
    _, linhas_micro = localizar_guia_por_nomes(
        guias,
        ["BASE_Micro", "Tabela 1.2"],
        fallback_palavras=["microrregiao", "pib"],
    )

    header_micro_idx = None
    for idx, r in enumerate(linhas_micro):
        linha_norm = " ".join(normalizar_chave_col(c) for c in r)
        if ("ano" in linha_norm or "microrregiao" in linha_norm) and ("pib" in linha_norm or "agropecuaria" in linha_norm):
            header_micro_idx = idx
            break

    if header_micro_idx is not None:
        hdr_m = linhas_micro[header_micro_idx]
        m_ano = encontrar_indice_coluna(hdr_m, ["ano de referencia", "ano"], 0)
        m_cod = encontrar_indice_coluna(hdr_m, ["codigo", "cod"], 1)
        m_nome = encontrar_indice_coluna(hdr_m, ["microrregiao", "nome"], 2)
        m_agro = encontrar_indice_coluna(hdr_m, ["agropecuaria"], 3)
        m_ind = encontrar_indice_coluna(hdr_m, ["industria"], 4)
        m_serv_tot = encontrar_indice_coluna(hdr_m, ["servicos inclusive", "servicos total", "servicos"], 5)
        m_serv_priv = encontrar_indice_coluna(hdr_m, ["servicos exclusive", "servicos privados"], 6)
        m_adm = encontrar_indice_coluna(hdr_m, ["administracao", "defesa"], 7)
        m_imp = encontrar_indice_coluna(hdr_m, ["impostos", "liquidos"], 8)
        m_pib = encontrar_indice_coluna(hdr_m, ["produto interno bruto", "pib"], 9)

        def mval(r, idx):
            return r[idx] if (idx is not None and 0 <= idx < len(r)) else None

        for r in linhas_micro[header_micro_idx + 1:]:
            ano_str = limpar_texto(mval(r, m_ano))
            if "total" in ano_str.lower():
                continue
            ano_num = normalizar_numero(ano_str, 0)
            cod_micro = normalizar_numero(mval(r, m_cod), 0)
            nome_micro = limpar_texto(mval(r, m_nome))
            if not ano_num or not cod_micro or not nome_micro:
                continue

            ano = int(ano_num)
            pib_mil = normalizar_numero(mval(r, m_pib), 4)
            pib_mi = round(pib_mil / 1000.0, 6) if pib_mil is not None else None
            chave_m = normalizar_chave_col(nome_micro)

            registros_micro.append({
                "data_publicacao": data_pub,
                "codigo_microrregiao": int(cod_micro),
                "microrregiao": nome_micro,
                "ano": ano,
                "pib_mil_rs": pib_mil,
                "pib_mi_rs": pib_mi,
                "participacao_estado_pct": part_micro.get((chave_m, ano)),
                "pib_per_capita_rs": pc_micro.get((chave_m, ano)),
                "vab_agropecuaria_mil_rs": normalizar_numero(mval(r, m_agro), 4),
                "vab_industria_mil_rs": normalizar_numero(mval(r, m_ind), 4),
                "vab_servicos_total_mil_rs": normalizar_numero(mval(r, m_serv_tot), 4),
                "vab_servicos_privados_mil_rs": normalizar_numero(mval(r, m_serv_priv), 4),
                "vab_adm_publica_mil_rs": normalizar_numero(mval(r, m_adm), 4),
                "impostos_liquidos_mil_rs": normalizar_numero(mval(r, m_imp), 4),
            })

    return registros_mun, registros_micro


def mesclar_por_chave(caminho_existente, novos, fn_chave, fn_sort):
# ... existing code ...
    salvar_json(ARQUIVO_MICRO_JSON, consolidado_micro)
    salvar_csv(ARQUIVO_MICRO_CSV, consolidado_micro)

    anos_mun = sorted({r["ano"] for r in consolidado_mun if r.get("ano")})
    print(
        f"[PIB MUNICIPAL] Municípios: {len(consolidado_mun)} registros ({ARQUIVO_MUN_CSV}) | "
        f"Microrregiões: {len(consolidado_micro)} registros ({ARQUIVO_MICRO_CSV}) | "
        f"Anos ({len(anos_mun)}): {anos_mun}"
    )


if __name__ == "__main__":
    asyncio.run(main())
