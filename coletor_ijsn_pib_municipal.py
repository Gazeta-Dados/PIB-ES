# ... existing code ...
def salvar_json(caminho, dados):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def salvar_csv(caminho, registros):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    if not registros:
        return
# ... existing code ...
async def main():
    os.makedirs(PASTA_DADOS, exist_ok=True)
    base_bruta = carregar_json(
# ... existing code ...
    anos_mun = sorted({r["ano"] for r in consolidado_mun if r.get("ano")})
    arquivos_gerados = [
        fn for fn in (
            ARQUIVO_BRUTO,
            ARQUIVO_MUN_JSON,
            ARQUIVO_MUN_CSV,
            ARQUIVO_MICRO_JSON,
            ARQUIVO_MICRO_CSV,
        )
        if os.path.exists(fn)
    ]
    print(
        f"[PIB MUNICIPAL] Municípios: {len(consolidado_mun)} registros ({ARQUIVO_MUN_CSV}) | "
        f"Microrregiões: {len(consolidado_micro)} registros ({ARQUIVO_MICRO_CSV}) | "
        f"Anos ({len(anos_mun)}): {anos_mun} | "
        f"Arquivos em {PASTA_DADOS}/: {arquivos_gerados}"
    )


if __name__ == "__main__":
    asyncio.run(main())
