from pathlib import Path


# =============================================================================
# PROJETO PRÉ-TRADE
# SCRIPT 00 - CRIAR ESTRUTURA DE PASTAS
# =============================================================================

CORE_DIR = Path(r"X:\Projeto_Pre_Trade")

PASTAS = [
    CORE_DIR,
    CORE_DIR / "entrada",
    CORE_DIR / "entrada" / "everysk",
    CORE_DIR / "saida",
    CORE_DIR / "saida" / "everysk",
    CORE_DIR / "saida" / "logs",
    CORE_DIR / "saida" / "validacoes",
    CORE_DIR / "banco",
    CORE_DIR / "everysk",
    CORE_DIR / "everysk" / "chrome_profile_everysk",
    CORE_DIR / "pre_trade",
]

def main():
    print("=" * 100)
    print("CRIANDO ESTRUTURA DO PROJETO PRÉ-TRADE")
    print("=" * 100)

    for pasta in PASTAS:
        pasta.mkdir(parents=True, exist_ok=True)
        print("OK:", pasta)

    print()
    print("Estrutura criada com sucesso em:")
    print(CORE_DIR)


if __name__ == "__main__":
    main()
