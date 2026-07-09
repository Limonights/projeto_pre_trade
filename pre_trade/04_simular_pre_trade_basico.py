from pathlib import Path
import sqlite3
import re

import pandas as pd


# =============================================================================
# PROJETO PRÉ-TRADE
# SCRIPT 04 - SIMULAÇÃO BÁSICA DE PRÉ-TRADE
# =============================================================================
# Versão inicial:
# - Consulta carteira atual vinda do Everysk;
# - Pergunta fundo, emissor/ativo e valor da ordem;
# - Calcula exposição atual estimada;
# - Calcula exposição pós-trade;
# - Exporta um relatório simples.
#
# Importante:
# Esta primeira versão não substitui o motor formal de enquadramento.
# Ela serve para validar se as bases do Everysk já permitem simulação simples.
# =============================================================================


CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"
PASTA_SAIDA = CORE_DIR / "saida" / "validacoes"

PASTA_SAIDA.mkdir(parents=True, exist_ok=True)


def normalizar_numero(valor):
    """
    Converte números vindos como texto do Excel/Everysk.
    Aceita formatos como:
    1.234.567,89
    1234567.89
    12,34%
    """
    if valor is None:
        return 0.0

    try:
        if pd.isna(valor):
            return 0.0
    except Exception:
        pass

    if isinstance(valor, (int, float)):
        return float(valor)

    txt = str(valor).strip()

    if not txt:
        return 0.0

    txt = txt.replace("%", "").replace("R$", "").strip()
    txt = re.sub(r"[^\d,\.\-]", "", txt)

    if "," in txt and "." in txt:
        txt = txt.replace(".", "").replace(",", ".")
    elif "," in txt:
        txt = txt.replace(",", ".")

    try:
        return float(txt)
    except Exception:
        return 0.0


def carregar_ativos() -> pd.DataFrame:
    if not BANCO.exists():
        raise FileNotFoundError(f"Banco não encontrado: {BANCO}")

    with sqlite3.connect(BANCO) as conn:
        query = """
            SELECT *
            FROM everysk_ativos_consolidado
        """
        return pd.read_sql_query(query, conn)


def encontrar_coluna(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    cols_norm = {str(c).strip().lower(): c for c in df.columns}

    for candidato in candidatos:
        chave = candidato.strip().lower()
        if chave in cols_norm:
            return cols_norm[chave]

    return None


def main():
    df = carregar_ativos()

    if df.empty:
        raise ValueError("Tabela everysk_ativos_consolidado está vazia.")

    col_fundo = encontrar_coluna(df, ["Fundo"])
    col_cnpj = encontrar_coluna(df, ["CNPJ_Fundo"])
    col_ativo = encontrar_coluna(df, ["Ativo"])
    col_emissor = encontrar_coluna(df, ["Emissor"])
    col_valor = encontrar_coluna(df, ["Valor $", "Valor", "Exposição"])
    col_valor_pct = encontrar_coluna(df, ["Valor %"])

    print("=" * 100)
    print("SIMULAÇÃO BÁSICA DE PRÉ-TRADE")
    print("=" * 100)

    fundos = sorted(df[col_fundo].dropna().astype(str).unique().tolist()) if col_fundo else []

    print("Fundos disponíveis na base:")
    for i, fundo in enumerate(fundos[:50], start=1):
        print(f"{i:02d} - {fundo}")

    print()
    fundo_busca = input("Digite parte do nome do fundo ou CNPJ: ").strip()
    emissor_busca = input("Digite parte do emissor ou ativo da ordem: ").strip()
    valor_ordem_txt = input("Digite o valor financeiro da ordem: ").strip()

    valor_ordem = normalizar_numero(valor_ordem_txt)

    filtro_fundo = pd.Series(True, index=df.index)

    if fundo_busca:
        busca = fundo_busca.lower()

        filtro_nome = df[col_fundo].astype(str).str.lower().str.contains(busca, na=False) if col_fundo else False
        filtro_cnpj = df[col_cnpj].astype(str).str.lower().str.contains(busca, na=False) if col_cnpj else False

        filtro_fundo = filtro_nome | filtro_cnpj

    base_fundo = df[filtro_fundo].copy()

    if base_fundo.empty:
        raise ValueError("Nenhum fundo encontrado para a busca informada.")

    base_fundo["valor_financeiro_num"] = base_fundo[col_valor].map(normalizar_numero) if col_valor else 0.0

    pl_estimado = base_fundo["valor_financeiro_num"].sum()

    filtro_ativo = pd.Series(False, index=base_fundo.index)

    if emissor_busca:
        busca = emissor_busca.lower()

        if col_emissor:
            filtro_ativo = filtro_ativo | base_fundo[col_emissor].astype(str).str.lower().str.contains(busca, na=False)

        if col_ativo:
            filtro_ativo = filtro_ativo | base_fundo[col_ativo].astype(str).str.lower().str.contains(busca, na=False)

    base_match = base_fundo[filtro_ativo].copy()

    exposicao_atual = base_match["valor_financeiro_num"].sum() if not base_match.empty else 0.0
    exposicao_pos = exposicao_atual + valor_ordem

    pct_atual = exposicao_atual / pl_estimado if pl_estimado else 0.0
    pct_pos = exposicao_pos / pl_estimado if pl_estimado else 0.0

    resumo = pd.DataFrame([
        {"item": "Busca fundo", "valor": fundo_busca},
        {"item": "Busca emissor/ativo", "valor": emissor_busca},
        {"item": "Valor ordem", "valor": valor_ordem},
        {"item": "PL estimado pela base", "valor": pl_estimado},
        {"item": "Exposição atual encontrada", "valor": exposicao_atual},
        {"item": "% atual estimado", "valor": pct_atual},
        {"item": "Exposição pós-trade", "valor": exposicao_pos},
        {"item": "% pós-trade estimado", "valor": pct_pos},
    ])

    saida = PASTA_SAIDA / "simulacao_pre_trade_basica.xlsx"

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        resumo.to_excel(writer, sheet_name="Resumo", index=False)
        base_fundo.to_excel(writer, sheet_name="Base_Fundo", index=False)
        base_match.to_excel(writer, sheet_name="Ativos_Match", index=False)

    print()
    print("=" * 100)
    print("RESULTADO")
    print("=" * 100)
    print("PL estimado:", f"{pl_estimado:,.2f}")
    print("Exposição atual:", f"{exposicao_atual:,.2f}")
    print("% atual:", f"{pct_atual:.2%}")
    print("Valor ordem:", f"{valor_ordem:,.2f}")
    print("Exposição pós-trade:", f"{exposicao_pos:,.2f}")
    print("% pós-trade:", f"{pct_pos:.2%}")
    print()
    print("Arquivo gerado:")
    print(saida)


if __name__ == "__main__":
    try:
        main()
    except Exception as erro:
        print("=" * 100)
        print("ERRO NA EXECUÇÃO")
        print("=" * 100)
        print(type(erro).__name__)
        print(erro)
        raise
