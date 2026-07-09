from pathlib import Path
import sqlite3
import re
import pandas as pd


CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"
TABELA_ATIVOS = "everysk_ativos_consolidado"


def normalizar_texto(txt) -> str:
    if txt is None:
        return ""
    txt = str(txt).strip().lower()
    for antigo, novo in {
        "ç": "c", "ã": "a", "á": "a", "à": "a", "â": "a",
        "é": "e", "ê": "e", "í": "i", "ó": "o", "ô": "o",
        "õ": "o", "ú": "u",
    }.items():
        txt = txt.replace(antigo, novo)
    return re.sub(r"\s+", " ", txt)


def parse_numero(valor):
    if valor is None:
        return None
    try:
        if pd.isna(valor):
            return None
    except Exception:
        pass
    if isinstance(valor, (int, float)):
        return float(valor)

    txt = str(valor).strip()
    if not txt or txt.lower() in ["-", "no result", "no value", "nan", "none"]:
        return None

    txt = txt.replace("%", "").replace("R$", "").replace("$", "").strip()
    txt = re.sub(r"[^\d,\.\-\+eE]", "", txt)

    if not txt:
        return None

    if "," in txt and "." in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")

    try:
        return float(txt)
    except Exception:
        return None


def encontrar_coluna(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    mapa = {normalizar_texto(c): c for c in df.columns}
    for candidato in candidatos:
        chave = normalizar_texto(candidato)
        if chave in mapa:
            return mapa[chave]
    return None


def formatar_moeda(valor) -> str:
    if valor is None or pd.isna(valor):
        return "-"
    return f"R$ {float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def carregar_ativo_sql(data_base: str, fundo: str, ativo: str):
    query = f"""
        SELECT *
        FROM "{TABELA_ATIVOS}"
        WHERE CAST(Data_Base AS TEXT) = ?
          AND CAST(Fundo AS TEXT) = ?
          AND UPPER(CAST(Ativo AS TEXT)) = UPPER(?)
    """

    with sqlite3.connect(BANCO) as conn:
        df = pd.read_sql_query(
            query,
            conn,
            params=[str(data_base), str(fundo), str(ativo)],
        )

    return df


def consolidar_teste(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df

    base = df.copy()

    col_ativo = encontrar_coluna(base, ["Ativo"])
    col_emissor = encontrar_coluna(base, ["Emissor"])
    col_valor = encontrar_coluna(base, ["Valor $", "Valor"])
    col_pct = encontrar_coluna(base, ["Valor %"])
    col_exp = encontrar_coluna(base, ["Exposição", "Exposicao"])

    base["valor_financeiro_num"] = base[col_valor].map(parse_numero) if col_valor else None
    base["valor_pct_num"] = base[col_pct].map(parse_numero) if col_pct else None
    base["exposicao_pct_num"] = base[col_exp].map(parse_numero) if col_exp else None

    grupo = [c for c in [col_ativo, col_emissor] if c]

    if not grupo:
        return base

    def menor_positivo(s):
        nums = pd.to_numeric(s, errors="coerce").dropna()
        if nums.empty:
            return None
        positivos = nums[nums > 0]
        if not positivos.empty:
            return float(positivos.min())
        return float(nums.abs().min())

    out = (
        base.groupby(grupo, dropna=False)
        .agg(
            valor_min_positivo=("valor_financeiro_num", menor_positivo),
            valor_max=("valor_financeiro_num", "max"),
            valor_soma=("valor_financeiro_num", "sum"),
            pct_min_positivo=("valor_pct_num", menor_positivo),
            exp_min_positivo=("exposicao_pct_num", menor_positivo),
            qtd_linhas=("valor_financeiro_num", "size"),
        )
        .reset_index()
    )

    return out


def main():
    print("=" * 100)
    print("TESTE ISOLADO APP x SQL - PRÉ-TRADE")
    print("=" * 100)
    print("Banco:", BANCO)
    print()

    data_base = input("Data_Base [20260601]: ").strip() or "20260601"
    fundo = input("Fundo [ARTESANAL_PREV_FIM]: ").strip() or "ARTESANAL_PREV_FIM"
    ativo = input("Ativo [VAMO22]: ").strip() or "VAMO22"

    df = carregar_ativo_sql(data_base, fundo, ativo)

    print()
    print("=" * 100)
    print("BASE BRUTA DO SQL")
    print("=" * 100)
    print("Linhas retornadas:", len(df))

    if df.empty:
        print("Nenhuma linha encontrada.")
        return

    cols = [
        c for c in [
            "Data_Base", "Fundo", "CNPJ_Fundo", "Ativo", "Emissor",
            "Tipo Instrumento", "Subtipo Instrumento", "Classe Ativo",
            "Subclasse Ativo", "Tipo Emissor", "Valor $", "Valor %", "Exposição",
        ]
        if c in df.columns
    ]

    print(df[cols].to_string(index=False))

    out = consolidar_teste(df)

    print()
    print("=" * 100)
    print("CONSOLIDAÇÃO DE TESTE")
    print("=" * 100)

    if not out.empty:
        print(out.to_string(index=False))

        valor = out.loc[0, "valor_min_positivo"]
        print()
        print("Valor que o app DEVERIA mostrar:", formatar_moeda(valor))

    saida = CORE_DIR / "saida" / "validacoes" / f"teste_sql_ativo_{data_base}_{fundo}_{ativo}.xlsx"
    saida.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="SQL_Bruto", index=False)
        out.to_excel(writer, sheet_name="Consolidado_Teste", index=False)

    print()
    print("Excel gerado:")
    print(saida)


if __name__ == "__main__":
    main()
