# -*- coding: utf-8 -*-
"""
Importa a base de ISIN da B3 de um Excel para um banco SQLite.

Como usar:
1) Ajuste os caminhos em CAMINHO_EXCEL e CAMINHO_SQLITE.
2) Rode no VS Code/terminal:
   python importar_isin_b3_para_sqlite.py

O script cria/atualiza a tabela `isin_b3` usando ISIN como chave.
Se o ISIN já existir no banco, ele atualiza os campos.
"""

from pathlib import Path
import re
import sqlite3
import pandas as pd

# =============================================================================
# CONFIGURAÇÕES
# =============================================================================
CAMINHO_EXCEL = Path(r"C:\Users\lemuel.dias\Downloads\base_isin_b3_tratada.xlsx")
CAMINHO_SQLITE = Path(r"C:\Users\lemuel.dias\Desktop\base_isin_b3.sqlite")

ABA_EXCEL = "Sheet1"
TABELA_DESTINO = "isin_b3"

# Se quiser apagar a tabela e recarregar do zero, mude para True.
RECRIAR_TABELA = False

# =============================================================================
# FUNÇÕES AUXILIARES
# =============================================================================
def somente_digitos(valor) -> str | None:
    """Mantém apenas números. Retorna None se ficar vazio."""
    if pd.isna(valor):
        return None
    s = re.sub(r"\D+", "", str(valor))
    return s if s else None


def limpar_texto(valor) -> str | None:
    """Converte NaN/vazio em None e aplica strip em textos."""
    if pd.isna(valor):
        return None
    s = str(valor).strip()
    if s == "" or s.lower() in {"nan", "none", "nat"}:
        return None
    return s


def normalizar_cnpj_14(valor) -> str | None:
    """Normaliza CNPJ como texto de 14 dígitos quando possível."""
    s = somente_digitos(valor)
    if not s:
        return None
    return s.zfill(14)[-14:]


def normalizar_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    # Padroniza nomes das colunas para evitar espaços acidentais.
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # Garante que ISIN esteja limpo e em maiúsculas.
    if "ISIN" not in df.columns:
        raise ValueError("A coluna obrigatória 'ISIN' não foi encontrada no Excel.")

    df["ISIN"] = df["ISIN"].map(limpar_texto).str.upper()
    df = df[df["ISIN"].notna()].copy()

    # Normaliza CNPJs sem perder zeros à esquerda.
    for col in ["CNPJ_Extraido_Linha", "CNPJ_Emissor", "CNPJ_Fundo_DePara"]:
        if col in df.columns:
            df[col + "_Limpo"] = df[col].map(normalizar_cnpj_14)

    # Campos que são códigos precisam ficar como texto para não perder zeros.
    for col in [
        "Codigo_Emissor_ISIN",
        "Codigo_Curto_Everysk",
        "Especie_Seq_ISIN",
        "Digito_ISIN",
        "Codigo_Emissor_Aproximado",
        "Linha_Numero",
    ]:
        if col in df.columns:
            df[col] = df[col].map(limpar_texto)

    # Limpa textos gerais.
    for col in df.columns:
        if df[col].dtype == "object":
            df[col] = df[col].map(limpar_texto)

    # Evita erro de chave duplicada: fica com a última linha de cada ISIN.
    df = df.drop_duplicates(subset=["ISIN"], keep="last").reset_index(drop=True)
    return df


def inferir_tipo_sql(coluna: str) -> str:
    # Para base de códigos, TEXT é mais seguro que INTEGER, pois preserva zeros e formatação.
    # SQLite permite comparar/joinar texto normalmente.
    return "TEXT"


def criar_ou_atualizar_tabela(conn: sqlite3.Connection, df: pd.DataFrame) -> None:
    cur = conn.cursor()

    if RECRIAR_TABELA:
        cur.execute(f'DROP TABLE IF EXISTS "{TABELA_DESTINO}"')

    col_defs = []
    for col in df.columns:
        if col == "ISIN":
            col_defs.append('"ISIN" TEXT PRIMARY KEY')
        else:
            col_defs.append(f'"{col}" {inferir_tipo_sql(col)}')

    sql_create = f'''
    CREATE TABLE IF NOT EXISTS "{TABELA_DESTINO}" (
        {", ".join(col_defs)}
    )
    '''
    cur.execute(sql_create)

    # Se a tabela já existia e o Excel trouxe colunas novas, adiciona automaticamente.
    cur.execute(f'PRAGMA table_info("{TABELA_DESTINO}")')
    colunas_existentes = {row[1] for row in cur.fetchall()}

    for col in df.columns:
        if col not in colunas_existentes:
            cur.execute(f'ALTER TABLE "{TABELA_DESTINO}" ADD COLUMN "{col}" {inferir_tipo_sql(col)}')

    cur.execute(f'CREATE UNIQUE INDEX IF NOT EXISTS idx_{TABELA_DESTINO}_isin ON "{TABELA_DESTINO}" ("ISIN")')
    conn.commit()


def upsert_dataframe(conn: sqlite3.Connection, df: pd.DataFrame) -> None:
    colunas = list(df.columns)
    colunas_sql = ", ".join([f'"{c}"' for c in colunas])
    placeholders = ", ".join([":" + c for c in colunas])

    update_cols = [c for c in colunas if c != "ISIN"]
    update_sql = ", ".join([f'"{c}" = excluded."{c}"' for c in update_cols])

    sql = f'''
    INSERT INTO "{TABELA_DESTINO}" ({colunas_sql})
    VALUES ({placeholders})
    ON CONFLICT("ISIN") DO UPDATE SET
        {update_sql}
    '''

    registros = df.where(pd.notna(df), None).to_dict(orient="records")
    conn.executemany(sql, registros)
    conn.commit()


def criar_views_auxiliares(conn: sqlite3.Connection) -> None:
    """Views leves para facilitar consulta no DBeaver/SQLite."""
    conn.execute(f'DROP VIEW IF EXISTS vw_{TABELA_DESTINO}_consulta')
    conn.execute(f'''
    CREATE VIEW vw_{TABELA_DESTINO}_consulta AS
    SELECT
        ISIN,
        Codigo_Curto_Everysk,
        Nome_Display_Final,
        Nome_Display_B3,
        Nome_Ativo_Aproximado,
        CNPJ_Emissor_Limpo,
        CNPJ_Emissor_Formatado,
        Nome_Emissor_Aproximado,
        Fonte,
        Fonte_Nome_Final,
        Data_Carga
    FROM "{TABELA_DESTINO}"
    ''')
    conn.commit()


def main() -> None:
    if not CAMINHO_EXCEL.exists():
        raise FileNotFoundError(f"Excel não encontrado: {CAMINHO_EXCEL}")

    CAMINHO_SQLITE.parent.mkdir(parents=True, exist_ok=True)

    print(f"Lendo Excel: {CAMINHO_EXCEL}")
    df = pd.read_excel(CAMINHO_EXCEL, sheet_name=ABA_EXCEL, dtype=object)
    df = normalizar_dataframe(df)

    print(f"Linhas válidas para carga: {len(df):,}".replace(",", "."))
    print(f"Banco destino: {CAMINHO_SQLITE}")

    with sqlite3.connect(CAMINHO_SQLITE) as conn:
        criar_ou_atualizar_tabela(conn, df)
        upsert_dataframe(conn, df)
        criar_views_auxiliares(conn)

        total = conn.execute(f'SELECT COUNT(*) FROM "{TABELA_DESTINO}"').fetchone()[0]
        amostra = conn.execute(f'''
            SELECT ISIN, Codigo_Curto_Everysk, Nome_Display_Final, CNPJ_Emissor_Limpo
            FROM vw_{TABELA_DESTINO}_consulta
            LIMIT 5
        ''').fetchall()

    print(f"Carga concluída. Total na tabela {TABELA_DESTINO}: {total:,}".replace(",", "."))
    print("Amostra:")
    for row in amostra:
        print(row)


if __name__ == "__main__":
    main()
