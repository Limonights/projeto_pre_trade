from pathlib import Path
from datetime import datetime
import sqlite3
import re
import pandas as pd

# =============================================================================
# CONFIGURAÇÕES
# =============================================================================

CORE_DIR = Path(r"X:\Projeto_Pre_Trade")

PASTA_EVERYSK = CORE_DIR / "saida" / "everysk"
PASTA_BANCO = CORE_DIR / "banco"
PASTA_LOGS = CORE_DIR / "saida" / "logs"

BANCO = PASTA_BANCO / "pre_trade.sqlite"

for pasta in [PASTA_EVERYSK, PASTA_BANCO, PASTA_LOGS]:
    pasta.mkdir(parents=True, exist_ok=True)


MAPA_ABAS_SQL = {
    "Resumo": "everysk_resumo",
    "Logs": "everysk_logs",
    "Reports_Processados": "everysk_reports_processados",
    "Regras_Consolidado": "everysk_regras_consolidado",
    "Ativos_Consolidado": "everysk_ativos_consolidado",
    "Outras_Tabelas": "everysk_outras_tabelas",
}


# =============================================================================
# UTILITÁRIOS
# =============================================================================

def localizar_excel_mais_recente() -> Path:
    arquivos = list(PASTA_EVERYSK.glob("enquadramento_todos_fundos_COMPLIANCE_*.xlsx"))

    if not arquivos:
        raise FileNotFoundError(
            f"Nenhum Excel de enquadramento encontrado em: {PASTA_EVERYSK}"
        )

    arquivos = sorted(arquivos, key=lambda p: p.stat().st_mtime, reverse=True)

    return arquivos[0]


def escolher_arquivo_excel() -> Path:
    print("=" * 100)
    print("ARQUIVO EVERYSK PARA IMPORTAÇÃO")
    print("=" * 100)

    arquivo_recente = localizar_excel_mais_recente()

    print("Arquivo mais recente encontrado:")
    print(arquivo_recente)
    print()

    escolha = input(
        "Pressione ENTER para usar esse arquivo, ou cole outro caminho Excel: "
    ).strip().strip('"')

    if not escolha:
        return arquivo_recente

    caminho = Path(escolha)

    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo informado não existe: {caminho}")

    return caminho


def limpar_nome_coluna(coluna) -> str:
    texto = str(coluna).strip()

    if not texto:
        texto = "coluna"

    texto = texto.replace("\n", " ").replace("\r", " ").replace("\t", " ")
    texto = re.sub(r"\s+", " ", texto)

    return texto


def normalizar_colunas(df: pd.DataFrame) -> pd.DataFrame:
    df2 = df.copy()
    df2.columns = [limpar_nome_coluna(c) for c in df2.columns]

    return df2


def obter_data_base_do_df(df: pd.DataFrame) -> str:
    if "Data_Base" in df.columns:
        valores = df["Data_Base"].dropna().astype(str).str.strip()

        if not valores.empty:
            return valores.iloc[0]

    if "Data base" in df.columns:
        valores = df["Data base"].dropna().astype(str).str.strip()

        if not valores.empty:
            return valores.iloc[0]

    return ""


def extrair_data_base_do_nome(arquivo: Path) -> str:
    m = re.search(r"COMPLIANCE_(\d{8})_", arquivo.name)

    if m:
        return m.group(1)

    return ""


def preparar_df(df: pd.DataFrame, arquivo_origem: Path, aba: str) -> pd.DataFrame:
    df2 = normalizar_colunas(df)

    data_base = obter_data_base_do_df(df2)

    if not data_base:
        data_base = extrair_data_base_do_nome(arquivo_origem)

    data_importacao = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    df2.insert(0, "arquivo_origem", arquivo_origem.name)
    df2.insert(1, "aba_origem", aba)
    df2.insert(2, "data_importacao", data_importacao)

    if "Data_Base" not in df2.columns:
        df2.insert(3, "Data_Base", data_base)

    return df2


def tabela_existe(conn: sqlite3.Connection, tabela: str) -> bool:
    query = """
        SELECT name
        FROM sqlite_master
        WHERE type = 'table'
          AND name = ?
    """
    cur = conn.execute(query, (tabela,))
    return cur.fetchone() is not None


def obter_colunas_tabela(conn: sqlite3.Connection, tabela: str) -> list[str]:
    if not tabela_existe(conn, tabela):
        return []

    info = conn.execute(f'PRAGMA table_info("{tabela}")').fetchall()

    return [linha[1] for linha in info]


def alinhar_colunas_com_tabela_existente(
    conn: sqlite3.Connection,
    tabela: str,
    df: pd.DataFrame
) -> pd.DataFrame:
    if not tabela_existe(conn, tabela):
        return df

    df2 = df.copy()
    colunas_tabela = obter_colunas_tabela(conn, tabela)
    colunas_df = list(df2.columns)

    for col in colunas_df:
        if col not in colunas_tabela:
            col_sql = col.replace('"', '""')
            conn.execute(f'ALTER TABLE "{tabela}" ADD COLUMN "{col_sql}" TEXT')
            colunas_tabela.append(col)

    for col in colunas_tabela:
        if col not in df2.columns:
            df2[col] = None

    df2 = df2[colunas_tabela]

    return df2


# =============================================================================
# CONTROLE DE DUPLICIDADE
# =============================================================================

def deletar_carga_anterior(
    conn: sqlite3.Connection,
    tabela: str,
    df: pd.DataFrame,
    arquivo_origem: Path
) -> int:
    if not tabela_existe(conn, tabela):
        return 0

    colunas_tabela = obter_colunas_tabela(conn, tabela)
    deletados = 0

    def executar_delete(sql, params):
        cur = conn.execute(sql, params)
        return cur.rowcount if cur.rowcount is not None else 0

    if (
        "Data_Base" in df.columns
        and "Report_ID" in df.columns
        and "Data_Base" in colunas_tabela
        and "Report_ID" in colunas_tabela
    ):
        pares = (
            df[["Data_Base", "Report_ID"]]
            .dropna()
            .astype(str)
            .drop_duplicates()
            .values
            .tolist()
        )

        for data_base, report_id in pares:
            deletados += executar_delete(
                f'DELETE FROM "{tabela}" WHERE Data_Base = ? AND Report_ID = ?',
                (data_base, report_id)
            )

        return deletados

    if (
        "Data_Base" in df.columns
        and "CNPJ_Fundo" in df.columns
        and "Data_Base" in colunas_tabela
        and "CNPJ_Fundo" in colunas_tabela
    ):
        pares = (
            df[["Data_Base", "CNPJ_Fundo"]]
            .dropna()
            .astype(str)
            .drop_duplicates()
            .values
            .tolist()
        )

        for data_base, cnpj_fundo in pares:
            deletados += executar_delete(
                f'DELETE FROM "{tabela}" WHERE Data_Base = ? AND CNPJ_Fundo = ?',
                (data_base, cnpj_fundo)
            )

        return deletados

    if "arquivo_origem" in colunas_tabela:
        deletados += executar_delete(
            f'DELETE FROM "{tabela}" WHERE arquivo_origem = ?',
            (arquivo_origem.name,)
        )

    return deletados


# =============================================================================
# IMPORTAÇÃO
# =============================================================================

def importar_excel_para_sql(caminho_excel: Path) -> None:
    print("=" * 100)
    print("IMPORTANDO EXCEL EVERYSK PARA SQLITE")
    print("=" * 100)
    print("Excel:", caminho_excel)
    print("Banco:", BANCO)
    print()

    xls = pd.ExcelFile(caminho_excel)

    with sqlite3.connect(BANCO) as conn:
        cargas = []

        for aba, tabela in MAPA_ABAS_SQL.items():
            if aba not in xls.sheet_names:
                print("Aba não encontrada, ignorando:", aba)
                continue

            print("=" * 100)
            print(f"Lendo aba {aba} -> tabela {tabela}")
            print("=" * 100)

            df = pd.read_excel(caminho_excel, sheet_name=aba)
            df = preparar_df(df, caminho_excel, aba)

            deletados = deletar_carga_anterior(conn, tabela, df, caminho_excel)
            df = alinhar_colunas_com_tabela_existente(conn, tabela, df)

            df.to_sql(tabela, conn, if_exists="append", index=False)

            carga = {
                "data_importacao": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "arquivo_origem": caminho_excel.name,
                "aba_origem": aba,
                "tabela_destino": tabela,
                "linhas_inseridas": len(df),
                "linhas_deletadas_antes": deletados,
                "colunas": len(df.columns),
                "status": "OK",
                "observacao": "",
            }

            cargas.append(carga)

            print("Tabela:", tabela)
            print("Linhas deletadas antes:", deletados)
            print("Linhas inseridas:", len(df))
            print("Colunas:", len(df.columns))
            print()

        df_cargas = pd.DataFrame(cargas)

        if not df_cargas.empty:
            df_cargas.to_sql("controle_cargas_everysk", conn, if_exists="append", index=False)

    print("=" * 100)
    print("IMPORTAÇÃO FINALIZADA")
    print("=" * 100)
    print("Banco atualizado:")
    print(BANCO)


def main():
    caminho_excel = escolher_arquivo_excel()
    importar_excel_para_sql(caminho_excel)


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
