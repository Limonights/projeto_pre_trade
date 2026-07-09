from pathlib import Path
from datetime import datetime
import sqlite3
import re

import pandas as pd


CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"
PASTA_VALIDACOES = CORE_DIR / "saida" / "validacoes"
PASTA_VALIDACOES.mkdir(parents=True, exist_ok=True)


def normalizar_texto(txt) -> str:
    if txt is None:
        return ""

    txt = str(txt).strip().lower()

    trocas = {
        "ç": "c",
        "ã": "a",
        "á": "a",
        "à": "a",
        "â": "a",
        "é": "e",
        "ê": "e",
        "í": "i",
        "ó": "o",
        "ô": "o",
        "õ": "o",
        "ú": "u",
    }

    for antigo, novo in trocas.items():
        txt = txt.replace(antigo, novo)

    return re.sub(r"\s+", " ", txt)


def limpar_cnpj(txt) -> str:
    return re.sub(r"\D", "", str(txt or ""))


def tabela_existe(conn: sqlite3.Connection, tabela: str) -> bool:
    cur = conn.execute(
        "SELECT name FROM sqlite_master WHERE type = 'table' AND name = ?",
        (tabela,),
    )
    return cur.fetchone() is not None


def listar_tabelas_risco(conn: sqlite3.Connection) -> pd.DataFrame:
    return pd.read_sql_query(
        '''
        SELECT name AS tabela
        FROM sqlite_master
        WHERE type = 'table'
          AND name LIKE 'everysk_risco_%'
        ORDER BY name
        ''',
        conn,
    )


def contar_tabelas(conn: sqlite3.Connection, data_base: str) -> pd.DataFrame:
    tabelas = listar_tabelas_risco(conn)
    linhas = []

    for tabela in tabelas["tabela"].tolist():
        df_cols = pd.read_sql_query(f'PRAGMA table_info("{tabela}")', conn)
        colunas = set(df_cols["name"].tolist())

        if "Data_Base" in colunas:
            row = pd.read_sql_query(
                f'''
                SELECT
                    COUNT(*) AS linhas_total,
                    SUM(CASE WHEN Data_Base = ? THEN 1 ELSE 0 END) AS linhas_data
                FROM "{tabela}"
                ''',
                conn,
                params=[data_base],
            ).iloc[0].to_dict()
        else:
            row = pd.read_sql_query(
                f'SELECT COUNT(*) AS linhas_total FROM "{tabela}"',
                conn,
            ).iloc[0].to_dict()
            row["linhas_data"] = None

        linhas.append({
            "tabela": tabela,
            "linhas_total": row.get("linhas_total"),
            "linhas_data_base": row.get("linhas_data"),
            "qtd_colunas": len(colunas),
        })

    return pd.DataFrame(linhas)


def consultar_var_componentes(conn: sqlite3.Connection, data_base: str, cnpj: str, ativo: str) -> pd.DataFrame:
    if not tabela_existe(conn, "everysk_risco_var_componentes"):
        return pd.DataFrame()

    ativo_like = f"%{ativo.upper()}%"

    query = '''
        SELECT *
        FROM everysk_risco_var_componentes
        WHERE Data_Base = ?
          AND CNPJ_Fundo_Limpo = ?
          AND (
                UPPER(COALESCE(Ativo, '')) LIKE ?
                OR UPPER(COALESCE(Symbol, '')) LIKE ?
                OR UPPER(COALESCE(Ativo_Chave, '')) LIKE ?
              )
        ORDER BY Ativo, Symbol
    '''

    return pd.read_sql_query(query, conn, params=[data_base, cnpj, ativo_like, ativo_like, ativo_like])


def consultar_var_resumo(conn: sqlite3.Connection, data_base: str, cnpj: str) -> pd.DataFrame:
    if not tabela_existe(conn, "everysk_risco_var_resumo"):
        return pd.DataFrame()

    query = '''
        SELECT *
        FROM everysk_risco_var_resumo
        WHERE Data_Base = ?
          AND CNPJ_Fundo_Limpo = ?
        ORDER BY Class
    '''

    return pd.read_sql_query(query, conn, params=[data_base, cnpj])


def consultar_stress_resultados(conn: sqlite3.Connection, data_base: str, cnpj: str, ativo: str) -> pd.DataFrame:
    if not tabela_existe(conn, "everysk_risco_stress_resultados"):
        return pd.DataFrame()

    ativo_like = f"%{ativo.upper()}%"

    query = '''
        SELECT *
        FROM everysk_risco_stress_resultados
        WHERE Data_Base = ?
          AND CNPJ_Fundo_Limpo = ?
          AND (
                UPPER(COALESCE(Ativo, '')) LIKE ?
                OR UPPER(COALESCE(Ativo_Chave, '')) LIKE ?
              )
        ORDER BY Ativo
    '''

    return pd.read_sql_query(query, conn, params=[data_base, cnpj, ativo_like, ativo_like])


def consultar_stress_cenarios(conn: sqlite3.Connection, data_base: str, cnpj: str) -> pd.DataFrame:
    if not tabela_existe(conn, "everysk_risco_stress_cenarios"):
        return pd.DataFrame()

    query = '''
        SELECT *
        FROM everysk_risco_stress_cenarios
        WHERE Data_Base = ?
          AND CNPJ_Fundo_Limpo = ?
    '''

    return pd.read_sql_query(query, conn, params=[data_base, cnpj])


def montar_resumo_ativo(df_var: pd.DataFrame, df_stress: pd.DataFrame, data_base: str, cnpj: str, ativo: str) -> pd.DataFrame:
    linhas = []

    if df_var.empty:
        return pd.DataFrame([
            {"Item": "Status", "Valor": "Ativo não encontrado em everysk_risco_var_componentes"},
            {"Item": "Data_Base", "Valor": data_base},
            {"Item": "CNPJ_Fundo", "Valor": cnpj},
            {"Item": "Ativo_Buscado", "Valor": ativo},
            {"Item": "Qtd_Linhas_Stress", "Valor": len(df_stress)},
        ])

    row = df_var.iloc[0]

    campos = [
        ("Data_Base", data_base),
        ("CNPJ_Fundo", cnpj),
        ("Ativo_Buscado", ativo),
        ("Fundo", row.get("Fundo_Limpo", row.get("Fundo", ""))),
        ("Symbol", row.get("Symbol", "")),
        ("Ativo", row.get("Ativo", "")),
        ("Classe", row.get("Classe", "")),
        ("Exposure $", row.get("Exposure $", "")),
        ("Exposure $_num", row.get("Exposure $_num", "")),
        ("Exposure %", row.get("Exposure %", "")),
        ("Exposure %_num", row.get("Exposure %_num", "")),
        ("Annual Volatility", row.get("Annual Volatility", "")),
        ("Annual Volatility_num", row.get("Annual Volatility_num", "")),
        ("VaR 95%", row.get("VaR 95%", "")),
        ("VaR 95%_num", row.get("VaR 95%_num", "")),
        ("NP VaR 95%", row.get("NP VaR 95%", "")),
        ("NP VaR 95%_num", row.get("NP VaR 95%_num", "")),
        ("CTR", row.get("CTR", "")),
        ("CTR_num", row.get("CTR_num", "")),
        ("Qtd_Linhas_Stress", len(df_stress)),
    ]

    for item, valor in campos:
        linhas.append({"Item": item, "Valor": valor})

    return pd.DataFrame(linhas)


def salvar_validacao(
    data_base: str,
    cnpj: str,
    ativo: str,
    df_contagens: pd.DataFrame,
    df_resumo_ativo: pd.DataFrame,
    df_var: pd.DataFrame,
    df_var_resumo: pd.DataFrame,
    df_stress: pd.DataFrame,
    df_stress_cenarios: pd.DataFrame,
) -> Path:
    saida = PASTA_VALIDACOES / (
        f"diagnostico_risco_sqlite_{data_base}_{cnpj}_{ativo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    )

    abas = {
        "Resumo_Ativo": df_resumo_ativo,
        "Contagens_Tabelas": df_contagens,
        "VaR_Componentes_Ativo": df_var,
        "VaR_Resumo_Fundo": df_var_resumo,
        "Stress_Resultados_Ativo": df_stress,
        "Stress_Cenarios_Fundo": df_stress_cenarios,
    }

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        for nome, df in abas.items():
            if df is None or df.empty:
                df = pd.DataFrame([{"aviso": "Sem dados."}])

            df.to_excel(writer, sheet_name=nome[:31], index=False)

        for ws in writer.sheets.values():
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            for cell in ws[1]:
                cell.font = cell.font.copy(bold=True)

            for col in ws.columns:
                col_letter = col[0].column_letter
                max_len = 10

                for cell in col[:200]:
                    try:
                        max_len = max(max_len, len(str(cell.value)))
                    except Exception:
                        pass

                ws.column_dimensions[col_letter].width = min(max_len + 2, 60)

    return saida


def main():
    print("=" * 100)
    print("PRÉ-TRADE | DIAGNÓSTICO RISCO SQLITE")
    print("=" * 100)
    print("Banco:", BANCO)
    print()

    data_base = input("Data-base [20260605]: ").strip() or "20260605"
    cnpj = limpar_cnpj(input("CNPJ do fundo [53497497000161]: ").strip() or "53497497000161")
    ativo = input("Ativo [VAMO22]: ").strip() or "VAMO22"

    if not BANCO.exists():
        raise FileNotFoundError(f"Banco não encontrado: {BANCO}")

    with sqlite3.connect(BANCO) as conn:
        df_contagens = contar_tabelas(conn, data_base)
        df_var = consultar_var_componentes(conn, data_base, cnpj, ativo)
        df_var_resumo = consultar_var_resumo(conn, data_base, cnpj)
        df_stress = consultar_stress_resultados(conn, data_base, cnpj, ativo)
        df_stress_cenarios = consultar_stress_cenarios(conn, data_base, cnpj)

    df_resumo_ativo = montar_resumo_ativo(df_var, df_stress, data_base, cnpj, ativo)

    saida = salvar_validacao(
        data_base=data_base,
        cnpj=cnpj,
        ativo=ativo,
        df_contagens=df_contagens,
        df_resumo_ativo=df_resumo_ativo,
        df_var=df_var,
        df_var_resumo=df_var_resumo,
        df_stress=df_stress,
        df_stress_cenarios=df_stress_cenarios,
    )

    print()
    print("=" * 100)
    print("RESUMO ATIVO")
    print("=" * 100)
    print(df_resumo_ativo.to_string(index=False))
    print()
    print("Linhas VaR componentes:", len(df_var))
    print("Linhas Stress resultados:", len(df_stress))
    print("Validação gerada:")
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
