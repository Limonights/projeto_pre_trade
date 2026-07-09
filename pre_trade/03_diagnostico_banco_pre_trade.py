from pathlib import Path
from datetime import datetime
import sqlite3
import re

import pandas as pd


# =============================================================================
# PROJETO PRÉ-TRADE
# SCRIPT 03 - DIAGNÓSTICO DO BANCO
# =============================================================================
# O que faz:
# - Lê o banco pre_trade.sqlite;
# - Lista tabelas;
# - Conta linhas;
# - Identifica datas-base disponíveis;
# - Exporta prévias em Excel;
# - Diagnostica duplicidades na tabela everysk_ativos_consolidado;
# - Gera uma visão deduplicada dos ativos para comparação.
# =============================================================================


CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"
PASTA_SAIDA = CORE_DIR / "saida" / "validacoes"

PASTA_SAIDA.mkdir(parents=True, exist_ok=True)

TABELA_ATIVOS = "everysk_ativos_consolidado"
TABELA_REGRAS = "everysk_regras_consolidado"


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

    if not txt:
        return None

    if txt.lower() in ["-", "no result", "no value", "nan", "none"]:
        return None

    txt = txt.replace("%", "")
    txt = txt.replace("R$", "")
    txt = txt.replace("$", "")
    txt = txt.strip()
    txt = re.sub(r"[^\d,\.\-\+eE]", "", txt)

    if not txt:
        return None

    if "," in txt and "." in txt:
        ultimo_ponto = txt.rfind(".")
        ultima_virgula = txt.rfind(",")

        if ultima_virgula > ultimo_ponto:
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")

    elif "," in txt:
        txt = txt.replace(",", ".")

    try:
        return float(txt)
    except Exception:
        return None


def limitar_nome_aba(nome: str, usados: set[str]) -> str:
    nome_limpo = re.sub(r"[\[\]\:\*\?\/\\]", "_", str(nome))
    nome_limpo = nome_limpo[:31]

    if nome_limpo not in usados:
        usados.add(nome_limpo)
        return nome_limpo

    base = nome_limpo[:27]
    i = 1

    while True:
        candidato = f"{base}_{i}"[:31]

        if candidato not in usados:
            usados.add(candidato)
            return candidato

        i += 1


def ajustar_excel(writer, abas: dict[str, pd.DataFrame]) -> None:
    for nome_aba, df in abas.items():
        ws = writer.sheets[nome_aba]
        ws.freeze_panes = "A2"

        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.auto_filter.ref = ws.dimensions

        for idx, col in enumerate(df.columns, start=1):
            serie = df[col].astype(str).fillna("")
            max_len = max([len(str(col))] + serie.map(len).head(1000).tolist())
            largura = min(max(max_len + 2, 10), 70)

            col_letter = ws.cell(row=1, column=idx).column_letter
            ws.column_dimensions[col_letter].width = largura

        for cell in ws[1]:
            cell.font = cell.font.copy(bold=True)
            cell.alignment = cell.alignment.copy(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )


def listar_tabelas(conn) -> list[str]:
    query = """
        SELECT name
        FROM sqlite_master
        WHERE type = 'table'
        ORDER BY name
    """
    df = pd.read_sql_query(query, conn)
    return df["name"].tolist()


def tabela_existe(conn, tabela: str) -> bool:
    query = """
        SELECT name
        FROM sqlite_master
        WHERE type = 'table'
          AND name = ?
    """
    cur = conn.execute(query, (tabela,))
    return cur.fetchone() is not None


def contar_linhas(conn, tabela: str) -> int:
    df = pd.read_sql_query(f'SELECT COUNT(*) AS qtd FROM "{tabela}"', conn)
    return int(df.loc[0, "qtd"])


def obter_colunas(conn, tabela: str) -> list[str]:
    info = conn.execute(f'PRAGMA table_info("{tabela}")').fetchall()
    return [linha[1] for linha in info]


def obter_datas_base(conn, tabela: str) -> pd.DataFrame:
    colunas = obter_colunas(conn, tabela)

    if "Data_Base" not in colunas:
        return pd.DataFrame(columns=["tabela", "Data_Base", "linhas"])

    query = f"""
        SELECT
            Data_Base,
            COUNT(*) AS linhas
        FROM "{tabela}"
        GROUP BY Data_Base
        ORDER BY Data_Base
    """

    df = pd.read_sql_query(query, conn)
    df.insert(0, "tabela", tabela)
    return df


def preparar_numericos_ativos(df: pd.DataFrame) -> pd.DataFrame:
    base = df.copy()

    mapeamento = {
        "Valor $": "valor_financeiro_num",
        "Valor": "valor_financeiro_num",
        "Valor %": "valor_pct_num",
        "Exposição": "exposicao_pct_num",
        "Exposicao": "exposicao_pct_num",
    }

    for col_original, col_num in mapeamento.items():
        if col_original in base.columns and col_num not in base.columns:
            base[col_num] = base[col_original].map(parse_numero)

    return base


def colunas_chave_duplicidade_ativos(df: pd.DataFrame) -> list[str]:
    candidatas = [
        "Data_Base",
        "Fundo",
        "CNPJ_Fundo",
        "Ativo",
        "Emissor",
        "Tipo Instrumento",
        "Subtipo Instrumento",
        "Classe Ativo",
        "Subclasse Ativo",
        "Tipo Emissor",
        "Valor $",
        "Valor %",
        "Exposição",
    ]

    return [c for c in candidatas if c in df.columns]


def deduplicar_ativos_carteira(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Remove duplicatas reais da tabela de ativos.

    Retorna:
    - base deduplicada;
    - grupos duplicados;
    - linhas duplicadas completas.
    """
    base = df.copy()

    if base.empty:
        return base, pd.DataFrame(), pd.DataFrame()

    chave = colunas_chave_duplicidade_ativos(base)

    if not chave:
        return base, pd.DataFrame(), pd.DataFrame()

    grupos = (
        base
        .groupby(chave, dropna=False)
        .size()
        .reset_index(name="qtd_linhas_iguais")
        .sort_values("qtd_linhas_iguais", ascending=False)
    )

    grupos_duplicados = grupos[grupos["qtd_linhas_iguais"] > 1].copy()

    if grupos_duplicados.empty:
        base_dedup = base.drop_duplicates(subset=chave, keep="first").copy()
        return base_dedup, grupos_duplicados, pd.DataFrame()

    linhas_duplicadas = base[base.duplicated(subset=chave, keep=False)].copy()
    linhas_duplicadas = linhas_duplicadas.sort_values(chave)

    base_dedup = base.drop_duplicates(subset=chave, keep="first").copy()

    return base_dedup, grupos_duplicados, linhas_duplicadas


def montar_resumo_ativos(
    df_ativos: pd.DataFrame,
    df_ativos_dedup: pd.DataFrame,
    grupos_dup: pd.DataFrame,
) -> pd.DataFrame:
    linhas_brutas = len(df_ativos)
    linhas_dedup = len(df_ativos_dedup)
    linhas_removidas = linhas_brutas - linhas_dedup

    resumo = [
        {"item": "linhas_ativos_bruto", "valor": linhas_brutas},
        {"item": "linhas_ativos_deduplicado", "valor": linhas_dedup},
        {"item": "linhas_removidas_por_duplicidade", "valor": linhas_removidas},
        {"item": "grupos_com_duplicidade", "valor": len(grupos_dup)},
    ]

    if "Data_Base" in df_ativos.columns:
        resumo.append({
            "item": "datas_base_ativos",
            "valor": " | ".join(sorted(df_ativos["Data_Base"].dropna().astype(str).unique().tolist())),
        })

    return pd.DataFrame(resumo)


def montar_comparativo_por_fundo(
    df_ativos: pd.DataFrame,
    df_ativos_dedup: pd.DataFrame,
) -> pd.DataFrame:
    colunas_base = [c for c in ["Data_Base", "Fundo", "CNPJ_Fundo"] if c in df_ativos.columns]

    if not colunas_base:
        return pd.DataFrame()

    bruto = (
        df_ativos
        .groupby(colunas_base, dropna=False)
        .size()
        .reset_index(name="linhas_brutas")
    )

    dedup = (
        df_ativos_dedup
        .groupby(colunas_base, dropna=False)
        .size()
        .reset_index(name="linhas_dedup")
    )

    comp = bruto.merge(dedup, on=colunas_base, how="left")
    comp["linhas_dedup"] = comp["linhas_dedup"].fillna(0).astype(int)
    comp["linhas_removidas"] = comp["linhas_brutas"] - comp["linhas_dedup"]

    if "valor_financeiro_num" in df_ativos.columns:
        bruto_valor = (
            df_ativos
            .groupby(colunas_base, dropna=False)["valor_financeiro_num"]
            .sum()
            .reset_index(name="valor_bruto_somado")
        )

        dedup_valor = (
            df_ativos_dedup
            .groupby(colunas_base, dropna=False)["valor_financeiro_num"]
            .sum()
            .reset_index(name="valor_dedup_somado")
        )

        comp = comp.merge(bruto_valor, on=colunas_base, how="left")
        comp = comp.merge(dedup_valor, on=colunas_base, how="left")
        comp["diferenca_valor"] = comp["valor_bruto_somado"] - comp["valor_dedup_somado"]

    return comp.sort_values("linhas_removidas", ascending=False)


def montar_top_duplicidades(grupos_dup: pd.DataFrame) -> pd.DataFrame:
    if grupos_dup.empty:
        return pd.DataFrame([{"aviso": "Nenhuma duplicidade real encontrada na chave definida."}])

    colunas_visao = [
        c for c in [
            "Data_Base",
            "Fundo",
            "CNPJ_Fundo",
            "Ativo",
            "Emissor",
            "Tipo Instrumento",
            "Subtipo Instrumento",
            "Classe Ativo",
            "Subclasse Ativo",
            "Tipo Emissor",
            "Valor $",
            "Valor %",
            "Exposição",
            "qtd_linhas_iguais",
        ]
        if c in grupos_dup.columns
    ]

    return grupos_dup[colunas_visao].head(500).copy()


def main():
    if not BANCO.exists():
        raise FileNotFoundError(f"Banco não encontrado: {BANCO}")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    saida = PASTA_SAIDA / f"diagnostico_banco_pre_trade_{timestamp}.xlsx"

    print("=" * 100)
    print("DIAGNÓSTICO BANCO PRÉ-TRADE")
    print("=" * 100)
    print("Banco:", BANCO)
    print("Saída:", saida)
    print()

    abas_excel = {}

    with sqlite3.connect(BANCO) as conn:
        tabelas = listar_tabelas(conn)

        if not tabelas:
            print("Nenhuma tabela encontrada.")
            return

        resumo_tabelas = []
        datas_base = []

        for tabela in tabelas:
            qtd = contar_linhas(conn, tabela)
            colunas = obter_colunas(conn, tabela)

            resumo_tabelas.append({
                "tabela": tabela,
                "linhas": qtd,
                "colunas": len(colunas),
            })

            print(tabela, "| linhas:", qtd, "| colunas:", len(colunas))

            df_datas = obter_datas_base(conn, tabela)

            if not df_datas.empty:
                datas_base.append(df_datas)

        abas_excel["Resumo_Tabelas"] = pd.DataFrame(resumo_tabelas)

        if datas_base:
            abas_excel["Datas_Base"] = pd.concat(datas_base, ignore_index=True)
        else:
            abas_excel["Datas_Base"] = pd.DataFrame([{"aviso": "Nenhuma tabela com Data_Base encontrada."}])

        if tabela_existe(conn, TABELA_ATIVOS):
            df_ativos = pd.read_sql_query(f'SELECT * FROM "{TABELA_ATIVOS}"', conn)
            df_ativos = preparar_numericos_ativos(df_ativos)

            df_ativos_dedup, grupos_dup, linhas_dup = deduplicar_ativos_carteira(df_ativos)

            abas_excel["Resumo_Ativos"] = montar_resumo_ativos(df_ativos, df_ativos_dedup, grupos_dup)
            abas_excel["Comparativo_Fundo"] = montar_comparativo_por_fundo(df_ativos, df_ativos_dedup)
            abas_excel["Duplicidades_Ativos"] = montar_top_duplicidades(grupos_dup)

            if not linhas_dup.empty:
                abas_excel["Linhas_Duplicadas"] = linhas_dup.head(5000)
            else:
                abas_excel["Linhas_Duplicadas"] = pd.DataFrame([{"aviso": "Nenhuma linha duplicada encontrada."}])

            abas_excel["Ativos_Dedup_Preview"] = df_ativos_dedup.head(5000)

            print()
            print("Diagnóstico de ativos:")
            print("Linhas brutas:", len(df_ativos))
            print("Linhas deduplicadas:", len(df_ativos_dedup))
            print("Linhas removidas:", len(df_ativos) - len(df_ativos_dedup))
            print("Grupos duplicados:", len(grupos_dup))

        for tabela in tabelas:
            df_prev = pd.read_sql_query(f'SELECT * FROM "{tabela}" LIMIT 1000', conn)
            abas_excel[f"prev_{tabela}"] = df_prev

    usados = set()

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        abas_gravadas = {}

        for nome_aba, df in abas_excel.items():
            nome_final = limitar_nome_aba(nome_aba, usados)
            df.to_excel(writer, sheet_name=nome_final, index=False)
            abas_gravadas[nome_final] = df

        ajustar_excel(writer, abas_gravadas)

    print()
    print("=" * 100)
    print("DIAGNÓSTICO GERADO")
    print("=" * 100)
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
