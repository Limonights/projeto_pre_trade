from pathlib import Path
from datetime import datetime
import sqlite3
import re
import sys

import pandas as pd


# =============================================================================
# PROJETO PRÉ-TRADE
# SCRIPT 10 - IMPORTAR RISCO EVERYSK PARA SQLITE - V2
# =============================================================================
# Objetivo:
# - Ler o Excel consolidado gerado pelo script 09_puxar_risco_everysk.py;
# - Padronizar as abas de risco;
# - Gravar tabelas oficiais de risco no banco pre_trade.sqlite;
# - Preservar datas antigas e substituir apenas a data-base/workspace do arquivo importado;
# - Gerar Excel de validação da importação.
#
# Caminho sugerido:
# X:\Projeto_Pre_Trade\pre_trade\10_importar_risco_sqlite.py
#
# Rodar:
# python X:\Projeto_Pre_Trade\pre_trade\10_importar_risco_sqlite.py
# =============================================================================


# =============================================================================
# CONFIGURAÇÕES
# =============================================================================

CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
CAMINHO_ENV = Path(r"X:\EVERYSK\API\.env")  # padrão do projeto; não é usado diretamente neste script

BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"
PASTA_ENTRADA = CORE_DIR / "saida" / "everysk"
PASTA_VALIDACOES = CORE_DIR / "saida" / "validacoes"

PASTA_VALIDACOES.mkdir(parents=True, exist_ok=True)
BANCO.parent.mkdir(parents=True, exist_ok=True)

PADRAO_ARQUIVO = "risco_todos_fundos_*.xlsx"

MAPA_ABAS_TABELAS = {
    "Logs": "everysk_risco_logs",
    "Reports_Processados": "everysk_risco_reports",
    "Risco_VaR_Resumo": "everysk_risco_var_resumo",
    "Risco_VaR_Componentes": "everysk_risco_var_componentes",
    "Risco_VaR_Fatores": "everysk_risco_var_fatores",
    "Risco_VaR_Correlacao": "everysk_risco_var_correlacao",
    "Risco_Stress_Cenarios": "everysk_risco_stress_cenarios",
    "Risco_Stress_Resultados": "everysk_risco_stress_resultados",
    "Risco_Outras_Tabelas": "everysk_risco_outras_tabelas",
    "Outras_Tabelas": "everysk_risco_outros",
}

COLUNAS_NUMERICAS_PRIORITARIAS = [
    "Exposure $",
    "Exposure %",
    "Annual Volatility",
    "VaR 95%",
    "NP VaR 95%",
    "CTR",
    "Amount",
    "Price",
    "Valor",
    "Valor Mercado",
    "Peso",
    "VaR",
    "VaR Marginal",
    "VaR Componente",
    "VaR Contribuição",
    "Duration",
    "Stress",
    "TOTAL",
]


# =============================================================================
# UTILITÁRIOS
# =============================================================================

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

    txt = re.sub(r"\s+", " ", txt)
    return txt


def limpar_nome_coluna(col) -> str:
    col = str(col).strip()
    col = col.replace("\n", " ").replace("\r", " ").replace("\t", " ")
    col = re.sub(r"\s+", " ", col)

    if not col:
        col = "coluna"

    return col


def make_unique_columns(cols) -> list[str]:
    """
    Garante nomes únicos também considerando SQLite, que trata nomes de coluna
    de forma case-insensitive. Exemplo: Workspace e workspace conflitam.
    """
    novos = []
    contador = {}

    for col in cols:
        col = limpar_nome_coluna(col)

        if not col:
            col = "coluna"

        chave = col.lower()

        if chave not in contador:
            contador[chave] = 0
            novos.append(col)
        else:
            contador[chave] += 1
            novos.append(f"{col}_{contador[chave]}")

    return novos


def garantir_colunas_unicas_sqlite(df: pd.DataFrame) -> pd.DataFrame:
    """
    Reaplica unicidade de colunas antes do to_sql.

    Necessário porque algumas abas já têm 'workspace' minúsculo e o script
    também cria 'Workspace'. Para SQLite isso é coluna duplicada.
    """
    base = df.copy()
    base.columns = make_unique_columns(base.columns)
    return base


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

    if txt.lower() in ["-", "—", "no result", "no value", "nan", "none", "null"]:
        return None

    negativo_parenteses = False

    if txt.startswith("(") and txt.endswith(")"):
        negativo_parenteses = True
        txt = txt[1:-1]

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
        num = float(txt)
        if negativo_parenteses:
            num = -abs(num)
        return num
    except Exception:
        return None


def limpar_cnpj(txt) -> str:
    if txt is None:
        return ""

    return re.sub(r"\D", "", str(txt))


def escolher_arquivo_mais_recente() -> Path:
    arquivos = sorted(PASTA_ENTRADA.glob(PADRAO_ARQUIVO), key=lambda p: p.stat().st_mtime, reverse=True)

    if not arquivos:
        raise FileNotFoundError(f"Nenhum arquivo encontrado em {PASTA_ENTRADA} com padrão {PADRAO_ARQUIVO}")

    print("Arquivos encontrados:")
    for i, arq in enumerate(arquivos[:10], start=1):
        print(f"{i:02d}. {arq.name} | modificado em {datetime.fromtimestamp(arq.stat().st_mtime)}")

    escolha = input("Digite o número do arquivo ou ENTER para usar o mais recente: ").strip()

    if escolha:
        idx = int(escolha) - 1
        if idx < 0 or idx >= len(arquivos):
            raise ValueError("Número de arquivo inválido.")
        return arquivos[idx]

    return arquivos[0]


def extrair_data_workspace_arquivo(caminho: Path) -> tuple[str, str]:
    nome = caminho.stem

    data_match = re.search(r"(20\d{6})", nome)
    data_base = data_match.group(1) if data_match else ""

    workspace = ""
    partes = nome.split("_")

    # risco_todos_fundos_RISK_20260605_...
    if len(partes) >= 4:
        try:
            idx = partes.index("fundos")
            workspace = partes[idx + 1]
        except Exception:
            pass

    if not workspace:
        workspace = "RISK"

    return data_base, workspace


def limpar_nome_fundo_risco(nome) -> str:
    nome = str(nome or "").strip()
    nome = re.sub(r"\s+-\s+StressTest\s*$", "", nome, flags=re.IGNORECASE)
    nome = re.sub(r"\s+StressTest\s*$", "", nome, flags=re.IGNORECASE)
    nome = re.sub(r"\s+VaR\s*$", "", nome, flags=re.IGNORECASE)
    nome = nome.strip()
    return nome


def criar_chave_ativo(row: pd.Series) -> str:
    for col in ["Ativo", "Symbol", "Instrument", "Asset"]:
        if col in row.index:
            val = str(row.get(col, "")).strip()
            if val and val.lower() not in ["nan", "none", "null", "-"]:
                return val
    return ""


def adicionar_colunas_base(df: pd.DataFrame, arquivo_origem: Path, data_base: str, workspace: str, aba: str) -> pd.DataFrame:
    base = df.copy()
    base.columns = make_unique_columns(base.columns)

    if "Data_Base" not in base.columns:
        base.insert(0, "Data_Base", data_base)
    else:
        base["Data_Base"] = base["Data_Base"].astype(str).replace({"": data_base, "nan": data_base})

    if "Workspace" not in base.columns:
        base.insert(0, "Workspace", workspace)
    else:
        base["Workspace"] = base["Workspace"].astype(str).replace({"": workspace, "nan": workspace})

    if "CNPJ_Fundo" in base.columns:
        base["CNPJ_Fundo_Limpo"] = base["CNPJ_Fundo"].map(limpar_cnpj)

    if "Fundo" in base.columns:
        base["Fundo_Original_Risco"] = base["Fundo"].astype(str)
        base["Fundo_Limpo"] = base["Fundo"].map(limpar_nome_fundo_risco)
        base["Fundo_Normalizado"] = base["Fundo_Limpo"].map(normalizar_texto)

    if "Ativo" in base.columns or "Symbol" in base.columns:
        base["Ativo_Chave"] = base.apply(criar_chave_ativo, axis=1)
        base["Ativo_Normalizado"] = base["Ativo_Chave"].map(normalizar_texto)

    if "Classe" in base.columns:
        base["Classe_Risco"] = base["Classe"].astype(str)

    base["arquivo_origem"] = arquivo_origem.name
    base["aba_origem"] = aba
    base["data_importacao_sqlite"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    base = garantir_colunas_unicas_sqlite(base)

    return base


def adicionar_colunas_numericas(df: pd.DataFrame) -> pd.DataFrame:
    base = df.copy()

    for col in list(base.columns):
        col_n = normalizar_texto(col)
        deve_parsear = False

        for alvo in COLUNAS_NUMERICAS_PRIORITARIAS:
            if normalizar_texto(alvo) == col_n:
                deve_parsear = True
                break

        if not deve_parsear:
            if any(x in col_n for x in ["stress", "total", "dix", "cupom", "ipca", "bvsp", "usdbrl"]):
                deve_parsear = True

        if not deve_parsear:
            continue

        col_num = f"{col}_num"

        if col_num in base.columns:
            continue

        base[col_num] = base[col].map(parse_numero)

    return base


def limpar_dataframe_importacao(df: pd.DataFrame) -> pd.DataFrame:
    base = df.copy()

    if len(base.columns) == 1:
        primeira_col = base.columns[0]
        if base[primeira_col].astype(str).str.contains("Sem dados", case=False, na=False).all():
            return pd.DataFrame()

    base = base.dropna(how="all").copy()
    return base


# =============================================================================
# SQLITE
# =============================================================================

def tabela_existe(conn: sqlite3.Connection, tabela: str) -> bool:
    cur = conn.execute(
        """
        SELECT name
        FROM sqlite_master
        WHERE type = 'table'
          AND name = ?
        """,
        (tabela,),
    )
    return cur.fetchone() is not None


def ler_tabela(conn: sqlite3.Connection, tabela: str) -> pd.DataFrame:
    if not tabela_existe(conn, tabela):
        return pd.DataFrame()

    return pd.read_sql_query(f'SELECT * FROM "{tabela}"', conn)


def gravar_tabela_preservando_datas(conn: sqlite3.Connection, tabela: str, df_novo: pd.DataFrame, data_base: str, workspace: str):
    df_novo = garantir_colunas_unicas_sqlite(df_novo.copy())

    if df_novo.empty:
        print(f"Tabela {tabela}: sem dados novos, pulando.")
        return

    df_antigo = ler_tabela(conn, tabela)

    if not df_antigo.empty:
        if "Data_Base" in df_antigo.columns:
            mask_data = df_antigo["Data_Base"].astype(str) == str(data_base)
        else:
            mask_data = pd.Series([False] * len(df_antigo))

        if "Workspace" in df_antigo.columns:
            mask_workspace = df_antigo["Workspace"].astype(str) == str(workspace)
        else:
            mask_workspace = pd.Series([True] * len(df_antigo))

        df_antigo = df_antigo[~(mask_data & mask_workspace)].copy()
        df_final = pd.concat([df_antigo, df_novo], ignore_index=True, sort=False)
    else:
        df_final = df_novo

    df_final = garantir_colunas_unicas_sqlite(df_final)

    df_final.to_sql(tabela, conn, if_exists="replace", index=False)
    print(f"Tabela {tabela}: {len(df_novo)} linhas novas | {len(df_final)} linhas totais.")


def criar_indices(conn: sqlite3.Connection):
    indices = [
        ("idx_risco_var_resumo_data_fundo", "everysk_risco_var_resumo", ["Data_Base", "CNPJ_Fundo_Limpo", "Fundo_Normalizado"]),
        ("idx_risco_var_componentes_data_fundo_ativo", "everysk_risco_var_componentes", ["Data_Base", "CNPJ_Fundo_Limpo", "Ativo_Normalizado"]),
        ("idx_risco_stress_data_fundo_ativo", "everysk_risco_stress_resultados", ["Data_Base", "CNPJ_Fundo_Limpo", "Ativo_Normalizado"]),
        ("idx_risco_reports_data_fundo", "everysk_risco_reports", ["Data_Base", "CNPJ_Fundo_Limpo"]),
    ]

    for nome_idx, tabela, cols in indices:
        if not tabela_existe(conn, tabela):
            continue

        df_cols = pd.read_sql_query(f'PRAGMA table_info("{tabela}")', conn)
        existentes = set(df_cols["name"].tolist())

        if not all(c in existentes for c in cols):
            continue

        cols_sql = ", ".join([f'"{c}"' for c in cols])
        conn.execute(f'CREATE INDEX IF NOT EXISTS "{nome_idx}" ON "{tabela}" ({cols_sql})')

    conn.commit()


# =============================================================================
# IMPORTAÇÃO
# =============================================================================

def ler_abas_excel(caminho: Path) -> dict[str, pd.DataFrame]:
    xls = pd.ExcelFile(caminho)
    abas = {}

    for aba in xls.sheet_names:
        df = pd.read_excel(caminho, sheet_name=aba)
        abas[aba] = limpar_dataframe_importacao(df)

    return abas


def preparar_abas_para_sqlite(caminho: Path, abas: dict[str, pd.DataFrame], data_base: str, workspace: str) -> dict[str, pd.DataFrame]:
    preparados = {}

    for aba, tabela in MAPA_ABAS_TABELAS.items():
        df = abas.get(aba, pd.DataFrame())

        if df.empty:
            preparados[tabela] = pd.DataFrame()
            continue

        df = adicionar_colunas_base(df, caminho, data_base, workspace, aba)
        df = adicionar_colunas_numericas(df)
        df = garantir_colunas_unicas_sqlite(df)

        preparados[tabela] = df

    return preparados


def montar_validacao(preparados: dict[str, pd.DataFrame], data_base: str, workspace: str) -> tuple[pd.DataFrame, dict[str, pd.DataFrame]]:
    linhas = []
    amostras = {}

    for tabela, df in preparados.items():
        linhas.append({
            "tabela": tabela,
            "data_base": data_base,
            "workspace": workspace,
            "linhas": len(df),
            "colunas": len(df.columns) if not df.empty else 0,
        })

        if not df.empty:
            amostras[tabela[:31]] = df.head(100).copy()

    resumo = pd.DataFrame(linhas).sort_values("tabela").reset_index(drop=True)
    return resumo, amostras


def salvar_excel_validacao(resumo: pd.DataFrame, amostras: dict[str, pd.DataFrame], data_base: str, workspace: str) -> Path:
    saida = PASTA_VALIDACOES / f"validacao_importacao_risco_{workspace}_{data_base}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        resumo.to_excel(writer, sheet_name="Resumo", index=False)

        for nome, df in amostras.items():
            aba = re.sub(r"[^A-Za-z0-9_]+", "_", nome)[:31] or "Amostra"
            df.to_excel(writer, sheet_name=aba, index=False)

        for ws in writer.sheets.values():
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            for cell in ws[1]:
                ws.column_dimensions[cell.column_letter].width = min(max(len(str(cell.value)) + 2, 12), 50)
                cell.font = cell.font.copy(bold=True)

    return saida


def importar_risco(caminho_excel: Path):
    data_base, workspace = extrair_data_workspace_arquivo(caminho_excel)

    if not data_base:
        data_base = input("Data_Base não identificada no nome do arquivo. Digite AAAAMMDD: ").strip()

    if not workspace:
        workspace = input("Workspace não identificado no nome do arquivo. Digite o workspace [RISK]: ").strip() or "RISK"

    print("=" * 100)
    print("IMPORTAÇÃO RISCO EVERYSK PARA SQLITE")
    print("=" * 100)
    print("Arquivo:", caminho_excel)
    print("Data_Base:", data_base)
    print("Workspace:", workspace)
    print("Banco:", BANCO)
    print()

    abas = ler_abas_excel(caminho_excel)
    preparados = preparar_abas_para_sqlite(caminho_excel, abas, data_base, workspace)

    with sqlite3.connect(BANCO) as conn:
        for tabela, df in preparados.items():
            gravar_tabela_preservando_datas(conn, tabela, df, data_base, workspace)

        criar_indices(conn)

    resumo, amostras = montar_validacao(preparados, data_base, workspace)
    saida_validacao = salvar_excel_validacao(resumo, amostras, data_base, workspace)

    print()
    print("=" * 100)
    print("IMPORTAÇÃO FINALIZADA")
    print("=" * 100)
    print(resumo.to_string(index=False))
    print()
    print("Validação:")
    print(saida_validacao)


# =============================================================================
# EXECUÇÃO
# =============================================================================

def main():
    if len(sys.argv) > 1:
        caminho_excel = Path(sys.argv[1])
    else:
        caminho_digitado = input("Caminho do Excel de risco ou ENTER para usar o mais recente: ").strip()

        if caminho_digitado:
            caminho_excel = Path(caminho_digitado)
        else:
            caminho_excel = escolher_arquivo_mais_recente()

    if not caminho_excel.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho_excel}")

    importar_risco(caminho_excel)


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
