# -*- coding: utf-8 -*-
r"""
00_tratar_base_isin_b3.py

Tratamento da base pública de ISIN da B3 para uso no Pré-Trade.

Entrada:
    X:\Projeto_Pre_Trade\fontes_b3\isinp\EMISSOR ou EMISSOR.txt
    X:\Projeto_Pre_Trade\fontes_b3\isinp\NUMERACA ou NUMERACA.txt
    Opcional:
        X:\Projeto_Pre_Trade\config\CotasVsISIN 2.xlsx
        X:\Projeto_Pre_Trade\config\CotasVsISIN.xlsx
        X:\Projeto_Pre_Trade\fontes_b3\isinp\CotasVsISIN 2.xlsx

Saídas:
    Excel:
        X:\Projeto_Pre_Trade\config\base_isin_b3_tratada.xlsx

    SQLite:
        X:\Projeto_Pre_Trade\banco\pre_trade.sqlite
        tabelas:
            b3_isin_base
            b3_isin_numeraca_raw
            b3_isin_emissor_raw
            b3_isin_depara_interno, se houver
            b3_isin_import_log

    Validação:
        X:\Projeto_Pre_Trade\saida\validacoes\validacao_base_isin_b3_YYYYMMDD_HHMMSS.xlsx

    Log:
        X:\Projeto_Pre_Trade\logs\00_tratar_base_isin_b3_YYYYMMDD_HHMMSS.log

Uso:
    python "X:\Projeto_Pre_Trade\scripts\00_tratar_base_isin_b3.py"
"""

from __future__ import annotations

import hashlib
import logging
import re
import sqlite3
import sys
import traceback
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd


# =============================================================================
# CONFIG
# =============================================================================

CORE_DIR = Path(r"X:\Projeto_Pre_Trade")

PASTA_B3 = CORE_DIR / "fontes_b3" / "isinp"
PASTA_CONFIG = CORE_DIR / "config"
PASTA_BANCO = CORE_DIR / "banco"
PASTA_SAIDA = CORE_DIR / "saida" / "validacoes"
PASTA_LOGS = CORE_DIR / "logs"

BANCO_SQLITE = PASTA_BANCO / "pre_trade.sqlite"

SAIDA_EXCEL = PASTA_CONFIG / "base_isin_b3_tratada.xlsx"
SAIDA_CSV = PASTA_CONFIG / "base_isin_b3_tratada.csv"
SAIDA_VALIDACAO = PASTA_SAIDA / f"validacao_base_isin_b3_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
ARQ_LOG = PASTA_LOGS / f"00_tratar_base_isin_b3_{datetime.now():%Y%m%d_%H%M%S}.log"

TABELA_BASE = "b3_isin_base"
TABELA_NUMERACA_RAW = "b3_isin_numeraca_raw"
TABELA_EMISSOR_RAW = "b3_isin_emissor_raw"
TABELA_DEPARA_INTERNO = "b3_isin_depara_interno"
TABELA_LOG = "b3_isin_import_log"

ARQUIVOS_DEPARA_INTERNO = [
    PASTA_CONFIG / "CotasVsISIN 2.xlsx",
    PASTA_CONFIG / "CotasVsISIN.xlsx",
    PASTA_CONFIG / "de_para_cotas_isin.xlsx",
    PASTA_B3 / "CotasVsISIN 2.xlsx",
    PASTA_B3 / "CotasVsISIN.xlsx",
    PASTA_B3 / "de_para_cotas_isin.xlsx",
]

CODIGOS_PRE_TRADE_EXEMPLO = [
    "05NF", "FPRM", "0ERW", "0AWU", "0H5D", "0661", "BRAF",
    "0DLO", "0KFK", "01W8", "0JOR", "0C8R", "023V",
]


# =============================================================================
# LOG
# =============================================================================

def criar_logger() -> logging.Logger:
    PASTA_LOGS.mkdir(parents=True, exist_ok=True)

    logger = logging.getLogger("tratar_base_isin_b3")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    fmt = logging.Formatter(
        "%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    fh = logging.FileHandler(ARQ_LOG, encoding="utf-8")
    fh.setFormatter(fmt)
    fh.setLevel(logging.INFO)

    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    sh.setLevel(logging.INFO)

    logger.addHandler(fh)
    logger.addHandler(sh)

    return logger


LOGGER = criar_logger()


def log(msg: str) -> None:
    LOGGER.info(msg)


def warn(msg: str) -> None:
    LOGGER.warning(msg)


def error(msg: str) -> None:
    LOGGER.error(msg)


def log_df(df: pd.DataFrame, nome: str, n: int = 3) -> None:
    log(f"{nome}: {len(df):,} linhas | {len(df.columns):,} colunas")

    if df.empty:
        return

    try:
        log(f"Amostra {nome}:\n{df.head(n).to_string(index=False, max_colwidth=150)}")
    except Exception as exc:
        warn(f"Não consegui imprimir amostra de {nome}: {exc}")


# =============================================================================
# HELPERS TEXTO / EXTRAÇÃO
# =============================================================================

def normalizar_texto(valor) -> str:
    if valor is None:
        return ""

    try:
        if pd.isna(valor):
            return ""
    except Exception:
        pass

    txt = str(valor).strip()

    if txt.lower() in {"nan", "none", "null", "nat"}:
        return ""

    txt = unicodedata.normalize("NFKD", txt)
    txt = "".join(ch for ch in txt if not unicodedata.combining(ch))
    txt = re.sub(r"\s+", " ", txt)

    return txt.strip()


def normalizar_busca(valor) -> str:
    txt = normalizar_texto(valor).upper()
    txt = re.sub(r"[^A-Z0-9]+", " ", txt)
    txt = re.sub(r"\s+", " ", txt)
    return txt.strip()


def normalizar_codigo(valor) -> str:
    return re.sub(r"[^A-Z0-9]+", "", normalizar_texto(valor).upper())


def limpar_cnpj(valor) -> str:
    return re.sub(r"\D+", "", str(valor or ""))


def formatar_cnpj(cnpj: str) -> str:
    cnpj = limpar_cnpj(cnpj)

    if len(cnpj) != 14:
        return cnpj

    return f"{cnpj[:2]}.{cnpj[2:5]}.{cnpj[5:8]}/{cnpj[8:12]}-{cnpj[12:]}"


def hash_linha(valor: str) -> str:
    return hashlib.sha1(str(valor).encode("utf-8", errors="ignore")).hexdigest()


def extrair_isin(texto: str) -> str:
    txt = normalizar_texto(texto).upper()
    m = re.search(r"\bBR[A-Z0-9]{10}\b", txt)
    return m.group(0) if m else ""


def extrair_todos_isins(texto: str) -> list[str]:
    txt = normalizar_texto(texto).upper()
    return re.findall(r"\bBR[A-Z0-9]{10}\b", txt)


def extrair_codigo_emissor_isin(isin: str) -> str:
    isin = normalizar_codigo(isin)

    if len(isin) == 12 and isin.startswith("BR"):
        return isin[2:6]

    return ""


def extrair_tipo_ativo_isin(isin: str) -> str:
    """
    Estrutura BR AAAA BBB CC D:
    BBB = tipo de ativo / sequência, posições 6:9.
    """
    isin = normalizar_codigo(isin)

    if len(isin) == 12 and isin.startswith("BR"):
        return isin[6:9]

    return ""


def extrair_especie_seq_isin(isin: str) -> str:
    """
    Estrutura BR AAAA BBB CC D:
    CC = espécie/seq., posições 9:11.
    """
    isin = normalizar_codigo(isin)

    if len(isin) == 12 and isin.startswith("BR"):
        return isin[9:11]

    return ""


def extrair_digito_isin(isin: str) -> str:
    isin = normalizar_codigo(isin)

    if len(isin) == 12 and isin.startswith("BR"):
        return isin[-1]

    return ""


def extrair_cnpj(texto: str) -> str:
    txt = str(texto or "")

    # CNPJ com ou sem máscara.
    m = re.search(r"\b\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}\b", txt)
    if m:
        cnpj = limpar_cnpj(m.group(0))
        if len(cnpj) == 14:
            return cnpj

    m = re.search(r"\b\d{14}\b", txt)
    if m:
        return m.group(0)

    return ""


def extrair_cnpj_de_ativo_everysk(valor) -> str:
    """
    Ex.: FIDC29242926000175 -> 29242926000175.
    """
    dig = limpar_cnpj(valor)

    if len(dig) >= 14:
        return dig[-14:]

    return ""


def extrair_nome_aproximado(linha: str, isin: str = "") -> str:
    """
    Como o arquivo da B3 pode variar de layout, usamos uma limpeza defensiva.
    O campo final não é perfeito, mas é útil para busca/dropdown.
    """
    txt = normalizar_texto(linha)

    if isin:
        txt = txt.replace(isin, " ")

    txt = re.sub(r"\bBR[A-Z0-9]{10}\b", " ", txt)
    txt = re.sub(r"\b\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}\b", " ", txt)
    txt = re.sub(r"\b\d{14}\b", " ", txt)

    # Remove datas AAAAMMDD e números longos que costumam ser controle/seq.
    txt = re.sub(r"\b20\d{6}\b", " ", txt)
    txt = re.sub(r"\b19\d{6}\b", " ", txt)
    txt = re.sub(r"\b\d{6,}\b", " ", txt)

    # Remove excesso de separadores.
    txt = re.sub(r"[;|,\t]+", " ", txt)
    txt = re.sub(r"\s+", " ", txt).strip()

    return txt[:350]


def detectar_codigo_emissor_emissor(linha: str) -> str:
    """
    Tentativa defensiva para EMISSOR.
    Se a linha tiver token de 4 chars, usa como código de emissor.
    """
    txt = normalizar_texto(linha).upper()
    tokens = re.findall(r"\b[A-Z0-9]{4}\b", txt)

    blacklist = {
        "DATA", "NOME", "CNPJ", "ISIN", "TIPO", "CODI", "CODG", "EMIS",
        "FUND", "MERC", "ATIV", "RAZA", "SOCI", "AAAA", "BBBB",
    }

    for token in tokens:
        if token not in blacklist:
            return token

    return ""


# =============================================================================
# ARQUIVOS
# =============================================================================

def detectar_encoding(caminho: Path) -> str:
    encodings = ["latin1", "cp1252", "utf-8-sig", "utf-8"]
    dados = caminho.read_bytes()[:300_000]

    for enc in encodings:
        try:
            dados.decode(enc)
            return enc
        except Exception:
            pass

    return "latin1"


def listar_pasta_b3() -> None:
    log(f"Listando pasta B3: {PASTA_B3}")

    if not PASTA_B3.exists():
        warn(f"Pasta não existe: {PASTA_B3}")
        return

    for p in sorted(PASTA_B3.iterdir(), key=lambda x: x.name.lower()):
        tipo = "DIR" if p.is_dir() else "FILE"
        tamanho = p.stat().st_size / 1024 if p.is_file() else 0
        log(f" - {tipo} | {p.name} | {tamanho:,.1f} KB")


def encontrar_arquivo(nome_base: str) -> Path:
    """
    Aceita:
        EMISSOR
        EMISSOR.txt
        EMISSOR.TXT
        emissor
        emissor.txt
    """
    if not PASTA_B3.exists():
        raise FileNotFoundError(f"Pasta B3 não encontrada: {PASTA_B3}")

    candidatos = [
        PASTA_B3 / nome_base,
        PASTA_B3 / f"{nome_base}.txt",
        PASTA_B3 / f"{nome_base}.TXT",
        PASTA_B3 / nome_base.lower(),
        PASTA_B3 / f"{nome_base.lower()}.txt",
        PASTA_B3 / f"{nome_base.lower()}.TXT",
    ]

    log(f"Procurando {nome_base}...")

    for c in candidatos:
        log(f"Testando candidato: {c}")
        if c.exists() and c.is_file():
            log(f"{nome_base} encontrado: {c}")
            return c

    nome_norm = nome_base.upper()

    for p in PASTA_B3.iterdir():
        if p.is_file() and p.stem.upper() == nome_norm:
            log(f"{nome_base} encontrado por stem: {p}")
            return p

    encontrados = "\n".join(f" - {p.name}" for p in PASTA_B3.iterdir())
    raise FileNotFoundError(
        f"Não encontrei {nome_base} em {PASTA_B3}\n"
        f"Arquivos encontrados:\n{encontrados}"
    )


def ler_linhas(caminho: Path, origem: str) -> pd.DataFrame:
    tamanho_mb = caminho.stat().st_size / 1024 / 1024
    log(f"Lendo {origem}: {caminho} | {tamanho_mb:,.2f} MB")

    encoding = detectar_encoding(caminho)
    log(f"Encoding detectado {origem}: {encoding}")

    linhas = caminho.read_text(encoding=encoding, errors="replace").splitlines()
    log(f"{origem}: {len(linhas):,} linhas")

    df = pd.DataFrame({
        "Origem": origem,
        "Arquivo": caminho.name,
        "Caminho": str(caminho),
        "Linha_Numero": range(1, len(linhas) + 1),
        "Linha_Raw": linhas,
        "Encoding": encoding,
        "Hash_Linha": [hash_linha(x) for x in linhas],
        "Data_Importacao": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    })

    return df


# =============================================================================
# TRATAMENTOS B3
# =============================================================================

def tratar_numeraca(df_raw: pd.DataFrame) -> pd.DataFrame:
    log("Tratando NUMERACA...")

    df = df_raw.copy()

    df["ISIN"] = df["Linha_Raw"].apply(extrair_isin)
    df["Todos_ISINs"] = df["Linha_Raw"].apply(lambda x: "|".join(extrair_todos_isins(x)))
    df["Codigo_Emissor_ISIN"] = df["ISIN"].apply(extrair_codigo_emissor_isin)
    df["Codigo_Curto_Everysk"] = df["Codigo_Emissor_ISIN"]
    df["Tipo_Ativo_ISIN"] = df["ISIN"].apply(extrair_tipo_ativo_isin)
    df["Especie_Seq_ISIN"] = df["ISIN"].apply(extrair_especie_seq_isin)
    df["Digito_ISIN"] = df["ISIN"].apply(extrair_digito_isin)
    df["CNPJ_Extraido_Linha"] = df["Linha_Raw"].apply(extrair_cnpj)
    df["Nome_Ativo_Aproximado"] = df.apply(
        lambda r: extrair_nome_aproximado(r["Linha_Raw"], r["ISIN"]),
        axis=1,
    )

    qtd = int((df["ISIN"] != "").sum())
    log(f"NUMERACA: {qtd:,} linhas com ISIN")

    return df


def tratar_emissor(df_raw: pd.DataFrame) -> pd.DataFrame:
    log("Tratando EMISSOR...")

    df = df_raw.copy()

    df["Codigo_Emissor_Aproximado"] = df["Linha_Raw"].apply(detectar_codigo_emissor_emissor)
    df["CNPJ_Emissor"] = df["Linha_Raw"].apply(extrair_cnpj)
    df["CNPJ_Emissor_Formatado"] = df["CNPJ_Emissor"].apply(formatar_cnpj)
    df["Nome_Emissor_Aproximado"] = df["Linha_Raw"].apply(extrair_nome_aproximado)

    qtd_cod = int((df["Codigo_Emissor_Aproximado"] != "").sum())
    qtd_cnpj = int((df["CNPJ_Emissor"] != "").sum())
    log(f"EMISSOR: {qtd_cod:,} linhas com código aprox. | {qtd_cnpj:,} linhas com CNPJ")

    return df


def montar_base_principal(numeraca: pd.DataFrame, emissor: pd.DataFrame) -> pd.DataFrame:
    log("Montando base principal...")

    num = numeraca[numeraca["ISIN"] != ""].copy()

    emissor_key = emissor[emissor["Codigo_Emissor_Aproximado"] != ""].copy()
    emissor_key = emissor_key.sort_values(["Codigo_Emissor_Aproximado", "Linha_Numero"])
    emissor_key = emissor_key.drop_duplicates(subset=["Codigo_Emissor_Aproximado"], keep="first")

    log(f"NUMERACA com ISIN: {len(num):,}")
    log(f"EMISSOR dedup por código: {len(emissor_key):,}")

    base = num.merge(
        emissor_key[[
            "Codigo_Emissor_Aproximado",
            "CNPJ_Emissor",
            "CNPJ_Emissor_Formatado",
            "Nome_Emissor_Aproximado",
            "Linha_Raw",
        ]].rename(columns={"Linha_Raw": "Linha_Raw_Emissor"}),
        how="left",
        left_on="Codigo_Emissor_ISIN",
        right_on="Codigo_Emissor_Aproximado",
    )

    base["CNPJ_Emissor"] = base["CNPJ_Emissor"].fillna("")
    base["CNPJ_Emissor_Formatado"] = base["CNPJ_Emissor_Formatado"].fillna("")
    base["Nome_Emissor_Aproximado"] = base["Nome_Emissor_Aproximado"].fillna("")

    base["Nome_Display_B3"] = base["Nome_Ativo_Aproximado"].fillna("")
    mask = base["Nome_Display_B3"].eq("") & base["Nome_Emissor_Aproximado"].ne("")
    base.loc[mask, "Nome_Display_B3"] = base.loc[mask, "Nome_Emissor_Aproximado"]

    base["Nome_Busca"] = (
        base["ISIN"].fillna("") + " " +
        base["Codigo_Emissor_ISIN"].fillna("") + " " +
        base["Codigo_Curto_Everysk"].fillna("") + " " +
        base["Tipo_Ativo_ISIN"].fillna("") + " " +
        base["Nome_Display_B3"].fillna("") + " " +
        base["Nome_Ativo_Aproximado"].fillna("") + " " +
        base["Nome_Emissor_Aproximado"].fillna("") + " " +
        base["CNPJ_Extraido_Linha"].fillna("") + " " +
        base["CNPJ_Emissor"].fillna("")
    ).apply(normalizar_busca)

    base["Fonte"] = "B3_ISIN"
    base["Data_Carga"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    cols = [
        "ISIN",
        "Codigo_Emissor_ISIN",
        "Codigo_Curto_Everysk",
        "Tipo_Ativo_ISIN",
        "Especie_Seq_ISIN",
        "Digito_ISIN",
        "Nome_Display_B3",
        "Nome_Ativo_Aproximado",
        "Codigo_Emissor_Aproximado",
        "Nome_Emissor_Aproximado",
        "CNPJ_Extraido_Linha",
        "CNPJ_Emissor",
        "CNPJ_Emissor_Formatado",
        "Nome_Busca",
        "Fonte",
        "Arquivo",
        "Linha_Numero",
        "Linha_Raw",
        "Linha_Raw_Emissor",
        "Data_Carga",
    ]

    for c in cols:
        if c not in base.columns:
            base[c] = ""

    antes = len(base)
    base = base[cols].drop_duplicates(subset=["ISIN"], keep="first")
    depois = len(base)

    log(f"Base principal dedup por ISIN: {antes:,} -> {depois:,}")

    base = base.sort_values(["Codigo_Emissor_ISIN", "ISIN"]).reset_index(drop=True)

    return base


# =============================================================================
# DE-PARA INTERNO OPCIONAL
# =============================================================================

def achar_coluna(df: pd.DataFrame, termos: list[str]) -> Optional[str]:
    termos_n = [normalizar_busca(t) for t in termos]

    for col in df.columns:
        col_n = normalizar_busca(col)
        if any(t in col_n for t in termos_n):
            return col

    return None


def carregar_depara_interno() -> pd.DataFrame:
    log("Procurando de-para interno Cotas x ISIN...")

    caminho = next((p for p in ARQUIVOS_DEPARA_INTERNO if p.exists()), None)

    if caminho is None:
        log("De-para interno não encontrado. Seguindo só com B3.")
        return pd.DataFrame()

    log(f"De-para interno encontrado: {caminho}")

    try:
        df = pd.read_excel(caminho, dtype=str)
    except Exception as exc:
        warn(f"Não consegui ler de-para interno: {exc}")
        return pd.DataFrame()

    if df.empty:
        log("De-para interno vazio.")
        return pd.DataFrame()

    col_isin = achar_coluna(df, ["ISIN"])
    col_cota = achar_coluna(df, ["COTA", "NOME", "FUNDO", "CLASSE"])
    col_cnpj = achar_coluna(df, ["CNPJ"])

    log(f"Colunas de-para detectadas: COTA={col_cota} | ISIN={col_isin} | CNPJ={col_cnpj}")

    out = pd.DataFrame()
    out["Arquivo_DePara"] = str(caminho)
    out["Linha_DePara"] = range(1, len(df) + 1)
    out["Nome_Cota_DePara"] = df[col_cota].map(normalizar_texto) if col_cota else ""
    out["ISIN"] = df[col_isin].map(lambda x: extrair_isin(str(x))) if col_isin else ""
    out["CNPJ_Fundo_DePara"] = df[col_cnpj].map(limpar_cnpj) if col_cnpj else ""
    out["Codigo_Emissor_ISIN"] = out["ISIN"].map(extrair_codigo_emissor_isin)
    out["Nome_Busca_DePara"] = (
        out["Nome_Cota_DePara"].fillna("") + " " +
        out["ISIN"].fillna("") + " " +
        out["Codigo_Emissor_ISIN"].fillna("") + " " +
        out["CNPJ_Fundo_DePara"].fillna("")
    ).apply(normalizar_busca)
    out["Data_Carga"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    antes = len(out)
    out = out[out["ISIN"] != ""].copy()
    out = out.drop_duplicates(subset=["ISIN"], keep="first")
    depois = len(out)

    log(f"De-para interno tratado: {antes:,} -> {depois:,} ISINs únicos")

    return out


def enriquecer_base_com_depara(base: pd.DataFrame, depara: pd.DataFrame) -> pd.DataFrame:
    base = base.copy()

    if depara.empty:
        base["Nome_Cota_DePara"] = ""
        base["CNPJ_Fundo_DePara"] = ""
        base["Nome_Display_Final"] = base["Nome_Display_B3"]
        base["Fonte_Nome_Final"] = "B3"
        return base

    log("Enriquecendo base B3 com de-para interno...")

    out = base.merge(
        depara[["ISIN", "Nome_Cota_DePara", "CNPJ_Fundo_DePara", "Nome_Busca_DePara"]],
        how="left",
        on="ISIN",
    )

    out["Nome_Cota_DePara"] = out["Nome_Cota_DePara"].fillna("")
    out["CNPJ_Fundo_DePara"] = out["CNPJ_Fundo_DePara"].fillna("")

    out["Nome_Display_Final"] = out["Nome_Cota_DePara"]
    out.loc[out["Nome_Display_Final"].eq(""), "Nome_Display_Final"] = out["Nome_Display_B3"]

    out["Fonte_Nome_Final"] = "B3"
    out.loc[out["Nome_Cota_DePara"].ne(""), "Fonte_Nome_Final"] = "DEPARA_INTERNO"

    out["Nome_Busca"] = (
        out["Nome_Busca"].fillna("") + " " +
        out["Nome_Busca_DePara"].fillna("")
    ).apply(normalizar_busca)

    qtd = int((out["Fonte_Nome_Final"] == "DEPARA_INTERNO").sum())
    log(f"Linhas enriquecidas por de-para interno: {qtd:,}")

    return out


# =============================================================================
# SAÍDAS
# =============================================================================

def salvar_excel_csv(base: pd.DataFrame) -> None:
    PASTA_CONFIG.mkdir(parents=True, exist_ok=True)

    log(f"Salvando Excel: {SAIDA_EXCEL}")
    base.to_excel(SAIDA_EXCEL, index=False)

    log(f"Salvando CSV: {SAIDA_CSV}")
    base.to_csv(SAIDA_CSV, index=False, sep=";", encoding="utf-8-sig")


def gravar_sqlite(base: pd.DataFrame, numeraca: pd.DataFrame, emissor: pd.DataFrame, depara: pd.DataFrame) -> None:
    PASTA_BANCO.mkdir(parents=True, exist_ok=True)

    log(f"Abrindo SQLite: {BANCO_SQLITE}")
    con = sqlite3.connect(BANCO_SQLITE)

    try:
        con.execute("PRAGMA journal_mode=WAL;")
        con.execute("PRAGMA synchronous=NORMAL;")
        con.execute("PRAGMA temp_store=MEMORY;")

        # Normaliza nomes de colunas para SQL em lower snake leve.
        def sql_cols(df: pd.DataFrame) -> pd.DataFrame:
            out = df.copy()
            out.columns = [
                re.sub(r"[^a-z0-9_]+", "_", normalizar_texto(c).lower()).strip("_")
                for c in out.columns
            ]
            return out

        base_sql = sql_cols(base)
        numeraca_sql = sql_cols(numeraca)
        emissor_sql = sql_cols(emissor)
        depara_sql = sql_cols(depara) if not depara.empty else pd.DataFrame()

        log(f"Gravando {TABELA_BASE}: {len(base_sql):,} linhas")
        base_sql.to_sql(TABELA_BASE, con, if_exists="replace", index=False)

        log(f"Gravando {TABELA_NUMERACA_RAW}: {len(numeraca_sql):,} linhas")
        numeraca_sql.to_sql(TABELA_NUMERACA_RAW, con, if_exists="replace", index=False)

        log(f"Gravando {TABELA_EMISSOR_RAW}: {len(emissor_sql):,} linhas")
        emissor_sql.to_sql(TABELA_EMISSOR_RAW, con, if_exists="replace", index=False)

        if not depara_sql.empty:
            log(f"Gravando {TABELA_DEPARA_INTERNO}: {len(depara_sql):,} linhas")
            depara_sql.to_sql(TABELA_DEPARA_INTERNO, con, if_exists="replace", index=False)

        indices = [
            f"CREATE UNIQUE INDEX IF NOT EXISTS idx_{TABELA_BASE}_isin ON {TABELA_BASE}(isin);",
            f"CREATE INDEX IF NOT EXISTS idx_{TABELA_BASE}_codigo_emissor ON {TABELA_BASE}(codigo_emissor_isin);",
            f"CREATE INDEX IF NOT EXISTS idx_{TABELA_BASE}_codigo_curto ON {TABELA_BASE}(codigo_curto_everysk);",
            f"CREATE INDEX IF NOT EXISTS idx_{TABELA_BASE}_cnpj_emissor ON {TABELA_BASE}(cnpj_emissor);",
            f"CREATE INDEX IF NOT EXISTS idx_{TABELA_BASE}_nome_busca ON {TABELA_BASE}(nome_busca);",
        ]

        log("Criando índices...")
        for sql in indices:
            try:
                con.execute(sql)
                log(f"Índice OK: {sql}")
            except Exception as exc:
                warn(f"Falha criando índice: {sql} | {exc}")

        log_df_import = pd.DataFrame([{
            "data_importacao": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "script": "00_tratar_base_isin_b3.py",
            "pasta_b3": str(PASTA_B3),
            "banco_sqlite": str(BANCO_SQLITE),
            "arquivo_log": str(ARQ_LOG),
            "linhas_base": len(base),
            "linhas_numeraca": len(numeraca),
            "linhas_emissor": len(emissor),
            "linhas_depara": len(depara),
            "status": "OK",
        }])

        log_df_import.to_sql(TABELA_LOG, con, if_exists="append", index=False)

        con.commit()

        qtd_base = con.execute(f"select count(*) from {TABELA_BASE}").fetchone()[0]
        log(f"Validação SQLite {TABELA_BASE}: {qtd_base:,} linhas")

        for codigo in ["05NF", "FPRM", "0H5D"]:
            qtd = con.execute(
                f"select count(*) from {TABELA_BASE} where codigo_emissor_isin = ?",
                (codigo,),
            ).fetchone()[0]
            log(f"Validação código {codigo}: {qtd:,} linha(s)")

    finally:
        con.close()
        log("SQLite fechado.")


def gerar_validacao(base: pd.DataFrame, numeraca: pd.DataFrame, emissor: pd.DataFrame, depara: pd.DataFrame) -> None:
    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)

    log(f"Gerando validação: {SAIDA_VALIDACAO}")

    exemplos = base[base["Codigo_Emissor_ISIN"].isin(CODIGOS_PRE_TRADE_EXEMPLO)].copy()

    resumo = pd.DataFrame([
        {"Item": "Pasta_B3", "Valor": str(PASTA_B3)},
        {"Item": "Banco_SQLite", "Valor": str(BANCO_SQLITE)},
        {"Item": "Base_Excel", "Valor": str(SAIDA_EXCEL)},
        {"Item": "Base_CSV", "Valor": str(SAIDA_CSV)},
        {"Item": "Arquivo_Log", "Valor": str(ARQ_LOG)},
        {"Item": "Linhas_Base", "Valor": len(base)},
        {"Item": "Linhas_NUMERACA", "Valor": len(numeraca)},
        {"Item": "Linhas_EMISSOR", "Valor": len(emissor)},
        {"Item": "Linhas_DePara", "Valor": len(depara)},
        {"Item": "Data_Execucao", "Valor": datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
    ])

    with pd.ExcelWriter(SAIDA_VALIDACAO, engine="openpyxl") as writer:
        resumo.to_excel(writer, sheet_name="Resumo", index=False)
        base.head(10000).to_excel(writer, sheet_name="Base_Amostra", index=False)
        exemplos.to_excel(writer, sheet_name="Exemplos_PreTrade", index=False)
        numeraca.head(500).to_excel(writer, sheet_name="NUMERACA_Amostra", index=False)
        emissor.head(500).to_excel(writer, sheet_name="EMISSOR_Amostra", index=False)

        if not depara.empty:
            depara.head(5000).to_excel(writer, sheet_name="DePara_Amostra", index=False)

    log(f"Validação gerada: {SAIDA_VALIDACAO}")


# =============================================================================
# MAIN
# =============================================================================

def main() -> None:
    inicio = datetime.now()

    try:
        PASTA_CONFIG.mkdir(parents=True, exist_ok=True)
        PASTA_BANCO.mkdir(parents=True, exist_ok=True)
        PASTA_SAIDA.mkdir(parents=True, exist_ok=True)

        log("=" * 100)
        log("00_TRATAR_BASE_ISIN_B3")
        log("=" * 100)
        log(f"CORE_DIR:      {CORE_DIR}")
        log(f"PASTA_B3:      {PASTA_B3}")
        log(f"BANCO_SQLITE:  {BANCO_SQLITE}")
        log(f"LOG:           {ARQ_LOG}")

        log("Etapa 0/9 - Listando pasta B3")
        listar_pasta_b3()

        log("Etapa 1/9 - Encontrando arquivos EMISSOR e NUMERACA")
        arq_emissor = encontrar_arquivo("EMISSOR")
        arq_numeraca = encontrar_arquivo("NUMERACA")

        log("Etapa 2/9 - Lendo arquivos brutos")
        emissor_raw = ler_linhas(arq_emissor, "EMISSOR")
        numeraca_raw = ler_linhas(arq_numeraca, "NUMERACA")
        log_df(emissor_raw, "EMISSOR raw")
        log_df(numeraca_raw, "NUMERACA raw")

        log("Etapa 3/9 - Tratando EMISSOR")
        emissor = tratar_emissor(emissor_raw)
        log_df(emissor[["Codigo_Emissor_Aproximado", "CNPJ_Emissor", "Nome_Emissor_Aproximado"]], "EMISSOR tratado")

        log("Etapa 4/9 - Tratando NUMERACA")
        numeraca = tratar_numeraca(numeraca_raw)
        log_df(numeraca[["ISIN", "Codigo_Emissor_ISIN", "Nome_Ativo_Aproximado"]], "NUMERACA tratado")

        log("Etapa 5/9 - Montando base principal")
        base = montar_base_principal(numeraca, emissor)
        log_df(base[["ISIN", "Codigo_Emissor_ISIN", "Nome_Display_B3", "CNPJ_Emissor"]], "Base principal")

        log("Etapa 6/9 - Carregando de-para interno opcional")
        depara = carregar_depara_interno()
        if not depara.empty:
            log_df(depara[["ISIN", "Codigo_Emissor_ISIN", "Nome_Cota_DePara"]], "De-para interno")

        log("Etapa 7/9 - Enriquecendo com de-para interno")
        base = enriquecer_base_com_depara(base, depara)
        log_df(base[["ISIN", "Codigo_Emissor_ISIN", "Nome_Display_Final", "Fonte_Nome_Final"]], "Base enriquecida")

        log("Etapa 8/9 - Salvando Excel/CSV e SQLite")
        salvar_excel_csv(base)
        gravar_sqlite(base, numeraca, emissor, depara)

        log("Etapa 9/9 - Gerando validação")
        gerar_validacao(base, numeraca, emissor, depara)

        duracao = datetime.now() - inicio

        log("-" * 100)
        log("CONCLUÍDO COM SUCESSO")
        log(f"Linhas base final: {len(base):,}")
        log(f"Excel: {SAIDA_EXCEL}")
        log(f"SQLite: {BANCO_SQLITE} | tabela {TABELA_BASE}")
        log(f"Validação: {SAIDA_VALIDACAO}")
        log(f"Log: {ARQ_LOG}")
        log(f"Duração: {duracao}")
        log("-" * 100)
        log("Consultas úteis:")
        log("select * from b3_isin_base where codigo_emissor_isin = '05NF';")
        log("select * from b3_isin_base where isin like 'BR05NF%';")
        log("=" * 100)

    except Exception as exc:
        error("=" * 100)
        error("ERRO NO 00_TRATAR_BASE_ISIN_B3")
        error("=" * 100)
        error(str(exc))
        error(traceback.format_exc())
        error(f"Log salvo em: {ARQ_LOG}")
        raise


if __name__ == "__main__":
    main()
