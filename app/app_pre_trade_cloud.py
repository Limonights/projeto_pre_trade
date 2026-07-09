from pathlib import Path
from datetime import datetime
import sqlite3
import re

import pandas as pd
import streamlit as st




# =============================================================================
# CONFIGURAÇÕES
# =============================================================================

# =============================================================================
# CONFIGURAÇÃO CLOUD / LOCAL
# =============================================================================
# Streamlit Cloud não enxerga o X:\.
# Por isso, a versão cloud usa caminhos relativos ao repositório GitHub.
# Estrutura esperada no Git:
#   app/app_pre_trade_cloud.py
#   data/pre_trade.sqlite
#   config/CotasVsISIN 2.xlsx   opcional, se quiser subir o de-para
#
# Localmente, se o banco em data/pre_trade.sqlite não existir,
# o app cai automaticamente para o banco original do X:\Projeto_Pre_Trade.
BASE_DIR = Path(__file__).resolve().parents[1]

BANCO_CLOUD = BASE_DIR / "data" / "pre_trade.sqlite"
BANCO_LOCAL = Path(r"X:\Projeto_Pre_Trade\banco\pre_trade.sqlite")
BANCO = BANCO_CLOUD if BANCO_CLOUD.exists() else BANCO_LOCAL

PASTA_SAIDA = BASE_DIR / "saida" / "validacoes"
PASTA_CONFIG = BASE_DIR / "config"
PASTA_FONTES_B3 = BASE_DIR / "fontes_b3" / "isinp"

ARQUIVOS_DEPARA_COTAS_ISIN = [
    PASTA_CONFIG / "CotasVsISIN 2.xlsx",
    PASTA_CONFIG / "CotasVsISIN.xlsx",
    PASTA_CONFIG / "de_para_cotas_isin.xlsx",
    PASTA_FONTES_B3 / "CotasVsISIN 2.xlsx",
    PASTA_FONTES_B3 / "CotasVsISIN.xlsx",
    PASTA_FONTES_B3 / "de_para_cotas_isin.xlsx",
]

PASTA_SAIDA.mkdir(parents=True, exist_ok=True)

TABELA_REGRAS = "everysk_regras_consolidado"
TABELA_ATIVOS = "everysk_ativos_consolidado"

LIMIAR_PROXIMO_LIMITE = 0.90
FOLGA_PP_ATENCAO = 2.0

# =============================================================================
# DE-PARA CONSULTORIA
# =============================================================================
# Códigos identificados no relatório Everysk.
# A regra de "Concentração por Consultoria" usa a Agregação como consultoria
# e os ativos trazem o código no campo Emissor.
DEPARA_CONSULTORIA_LISTA = [
    ("0H5D", "FLOW"),
    ("0ERW", "CREFAZ"),
    ("0661", "PILAR"),
    ("661", "PILAR"),
    ("0AWU", "CERES"),
    ("05NF", "CONSIGA"),
    ("0DLO", "CERES"),
    ("FPRM", "FLOW"),
    ("BRAF", "LEVE"),
    ("0KFK", "FLOW"),
    ("01W8", "SOMA"),
    ("0JOR", "CERES"),
    ("0C8R", "PATRIMONIAL"),
    ("023V", "CERES"),
]

def _normalizar_chave_depara(valor) -> str:
    if valor is None:
        return ""

    try:
        if pd.isna(valor):
            return ""
    except Exception:
        pass

    return re.sub(r"[^A-Z0-9]+", "", str(valor).upper().strip())

DEPARA_CONSULTORIA = {
    _normalizar_chave_depara(chave): str(consultoria).strip().upper()
    for chave, consultoria in DEPARA_CONSULTORIA_LISTA
}



# =============================================================================
# FUNÇÕES UTILITÁRIAS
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


def limpar_cnpj(txt) -> str:
    if txt is None:
        return ""

    try:
        if pd.isna(txt):
            return ""
    except Exception:
        pass

    # Corrige casos que vieram do Excel/SQLite como 60851421000158.0
    if isinstance(txt, float):
        if txt.is_integer():
            txt = str(int(txt))
        else:
            txt = str(txt)

    texto = str(txt).strip()

    if re.fullmatch(r"\d+\.0", texto):
        texto = texto[:-2]

    return re.sub(r"\D", "", texto)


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

    txt_norm = txt.lower()

    if txt_norm in ["-", "no result", "no value", "nan", "none"]:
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


def formatar_moeda(valor) -> str:
    if valor is None or pd.isna(valor):
        return "-"

    try:
        return f"R$ {float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(valor)


def formatar_pct(valor) -> str:
    if valor is None or pd.isna(valor):
        return "-"

    try:
        return f"{float(valor):,.4f}%".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(valor)


def encontrar_coluna(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    mapa = {normalizar_texto(c): c for c in df.columns}

    for candidato in candidatos:
        chave = normalizar_texto(candidato)

        if chave in mapa:
            return mapa[chave]

    return None


def tabela_existe(conn: sqlite3.Connection, tabela: str) -> bool:
    query = """
        SELECT name
        FROM sqlite_master
        WHERE type = 'table'
          AND name = ?
    """
    cur = conn.execute(query, (tabela,))
    return cur.fetchone() is not None


def criterio_tem_limite(criterio) -> bool:
    c = normalizar_texto(criterio)

    if not c:
        return False

    sem_limite = [
        "nocriteria",
        "no criteria",
        "sem criterio",
        "sem critério",
        "-",
        "nan",
        "none",
    ]

    if c in sem_limite:
        return False

    return True



def texto_util(valor) -> bool:
    if valor is None:
        return False

    try:
        if pd.isna(valor):
            return False
    except Exception:
        pass

    texto = str(valor).strip()

    if not texto:
        return False

    return normalizar_texto(texto) not in [
        "nan",
        "none",
        "-",
        "no result",
        "no value",
        "sem resultado",
        "sem valor",
        "null",
    ]


def agregacao_util(valor) -> bool:
    return texto_util(valor)


def regra_eh_agregacao(row: pd.Series) -> bool:
    grupo = normalizar_texto(row.get("Grupo_Regra_Enquadramento", ""))
    secao = normalizar_texto(row.get("Secao_Tabela_Everysk", ""))
    contexto = normalizar_texto(row.get("Contexto_Tabela_Everysk", ""))

    return (
        "agregacao" in grupo
        or "agregação" in grupo
        or "agregacao" in secao
        or "agregação" in secao
        or "agregacao" in contexto
        or "agregação" in contexto
    )


def regra_eh_mesmo_devedor_ou_coobrigacao(texto_regra: str) -> bool:
    texto = normalizar_texto(texto_regra)

    return any(
        p in texto
        for p in [
            "mesmo devedor",
            "mesma pessoa",
            "mesma entidade",
            "coobrigacao",
            "coobrigação",
            "devedor ou de coobrigacao",
            "devedor ou de coobrigação",
        ]
    )


def regra_eh_cota_fidc_investido(texto_regra: str) -> bool:
    texto = normalizar_texto(texto_regra)

    return (
        "fidc" in texto
        and any(
            p in texto
            for p in [
                "cotas",
                "cota",
                "classe investida",
                "fidc investido",
                "fidcs investidos",
                "fundos de investimento em direitos creditorios",
                "fundos de investimento em direitos creditórios",
            ]
        )
    )


def regra_eh_fidc_generica_sem_cotas(texto_regra: str) -> bool:
    texto = normalizar_texto(texto_regra)

    return (
        ("direitos creditorios" in texto or "direitos creditórios" in texto)
        and "cota" not in texto
        and "cotas" not in texto
        and "fidc investido" not in texto
        and "fidcs investidos" not in texto
    )



# =============================================================================
# CONSULTORIA
# =============================================================================

def normalizar_chave_consultoria(valor) -> str:
    return _normalizar_chave_depara(valor)


def valor_textual_util(valor) -> bool:
    return texto_util(valor)


def regra_eh_consultoria(row: pd.Series) -> bool:
    texto = normalizar_texto(
        " ".join([
            str(row.get("Resolução", "")),
            str(row.get("Descrição", "")),
            str(row.get("Conjunto", "")),
            str(row.get("Grupo_Regra_Enquadramento", "")),
            str(row.get("Agregação", row.get("Agregacao", ""))),
        ])
    )

    return (
        "consultoria" in texto
        or "consultor" in texto
        or "advisory" in texto
    )


def consultoria_regra(row: pd.Series) -> str:
    agregacao = row.get("Agregação", row.get("Agregacao", ""))

    if not valor_textual_util(agregacao):
        return ""

    texto = str(agregacao).strip().upper()
    texto_norm = normalizar_texto(texto)

    if texto_norm in ["no value", "no result", "nan", "none", "-", ""]:
        return ""

    return texto


def buscar_consultoria_por_chaves(*valores) -> str:
    """
    Busca consultoria por igualdade ou por código contido no campo.
    Ex.: Emissor = 05NF -> CONSIGA.
    """
    chaves = [normalizar_chave_consultoria(v) for v in valores if normalizar_chave_consultoria(v)]

    for chave in chaves:
        if chave in DEPARA_CONSULTORIA:
            return DEPARA_CONSULTORIA[chave]

    for chave in chaves:
        for codigo, consultoria in DEPARA_CONSULTORIA.items():
            if codigo and codigo in chave:
                return consultoria

    return ""


def mapear_consultoria_linha(row: pd.Series) -> str:
    """
    Primeiro tenta coluna nativa de consultoria.
    Se não existir, usa de-para por Ativo/Emissor/campos cadastrais.
    """
    for col in row.index:
        if "consult" in normalizar_texto(col):
            valor = row.get(col)
            if valor_textual_util(valor):
                return str(valor).strip().upper()

    return buscar_consultoria_por_chaves(
        row.get("Ativo", ""),
        row.get("Emissor", ""),
        row.get("Tipo Instrumento", row.get("Tipo_Instrumento", "")),
        row.get("Subtipo Instrumento", row.get("Subtipo_Instrumento", "")),
        row.get("Classe Ativo", row.get("Classe_Ativo", "")),
        row.get("Subclasse Ativo", row.get("Subclasse_Ativo", "")),
    )


def aplicar_consultoria_ativos(ativos: pd.DataFrame) -> pd.DataFrame:
    if ativos.empty:
        return ativos.copy()

    base = ativos.copy()
    base["Consultoria"] = base.apply(mapear_consultoria_linha, axis=1)
    return base


def calcular_exposicao_atual_por_consultoria(
    ativos_fundo: pd.DataFrame,
    consultoria: str,
) -> tuple[float, float, int]:
    """
    Exposição financeira dos ativos mapeados para uma consultoria.
    Esta métrica é apenas diagnóstico; para status da regra usamos o Valor do Everysk,
    pois o relatório já consolida direto/indireto na agregação.
    """
    if ativos_fundo.empty or "Consultoria" not in ativos_fundo.columns:
        return 0.0, 0.0, 0

    consultoria_n = normalizar_texto(consultoria)

    if not consultoria_n:
        return 0.0, 0.0, 0

    col_valor = "valor_financeiro_num" if "valor_financeiro_num" in ativos_fundo.columns else encontrar_coluna(ativos_fundo, ["Valor $", "Valor"])

    if not col_valor:
        return 0.0, 0.0, 0

    base = ativos_fundo[
        ativos_fundo["Consultoria"].astype(str).map(normalizar_texto) == consultoria_n
    ].copy()

    if base.empty:
        return 0.0, 0.0, 0

    if col_valor != "valor_financeiro_num":
        base["_valor_tmp_consultoria"] = base[col_valor].map(parse_numero)
        col_valor_calc = "_valor_tmp_consultoria"
    else:
        col_valor_calc = col_valor

    valor = pd.to_numeric(base[col_valor_calc], errors="coerce").dropna().sum()

    return float(valor), 0.0, len(base)


def diagnostico_consultoria_texto(regras_fundo: pd.DataFrame, ativos_fundo: pd.DataFrame, consultoria_ativo: str) -> dict:
    regras_cons = regras_fundo[regras_fundo.apply(regra_eh_consultoria, axis=1)].copy() if not regras_fundo.empty else pd.DataFrame()

    return {
        "regras_consultoria": len(regras_cons),
        "ativos_com_consultoria": int(ativos_fundo["Consultoria"].astype(str).str.strip().ne("").sum()) if "Consultoria" in ativos_fundo.columns else 0,
        "ativos_sem_consultoria": int(ativos_fundo["Consultoria"].astype(str).str.strip().eq("").sum()) if "Consultoria" in ativos_fundo.columns else len(ativos_fundo),
        "consultoria_ativo_selecionado": consultoria_ativo or "Não mapeada",
        "agregacoes_regras_consultoria": sorted(regras_cons.apply(consultoria_regra, axis=1).dropna().astype(str).unique().tolist()) if not regras_cons.empty else [],
    }


# =============================================================================
# LEITURA DO BANCO
# =============================================================================

def carregar_tabelas(caminho_banco: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    banco = Path(caminho_banco)

    if not banco.exists():
        raise FileNotFoundError(f"Banco não encontrado: {banco}")

    with sqlite3.connect(banco) as conn:
        if not tabela_existe(conn, TABELA_REGRAS):
            raise ValueError(f"Tabela não encontrada no banco: {TABELA_REGRAS}")

        if not tabela_existe(conn, TABELA_ATIVOS):
            raise ValueError(f"Tabela não encontrada no banco: {TABELA_ATIVOS}")

        regras = pd.read_sql_query(f'SELECT * FROM "{TABELA_REGRAS}"', conn)
        ativos = pd.read_sql_query(f'SELECT * FROM "{TABELA_ATIVOS}"', conn)

    return regras, ativos



def consolidar_posicoes_ativos_pre_trade(ativos: pd.DataFrame) -> pd.DataFrame:
    """
    Consolidação segura da carteira do Everysk.

    Correção da v25:
    - Não agrupa mais tudo por Ativo + Emissor usando o menor valor positivo.
    - Isso derrubava várias séries/cotas do mesmo FIDC para apenas uma linha.
      Ex.: FIDC37284201000178 / 661 tinha várias linhas e ficava só a menor.
    - Agora:
        1) remove duplicidade exata;
        2) preserva linhas com valores financeiros diferentes;
        3) adiciona colunas de diagnóstico para o app saber quando há várias séries.
    """
    if ativos.empty:
        return ativos.copy()

    base = ativos.copy()
    linhas_antes = len(base)

    if "valor_financeiro_num" not in base.columns:
        col_valor = encontrar_coluna(base, ["Valor $", "Valor"])
        base["valor_financeiro_num"] = base[col_valor].map(parse_numero) if col_valor else None

    if "valor_pct_num" not in base.columns:
        col_valor_pct = encontrar_coluna(base, ["Valor %"])
        base["valor_pct_num"] = base[col_valor_pct].map(parse_numero) if col_valor_pct else None

    if "exposicao_pct_num" not in base.columns:
        col_exp = encontrar_coluna(base, ["Exposição", "Exposicao"])
        base["exposicao_pct_num"] = base[col_exp].map(parse_numero) if col_exp else None

    colunas_texto = [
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
            "Público Alvo",
            "Publico Alvo",
        ]
        if c in base.columns
    ]

    for col in colunas_texto:
        base[col] = base[col].fillna("").astype(str).str.strip()

    # Normalizações auxiliares para dedupe sem perder séries.
    base["_valor_dedupe"] = pd.to_numeric(base["valor_financeiro_num"], errors="coerce").round(2)
    base["_valor_pct_dedupe"] = pd.to_numeric(base["valor_pct_num"], errors="coerce").round(4)
    base["_expo_pct_dedupe"] = pd.to_numeric(base["exposicao_pct_num"], errors="coerce").round(4)

    colunas_base = [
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
            "Público Alvo",
            "Publico Alvo",
        ]
        if c in base.columns
    ]

    colunas_dedupe = colunas_base + ["_valor_dedupe", "_valor_pct_dedupe", "_expo_pct_dedupe"]

    base["_Qtd_Linhas_Duplicidade_Exata"] = (
        base
        .groupby(colunas_dedupe, dropna=False)["valor_financeiro_num"]
        .transform("size")
    )

    base = (
        base
        .sort_values(colunas_dedupe, kind="stable")
        .drop_duplicates(subset=colunas_dedupe, keep="first")
        .copy()
    )

    col_ativo = encontrar_coluna(base, ["Ativo"])
    col_emissor = encontrar_coluna(base, ["Emissor"])

    grupo_ativo = [c for c in ["Data_Base", "Fundo", "CNPJ_Fundo", col_ativo, col_emissor] if c and c in base.columns]

    if grupo_ativo:
        base["Qtd_Linhas_Mesmo_Ativo_Emissor"] = (
            base
            .groupby(grupo_ativo, dropna=False)["valor_financeiro_num"]
            .transform("size")
        )

        base["Qtd_Valores_Distintos_Ativo_Emissor"] = (
            base
            .groupby(grupo_ativo, dropna=False)["_valor_dedupe"]
            .transform("nunique")
        )
    else:
        base["Qtd_Linhas_Mesmo_Ativo_Emissor"] = 1
        base["Qtd_Valores_Distintos_Ativo_Emissor"] = 1

    def status_consolidacao(row):
        if row.get("Qtd_Valores_Distintos_Ativo_Emissor", 1) > 1:
            return "Mantido: múltiplas séries/valores no mesmo Ativo+Emissor"

        if row.get("_Qtd_Linhas_Duplicidade_Exata", 1) > 1:
            return "Consolidado: duplicidade exata removida"

        return "Único"

    base["Status_Consolidacao_Ativo"] = base.apply(status_consolidacao, axis=1)
    base["Qtd_Linhas_Origem"] = base["Qtd_Linhas_Mesmo_Ativo_Emissor"]
    base["Valor_Carteira_Atual"] = base["valor_financeiro_num"]

    col_valor_txt = encontrar_coluna(base, ["Valor $", "Valor"])
    col_valor_pct_txt = encontrar_coluna(base, ["Valor %"])
    col_exp_txt = encontrar_coluna(base, ["Exposição", "Exposicao"])

    if col_valor_txt:
        base[col_valor_txt] = base["valor_financeiro_num"]

    if col_valor_pct_txt:
        base[col_valor_pct_txt] = base["valor_pct_num"]

    if col_exp_txt:
        base[col_exp_txt] = base["exposicao_pct_num"]

    base = base.drop(columns=["_valor_dedupe", "_valor_pct_dedupe", "_expo_pct_dedupe"], errors="ignore")
    base = base.reset_index(drop=True)

    base.attrs["linhas_antes_consolidacao"] = linhas_antes
    base.attrs["linhas_depois_consolidacao"] = len(base)
    base.attrs["linhas_consolidadas"] = linhas_antes - len(base)

    return base



def preparar_colunas_ativos(ativos: pd.DataFrame) -> pd.DataFrame:
    base = ativos.copy()

    col_valor = encontrar_coluna(base, ["Valor $", "Valor", "Valor_$_", "valor $"])
    col_exposicao = encontrar_coluna(base, ["Exposição", "Exposicao"])
    col_valor_pct = encontrar_coluna(base, ["Valor %", "Valor_%"])

    if col_valor:
        base["valor_financeiro_num"] = base[col_valor].map(parse_numero)
    else:
        base["valor_financeiro_num"] = None

    if col_exposicao:
        base["exposicao_pct_num"] = base[col_exposicao].map(parse_numero)
    else:
        base["exposicao_pct_num"] = None

    if col_valor_pct:
        base["valor_pct_num"] = base[col_valor_pct].map(parse_numero)
    else:
        base["valor_pct_num"] = None

    return base


def preparar_colunas_regras(regras: pd.DataFrame) -> pd.DataFrame:
    base = regras.copy()

    if "Limite" not in base.columns:
        base["Limite"] = None

    if "Valor" not in base.columns:
        base["Valor"] = None

    if "Critério" not in base.columns:
        base["Critério"] = None

    base["limite_num"] = base["Limite"].map(parse_numero)
    base["valor_atual_num"] = base["Valor"].map(parse_numero)

    return base


def filtrar_por_fundo(df: pd.DataFrame, data_base: str, fundo: str, cnpj_fundo: str) -> pd.DataFrame:
    base = df.copy()

    if "Data_Base" in base.columns:
        base = base[base["Data_Base"].astype(str) == str(data_base)]

    if cnpj_fundo and "CNPJ_Fundo" in base.columns:
        base = base[base["CNPJ_Fundo"].astype(str) == str(cnpj_fundo)]
    elif fundo and "Fundo" in base.columns:
        base = base[base["Fundo"].astype(str) == str(fundo)]

    return base.copy()


def calcular_pl_estimado(ativos_fundo: pd.DataFrame) -> float:
    if "valor_financeiro_num" not in ativos_fundo.columns:
        return 0.0

    col_ativo = encontrar_coluna(ativos_fundo, ["Ativo"])

    if col_ativo:
        total = ativos_fundo[
            ativos_fundo[col_ativo].astype(str).str.strip().str.lower() == "total"
        ]

        if not total.empty:
            valor_total = total["valor_financeiro_num"].dropna()

            if not valor_total.empty:
                return float(valor_total.iloc[0])

    soma = ativos_fundo["valor_financeiro_num"].dropna().sum()
    return float(soma)


# =============================================================================
# MOTOR DE MATCH / SIMULAÇÃO
# =============================================================================

def classificar_status_pos_trade(criterio, limite, valor_pos) -> str:
    c = normalizar_texto(criterio)

    if "prohibited" in c or "proibido" in c:
        if valor_pos is None:
            return "NÃO NUMÉRICO"
        if abs(valor_pos) > 0:
            return "REPROVADO / PROIBIDO COM VALOR"
        return "OK"

    if not criterio_tem_limite(criterio):
        return "SEM CRITÉRIO"

    if limite is None or valor_pos is None:
        return "NÃO NUMÉRICO"

    if "lessorequal" in c or "menor" in c or "<=" in c:
        if valor_pos > limite:
            return "REPROVADO / ACIMA DO LIMITE"

        uso = valor_pos / limite if limite else None
        folga_pp = limite - valor_pos

        if uso is not None and uso >= LIMIAR_PROXIMO_LIMITE:
            return "ALERTA / PRÓXIMO DO LIMITE"

        if folga_pp <= FOLGA_PP_ATENCAO:
            return "ATENÇÃO"

        return "OK"

    if "greaterorequal" in c or "maior" in c or ">=" in c:
        if valor_pos < limite:
            return "REPROVADO / ABAIXO DO MÍNIMO"

        folga_pp = valor_pos - limite

        if folga_pp <= FOLGA_PP_ATENCAO:
            return "ATENÇÃO"

        return "OK"

    return "CRITÉRIO NÃO MAPEADO"


def recomendar_acao(status: str) -> str:
    s = normalizar_texto(status)

    if s == "ok":
        return "Sem acao"

    if s == "sem criterio":
        return "Regra informativa / sem limite numerico"

    if "alerta" in s or "atencao" in s:
        return "Revisar antes de operar"

    if "reprovado" in s:
        return "Bloquear pre-trade ou escalar para Compliance/Risco"

    if "nao numerico" in s:
        return "Revisar parse/regra"

    if "nao mapeado" in s:
        return "Mapear criterio antes de usar no motor"

    return "Revisar"


def prioridade_status(status: str) -> int:
    s = normalizar_texto(status)

    if "reprovado" in s:
        return 1

    if "alerta" in s:
        return 2

    if "atencao" in s:
        return 3

    if "nao numerico" in s:
        return 4

    if "nao mapeado" in s:
        return 5

    if s == "ok":
        return 6

    if s == "sem criterio":
        return 7

    return 9


def texto_ordem(ordem: dict) -> str:
    return normalizar_texto(
        " ".join([
            ordem.get("Ativo_Ordem", ""),
            ordem.get("Emissor_Ordem", ""),
            ordem.get("Tipo_Instrumento_Ordem", ""),
            ordem.get("Subtipo_Instrumento_Ordem", ""),
            ordem.get("Classe_Ativo_Ordem", ""),
            ordem.get("Subclasse_Ativo_Ordem", ""),
            ordem.get("Tipo_Emissor_Ordem", ""),
            ordem.get("Publico_Alvo_Ordem", ""),
        ])
    )


def texto_agregacao(row: pd.Series) -> str:
    partes = []

    for col in ["Agregação", "Agregacao", "Conjunto", "Descrição", "Resolução"]:
        if col in row.index:
            partes.append(str(row.get(col, "")))

    return normalizar_texto(" ".join(partes))


def token_match_agregacao(agregacao: str, termo: str) -> bool:
    """
    Match de agregação com segurança.

    Precisa cobrir casos do Everysk:
    - Agregação = 05NF
    - Agregação = BRFE:BR05NFCTF043
    - Emissor do ativo = 05NF

    Mantém bloqueio para termos muito curtos, mas permite código de 4 caracteres
    dentro de ISIN/agregação do Everysk.
    """
    a = normalizar_texto(agregacao)
    t = normalizar_texto(termo)

    if not a or not t:
        return False

    if len(t) < 3:
        return False

    tokens = re.split(r"[^a-z0-9]+", a)
    a_limpo = re.sub(r"[^a-z0-9]+", "", a)
    t_limpo = re.sub(r"[^a-z0-9]+", "", t)

    if t in tokens or a == t or a.startswith(t + " ") or a.endswith(" " + t):
        return True

    # Ex.: t=05nf dentro de a=brfebr05nfctf043
    if len(t_limpo) >= 4 and t_limpo in a_limpo:
        return True

    return False


def regra_tem_termo(texto_regra: str, termos: list[str]) -> bool:
    texto_regra_n = normalizar_texto(texto_regra)
    return any(normalizar_texto(t) in texto_regra_n for t in termos)


def regra_eh_np(texto_regra: str) -> bool:
    texto = normalizar_texto(texto_regra)

    padroes = [
        "nao padronizado",
        "nao padronizados",
        "nao-padronizado",
        "nao-padronizados",
        "não padronizado",
        "não padronizados",
        "não-padronizado",
        "não-padronizados",
        "direitos creditorios nao padronizados",
        "direitos creditórios não padronizados",
        "fidc np",
        "fidc-np",
        "non standard",
        "non-standard",
    ]

    return any(normalizar_texto(p) in texto for p in padroes)


def regra_eh_profissional(texto_regra: str) -> bool:
    texto = normalizar_texto(texto_regra)

    padroes = [
        "investidor profissional",
        "investidores profissionais",
        "destinados exclusivamente a investidores profissionais",
        "professional investor",
        "professional investors",
    ]

    return any(normalizar_texto(p) in texto for p in padroes)


def regra_eh_liquidez_exclusiva(texto_regra: str) -> bool:
    texto = normalizar_texto(texto_regra)

    return (
        "ativos financeiros de liquidez" in texto
        and any(
            normalizar_texto(p) in texto
            for p in [
                "cotas de classes de fundos",
                "cotas de fundos",
                "fundos de investimento",
            ]
        )
    )


def regra_pode_ser_impactada(row: pd.Series, ordem: dict) -> tuple[bool, str, str]:
    """
    Match revisado v25.

    Princípios:
    - Regra com agregação útil só impacta quando a agregação bate no ativo/emissor/ISIN.
    - Regra de agregação com "No Result" não vira FIDC genérico.
    - Regra de mesmo devedor/coobrigação em direitos creditórios não é regra de cota de FIDC.
    - FIDC genérico só entra em regra que fala de cotas/FIDC investido.
    """

    resolucao = normalizar_texto(row.get("Resolução", ""))
    descricao = normalizar_texto(row.get("Descrição", ""))
    conjunto = normalizar_texto(row.get("Conjunto", ""))
    grupo = normalizar_texto(row.get("Grupo_Regra_Enquadramento", ""))
    agregacao_raw = row.get("Agregação", row.get("Agregacao", ""))
    agregacao = normalizar_texto(agregacao_raw)

    texto_regra = f"{resolucao} {descricao} {conjunto} {grupo} {agregacao}"

    ativo = normalizar_texto(ordem.get("Ativo_Ordem", ""))
    emissor = normalizar_texto(ordem.get("Emissor_Ordem", ""))
    tipo_emissor = normalizar_texto(ordem.get("Tipo_Emissor_Ordem", ""))
    tipo = normalizar_texto(ordem.get("Tipo_Instrumento_Ordem", ""))
    subtipo = normalizar_texto(ordem.get("Subtipo_Instrumento_Ordem", ""))
    classe = normalizar_texto(ordem.get("Classe_Ativo_Ordem", ""))
    subclasse = normalizar_texto(ordem.get("Subclasse_Ativo_Ordem", ""))
    publico = normalizar_texto(ordem.get("Publico_Alvo_Ordem", ""))
    isin_ordem = normalizar_texto(ordem.get("ISIN_Ordem", ""))
    codigo_isin_ordem = normalizar_texto(ordem.get("Codigo_ISIN_Ordem", ""))
    tipo_cota = normalizar_texto(ordem.get("Tipo_Cota_Identificado", ""))

    texto_o = texto_ordem(ordem)

    ativo_debenture = "debenture" in texto_o or "debentures" in texto_o
    ativo_corporate_bond = "corporate bond" in texto_o
    ativo_rf_privada = (
        "private fixed income" in texto_o
        or "credito privado" in texto_o
        or "crédito privado" in texto_o
        or ativo_debenture
        or ativo_corporate_bond
    )
    ativo_cia_aberta = (
        "cia aberta" in tipo_emissor
        or "companhia aberta" in tipo_emissor
        or "public company" in tipo_emissor
    )
    ativo_cia_fechada = (
        "cia fechada" in tipo_emissor
        or "companhia fechada" in tipo_emissor
        or "private company" in tipo_emissor
    )
    ativo_fundo = "fund" in tipo or "fundo" in texto_o or "fidc" in texto_o or "fii" in texto_o or "fip" in texto_o
    ativo_fidc = "fidc" in texto_o
    ativo_fii = "fii" in texto_o or "fundo imobiliario" in texto_o or "fundo imobiliário" in texto_o
    ativo_fip = "fip" in texto_o or "participacoes" in texto_o or "participações" in texto_o
    ativo_acao = any(x in texto_o for x in ["equity", "stock", "acao", "acoes", "ações", "renda variavel", "renda variável"])
    ativo_infra = any(x in texto_o for x in ["infraestrutura", "infra", "12.431", "12431"])
    ativo_spe = any(x in texto_o for x in ["spe", "sociedade de proposito especifico", "sociedade de propósito específico"])
    ativo_exterior = any(x in texto_o for x in ["exterior", "offshore", "foreign", "brazilian bond", "global bond"])
    ativo_compromissada = "compromissada" in texto_o or "repo" in texto_o
    ativo_divida_publica = any(x in texto_o for x in ["tesouro", "selic", "ntn", "lft", "ltn", "divida publica", "dívida pública"])
    ativo_conversivel = any(x in texto_o for x in ["conversivel", "conversível", "permutavel", "permutável", "participacao nos lucros", "participação nos lucros"])
    ativo_investidor_profissional = any(x in texto_o for x in ["inv. profiss", "investidor profissional", "investidores profissionais", "professional"])
    ativo_investidor_qualificado = any(x in texto_o for x in ["inv. qualif", "investidor qualificado", "investidores qualificados", "qualified"])
    ativo_fidc_np = any(x in texto_o for x in ["nao padronizado", "não padronizado", "nao-padronizado", "não-padronizado", "fidc-np", "fidc np"])
    ativo_liquidez = any(
        x in texto_o
        for x in [
            "liquidez",
            "cash",
            "currency",
            "tesouro",
            "selic",
            "lft",
            "ltn",
            "ntn",
            "firf",
            "other fixed income",
            "ativos financeiros de liquidez",
        ]
    ) and not ativo_fidc

    # ------------------------------------------------------------------
    # 0) Regras de concentração por consultoria.
    # ------------------------------------------------------------------
    if regra_eh_consultoria(row):
        consultoria_ordem = normalizar_texto(ordem.get("Consultoria_Ordem", ""))
        consultoria_da_regra_raw = consultoria_regra(row)
        consultoria_da_regra = normalizar_texto(consultoria_da_regra_raw)

        if not consultoria_da_regra:
            return False, "", ""

        if consultoria_ordem and consultoria_ordem == consultoria_da_regra:
            return True, "Match por consultoria", "Alta"

        return False, "", ""

    # ------------------------------------------------------------------
    # 1) Regras com Agregação específica.
    # ------------------------------------------------------------------
    if agregacao_util(agregacao_raw):
        candidatos_match = [ativo, emissor, isin_ordem, codigo_isin_ordem]

        for candidato in candidatos_match:
            if candidato and token_match_agregacao(agregacao, candidato):
                return True, "Match direto na agregacao", "Alta"

        return False, "", ""

    # Se é tabela de agregação e veio No Result/sem agregação, não transformar em genérico.
    if regra_eh_agregacao(row):
        return False, "", ""

    # ------------------------------------------------------------------
    # 2) Bloqueios objetivos.
    # ------------------------------------------------------------------
    if regra_eh_profissional(texto_regra) and not ativo_investidor_profissional:
        return False, "Regra de investidores profissionais ignorada: ativo não é profissional", "Alta"

    if regra_eh_np(texto_regra) and not ativo_fidc_np:
        return False, "Regra de FIDC-NP ignorada: ativo não é não padronizado", "Alta"

    if regra_eh_liquidez_exclusiva(texto_regra) and not ativo_liquidez:
        return False, "Regra de liquidez ignorada: ativo não é fundo de liquidez", "Alta"

    # Regras de mesmo devedor/coobrigação em direitos creditórios não são regra de cota de FIDC.
    if regra_eh_mesmo_devedor_ou_coobrigacao(texto_regra) and ativo_fidc:
        return False, "Regra de devedor/coobrigação ignorada: ordem é cota de FIDC, não direito creditório direto", "Alta"

    # Regra de direitos creditórios sem menção a cotas/FIDC investido não deve capturar cota de FIDC.
    if regra_eh_fidc_generica_sem_cotas(texto_regra) and ativo_fidc:
        return False, "Regra de direitos creditórios diretos ignorada para cota de FIDC", "Alta"

    # ------------------------------------------------------------------
    # 3) Bloqueios por incompatibilidade clara de cadastro.
    # ------------------------------------------------------------------
    if regra_tem_termo(texto_regra, ["infraestrutura", "12.431", "12431"]) and not ativo_infra:
        return False, "", ""

    if regra_tem_termo(texto_regra, ["sociedade de proposito especifico", "sociedade de propósito específico", "spe"]) and not ativo_spe:
        return False, "", ""

    if regra_tem_termo(texto_regra, ["companhia fechada", "cia fechada"]) and not ativo_cia_fechada:
        return False, "", ""

    if regra_tem_termo(texto_regra, ["conversiveis", "conversíveis", "permutaveis", "permutáveis", "participacao nos lucros", "participação nos lucros"]) and not ativo_conversivel:
        return False, "", ""

    if regra_tem_termo(texto_regra, ["operacoes compromissadas", "operações compromissadas", "compromissadas"]) and not ativo_compromissada:
        return False, "", ""

    if regra_tem_termo(texto_regra, ["divida publica", "dívida pública", "titulos da divida publica", "títulos da dívida pública"]) and not ativo_divida_publica:
        return False, "", ""

    if regra_tem_termo(texto_regra, ["negociaveis no exterior", "negociáveis no exterior", "emitidos e negociaveis no exterior", "emitidos e negociáveis no exterior"]) and not ativo_exterior:
        return False, "", ""

    if regra_tem_termo(texto_regra, ["fip", "fundos de investimento em participacoes", "fundos de investimento em participações"]) and not ativo_fip:
        return False, "", ""

    if regra_tem_termo(texto_regra, ["fii", "ficfii", "fundo imobiliario", "fundo imobiliário"]) and not ativo_fii:
        return False, "", ""

    if regra_tem_termo(texto_regra, ["acoes - mercado de acesso", "ações - mercado de acesso"]) and not ativo_acao:
        return False, "", ""

    # ------------------------------------------------------------------
    # 4) Match por ativo/emissor no texto da regra.
    # ------------------------------------------------------------------
    if ativo and len(ativo) >= 4 and ativo in texto_regra:
        return True, "Match direto na regra pelo ativo", "Alta"

    if emissor and len(emissor) >= 3 and emissor in texto_regra:
        return True, "Match direto na regra pelo emissor", "Alta"

    # ------------------------------------------------------------------
    # 5) Regras genéricas compatíveis.
    # ------------------------------------------------------------------
    if ativo_cia_aberta and regra_tem_termo(texto_regra, ["ativos emitidos por companhia aberta", "companhia aberta"]):
        return True, "Regra compativel com Tipo Emissor = Cia Aberta", "Alta"

    if ativo_debenture and regra_tem_termo(texto_regra, ["debenture", "debênture", "debentures", "debêntures"]):
        return True, "Regra generica de debenture compativel com cadastro", "Media"

    # FIDC/cota de FIDC: só entra quando a regra fala de cotas/FIDC investido.
    if (
        ativo_fidc
        and regra_eh_cota_fidc_investido(texto_regra)
        and not regra_eh_np(texto_regra)
        and not regra_eh_profissional(texto_regra)
        and not regra_eh_liquidez_exclusiva(texto_regra)
    ):
        return True, "Regra de cotas/FIDC investido compatível com cadastro", "Media"

    if ativo_rf_privada and regra_tem_termo(texto_regra, ["credito privado", "crédito privado", "renda fixa privada"]):
        return True, "Regra ampla de credito privado compativel com cadastro", "Media"

    if (
        ativo_fundo
        and regra_tem_termo(texto_regra, ["cotas de fundos", "cotas de fundo", "fundos de investimento"])
        and not ativo_fidc
        and not regra_eh_liquidez_exclusiva(texto_regra)
        and not regra_eh_profissional(texto_regra)
        and not regra_eh_np(texto_regra)
    ):
        return True, "Regra de cotas de fundos compativel com cadastro", "Media"

    if ativo_acao and regra_tem_termo(texto_regra, ["renda variavel", "renda variável", "acoes", "ações", "bdr", "etf de acoes", "etf de ações"]):
        return True, "Regra especifica de renda variavel / acoes", "Alta"

    return False, "", ""



def calcular_exposicao_atual_por_emissor(ativos_fundo: pd.DataFrame, emissor_ordem: str) -> tuple[float, float, int]:
    """
    Soma a exposição financeira atual do emissor.

    v25:
    - A base oficial já remove duplicidade exata e preserva séries/valores distintos.
    - Portanto aqui deve SOMAR as linhas do emissor, não pegar menor valor por ativo.
    """
    if ativos_fundo.empty:
        return 0.0, 0.0, 0

    emissor_n = normalizar_texto(emissor_ordem)

    if not emissor_n:
        return 0.0, 0.0, 0

    col_emissor = encontrar_coluna(ativos_fundo, ["Emissor"])
    col_valor = "valor_financeiro_num" if "valor_financeiro_num" in ativos_fundo.columns else encontrar_coluna(ativos_fundo, ["Valor $", "Valor"])

    if not col_emissor or not col_valor:
        return 0.0, 0.0, 0

    base = ativos_fundo.copy()
    base = base[base[col_emissor].astype(str).map(normalizar_texto) == emissor_n].copy()

    if base.empty:
        return 0.0, 0.0, 0

    if col_valor != "valor_financeiro_num":
        base["_valor_tmp"] = base[col_valor].map(parse_numero)
        col_valor_calc = "_valor_tmp"
    else:
        col_valor_calc = col_valor

    nums = pd.to_numeric(base[col_valor_calc], errors="coerce").dropna()
    nums = nums[nums > 0]

    valor_emissor = nums.sum() if not nums.empty else 0.0

    return float(valor_emissor), 0.0, len(base)



def calcular_exposicao_atual_por_ativo(ativos_fundo: pd.DataFrame, ativo_ordem: str, emissor_ordem: str = "") -> tuple[float, int]:
    """
    Calcula exposição do ativo preservando séries distintas.

    Se houver emissor informado, usa Ativo + Emissor.
    A base oficial já remove duplicidade exata.
    """
    if ativos_fundo.empty:
        return 0.0, 0

    ativo_n = normalizar_texto(ativo_ordem)
    emissor_n = normalizar_texto(emissor_ordem)

    if not ativo_n:
        return 0.0, 0

    col_ativo = encontrar_coluna(ativos_fundo, ["Ativo"])
    col_emissor = encontrar_coluna(ativos_fundo, ["Emissor"])
    col_valor = "valor_financeiro_num" if "valor_financeiro_num" in ativos_fundo.columns else encontrar_coluna(ativos_fundo, ["Valor $", "Valor"])

    if not col_ativo or not col_valor:
        return 0.0, 0

    base = ativos_fundo.copy()
    base = base[base[col_ativo].astype(str).map(normalizar_texto) == ativo_n].copy()

    if emissor_n and col_emissor:
        base = base[base[col_emissor].astype(str).map(normalizar_texto) == emissor_n].copy()

    if base.empty:
        return 0.0, 0

    if col_valor != "valor_financeiro_num":
        base["_valor_tmp"] = base[col_valor].map(parse_numero)
        col_valor_calc = "_valor_tmp"
    else:
        col_valor_calc = col_valor

    nums = pd.to_numeric(base[col_valor_calc], errors="coerce").dropna()
    nums = nums[nums > 0]

    valor_ativo = nums.sum() if not nums.empty else 0.0

    return float(valor_ativo), len(base)



def detectar_tipo_calculo(row: pd.Series, motivo: str) -> str:
    """
    Define a metodologia de pós-trade.

    Regra importante:
    - Regras de agregação do Everysk, como:
      "Concentração por tese", "Concentração individual em cotas mezanino"
      e "Concentração por Consultoria", já trazem o Valor consolidado correto
      na própria linha da regra.
    - Portanto, para essas regras, o pós-trade deve ser:
      Valor atual da regra Everysk + ordem / PL constante.
    - Não recalcular por ativo/emissor quando a agregação já tem Valor no Everysk,
      porque isso perde outras posições da mesma tese/consultoria.
    """
    motivo_n = normalizar_texto(motivo)

    if regra_eh_consultoria(row):
        return "CONSULTORIA"

    agregacao = row.get("Agregação", row.get("Agregacao", ""))
    if valor_textual_util(agregacao):
        return "AGREGACAO_EVERYSK"

    if "match direto na regra pelo emissor" in motivo_n:
        return "EMISSOR"

    if "match direto na regra pelo ativo" in motivo_n:
        return "ATIVO"

    if "agregacao pelo emissor" in motivo_n:
        return "AGREGACAO_EVERYSK"

    if "agregacao pelo ativo" in motivo_n:
        return "AGREGACAO_EVERYSK"

    return "REGRA"

def calcular_valor_pos_trade(
    row: pd.Series,
    ordem: dict,
    ativos_fundo: pd.DataFrame,
    pl_estimado: float,
    motivo: str,
) -> dict:
    """
    Calcula pós-trade com base mais realista quando possível.

    Prioridade:
    1. Regra por emissor: soma exposição atual do emissor na carteira + ordem / PL pós-trade.
    2. Regra por ativo: soma exposição atual do ativo + ordem / PL pós-trade.
    3. Fallback: Valor atual da regra + delta ordem / PL.
    """
    valor_atual_regra = row.get("valor_atual_num", None)
    valor_ordem_ajustado = ordem.get("Valor_Ordem_Ajustado", 0.0)

    pl_pos_trade = pl_estimado

    tipo_calculo = detectar_tipo_calculo(row, motivo)

    valor_base_fin = None
    qtd_linhas_base = 0
    valor_atual_pct_calculado = None
    valor_pos_pct = None
    delta_pp = None
    metodologia = ""

    if tipo_calculo == "CONSULTORIA":
        consultoria = consultoria_regra(row) or ordem.get("Consultoria_Ordem", "")

        valor_base_fin, _, qtd_linhas_base = calcular_exposicao_atual_por_consultoria(
            ativos_fundo,
            consultoria,
        )

        # Para consultoria usamos o Valor atual da própria regra Everysk,
        # pois ele já consolida as exposições diretas/indiretas da agregação.
        delta_pp = valor_ordem_ajustado / pl_estimado * 100 if pl_estimado else None

        if valor_atual_regra is not None and delta_pp is not None:
            valor_atual_pct_calculado = valor_atual_regra
            valor_pos_pct = valor_atual_regra + delta_pp

        metodologia = "Por consultoria: Valor atual da regra Everysk + ordem / PL constante"

    elif tipo_calculo == "AGREGACAO_EVERYSK":
        # Para regras de agregação, usa o Valor da própria regra Everysk.
        # Ex.: Tese 05NF = 9,77%; Mezanino BR05NF = 4,55%.
        delta_pp = valor_ordem_ajustado / pl_estimado * 100 if pl_estimado else None

        if valor_atual_regra is not None and delta_pp is not None:
            valor_atual_pct_calculado = valor_atual_regra
            valor_pos_pct = valor_atual_regra + delta_pp

        metodologia = "Por agregação Everysk: Valor atual da regra + ordem / PL constante"

    elif tipo_calculo == "EMISSOR":
        valor_base_fin, _, qtd_linhas_base = calcular_exposicao_atual_por_emissor(
            ativos_fundo,
            ordem.get("Emissor_Ordem", ""),
        )

        valor_pos_fin = valor_base_fin + valor_ordem_ajustado

        if pl_estimado:
            valor_atual_pct_calculado = valor_base_fin / pl_estimado * 100

        if pl_pos_trade:
            valor_pos_pct = valor_pos_fin / pl_pos_trade * 100

        if valor_atual_pct_calculado is not None and valor_pos_pct is not None:
            delta_pp = valor_pos_pct - valor_atual_pct_calculado

        metodologia = "Por emissor: (exposição atual do emissor + ordem) / PL pós-trade"

    elif tipo_calculo == "ATIVO":
        valor_base_fin, qtd_linhas_base = calcular_exposicao_atual_por_ativo(
            ativos_fundo,
            ordem.get("Ativo_Ordem", ""),
            ordem.get("Emissor_Ordem", ""),
        )

        valor_pos_fin = valor_base_fin + valor_ordem_ajustado

        if pl_estimado:
            valor_atual_pct_calculado = valor_base_fin / pl_estimado * 100

        if pl_pos_trade:
            valor_pos_pct = valor_pos_fin / pl_pos_trade * 100

        if valor_atual_pct_calculado is not None and valor_pos_pct is not None:
            delta_pp = valor_pos_pct - valor_atual_pct_calculado

        metodologia = "Por ativo: (exposição atual do ativo + ordem) / PL pós-trade"

    else:
        delta_pp = valor_ordem_ajustado / pl_estimado * 100 if pl_estimado else None

        if valor_atual_regra is not None and delta_pp is not None:
            valor_pos_pct = valor_atual_regra + delta_pp

        metodologia = "Fallback: Valor atual da regra + ordem / PL"

    return {
        "Tipo_Calculo_Pos_Trade": tipo_calculo,
        "Metodologia_Calculo": metodologia,
        "PL_Pos_Trade_Estimado": pl_pos_trade,
        "Valor_Base_Financeiro_Calculado": valor_base_fin,
        "Qtd_Linhas_Base_Calculo": qtd_linhas_base,
        "Valor_Atual_Calculado_pct": valor_atual_pct_calculado,
        "Delta_Estimado_pp": delta_pp,
        "Valor_Pos_Trade_Estimado": valor_pos_pct,
    }



def simular_regras(regras_fundo: pd.DataFrame, ativos_fundo: pd.DataFrame, ordem: dict, pl_estimado: float) -> pd.DataFrame:
    linhas = []

    impacto_pct = 0.0

    if pl_estimado:
        impacto_pct = ordem["Valor_Ordem_Ajustado"] / pl_estimado * 100

    for _, row in regras_fundo.iterrows():
        impacta, motivo, confianca = regra_pode_ser_impactada(row, ordem)

        if not impacta:
            continue

        valor_atual = row.get("valor_atual_num", None)
        limite = row.get("limite_num", None)
        criterio = row.get("Critério", "")

        calc = calcular_valor_pos_trade(
            row=row,
            ordem=ordem,
            ativos_fundo=ativos_fundo,
            pl_estimado=pl_estimado,
            motivo=motivo,
        )

        valor_pos = calc.get("Valor_Pos_Trade_Estimado")
        delta_estimado_pp = calc.get("Delta_Estimado_pp")

        status_pos = classificar_status_pos_trade(criterio, limite, valor_pos)
        acao = recomendar_acao(status_pos)

        linha = row.to_dict()
        linha.update({
            "Impacta_Pre_Trade": "Sim",
            "Motivo_Impacto": motivo,
            "Confianca_Match": confianca,
            "Operacao_Ordem": ordem["Operacao_Ordem"],
            "Ativo_Ordem": ordem["Ativo_Ordem"],
            "Emissor_Ordem": ordem["Emissor_Ordem"],
            "Tipo_Instrumento_Ordem": ordem["Tipo_Instrumento_Ordem"],
            "Subtipo_Instrumento_Ordem": ordem["Subtipo_Instrumento_Ordem"],
            "Classe_Ativo_Ordem": ordem["Classe_Ativo_Ordem"],
            "Subclasse_Ativo_Ordem": ordem["Subclasse_Ativo_Ordem"],
            "Tipo_Emissor_Ordem": ordem["Tipo_Emissor_Ordem"],
            "Publico_Alvo_Ordem": ordem["Publico_Alvo_Ordem"],
            "Consultoria_Ordem": ordem.get("Consultoria_Ordem", ""),
            "ISIN_Ordem": ordem.get("ISIN_Ordem", ""),
            "Codigo_ISIN_Ordem": ordem.get("Codigo_ISIN_Ordem", ""),
            "Nome_Cota_Identificada": ordem.get("Nome_Cota_Identificada", ""),
            "Tipo_Cota_Identificado": ordem.get("Tipo_Cota_Identificado", ""),
            "Status_Identificacao_ISIN": ordem.get("Status_Identificacao_ISIN", ""),
            "Origem_Identificacao_ISIN": ordem.get("Origem_Identificacao_ISIN", ""),
            "Motivo_Identificacao_ISIN": ordem.get("Motivo_Identificacao_ISIN", ""),
            "ISIN_Candidatos": ordem.get("ISIN_Candidatos", ""),
            "Consultoria_Regra": consultoria_regra(row) if regra_eh_consultoria(row) else "",
            "Valor_Ordem": ordem["Valor_Ordem"],
            "Valor_Ordem_Ajustado": ordem["Valor_Ordem_Ajustado"],
            "PL_Estimado": pl_estimado,
            "PL_Pos_Trade_Estimado": calc.get("PL_Pos_Trade_Estimado"),
            "Tipo_Calculo_Pos_Trade": calc.get("Tipo_Calculo_Pos_Trade"),
            "Metodologia_Calculo": calc.get("Metodologia_Calculo"),
            "Valor_Base_Financeiro_Calculado": calc.get("Valor_Base_Financeiro_Calculado"),
            "Qtd_Linhas_Base_Calculo": calc.get("Qtd_Linhas_Base_Calculo"),
            "Valor_Atual_Calculado_pct": calc.get("Valor_Atual_Calculado_pct"),
            "Delta_Estimado_pp": delta_estimado_pp,
            "Valor_Atual_Regra": valor_atual,
            "Valor_Pos_Trade_Estimado": valor_pos,
            "Limite_Num": limite,
            "Status_Pos_Trade": status_pos,
            "Acao_Recomendada": acao,
            "Prioridade_Status": prioridade_status(status_pos),
            "Observacao_Calculo": calc.get("Metodologia_Calculo"),
        })

        if limite is not None and valor_pos is not None:
            criterio_n = normalizar_texto(criterio)

            if "greaterorequal" in criterio_n or "maior" in criterio_n or ">=" in criterio_n:
                linha["Folga_Pos_Trade_pp"] = valor_pos - limite
                linha["Uso_Limite_Pos_Trade"] = valor_pos / limite if limite else None
                linha["Tipo_Folga_Limite"] = "Folga acima do mínimo"
            else:
                linha["Folga_Pos_Trade_pp"] = limite - valor_pos
                linha["Uso_Limite_Pos_Trade"] = valor_pos / limite if limite else None
                linha["Tipo_Folga_Limite"] = "Folga até o máximo"
        else:
            linha["Folga_Pos_Trade_pp"] = None
            linha["Uso_Limite_Pos_Trade"] = None
            linha["Tipo_Folga_Limite"] = ""

        linhas.append(linha)

    if not linhas:
        return pd.DataFrame()

    df = pd.DataFrame(linhas)

    ordenacao = [
        c for c in [
            "Prioridade_Status",
            "Tipo_Regra_Enquadramento",
            "Grupo_Regra_Enquadramento",
            "Resolução",
            "Descrição",
        ]
        if c in df.columns
    ]

    if ordenacao:
        df = df.sort_values(ordenacao)

    return df.reset_index(drop=True)


def decidir_pre_trade(simulacao: pd.DataFrame) -> str:
    if simulacao.empty:
        return "SEM MATCH"

    status = simulacao["Status_Pos_Trade"].astype(str)

    if status.str.contains("REPROVADO", case=False, na=False).any():
        return "REPROVADO"

    if status.str.contains("ALERTA|ATENÇÃO|NÃO NUMÉRICO|NÃO MAPEADO|CRITÉRIO NÃO MAPEADO", case=False, na=False).any():
        return "ALERTA"

    return "OK"


def montar_resumo_ordem(data_base: str, fundo: str, cnpj_fundo: str, ordem: dict, pl_estimado: float, simulacao: pd.DataFrame) -> pd.DataFrame:
    impacto_pct = ordem["Valor_Ordem_Ajustado"] / pl_estimado * 100 if pl_estimado else None
    decisao = decidir_pre_trade(simulacao)

    linhas = [
        {"Item": "Data_Base", "Valor": data_base},
        {"Item": "Fundo", "Valor": fundo},
        {"Item": "CNPJ_Fundo", "Valor": cnpj_fundo},
        {"Item": "Operacao_Ordem", "Valor": ordem["Operacao_Ordem"]},
        {"Item": "Ativo_Ordem", "Valor": ordem["Ativo_Ordem"]},
        {"Item": "ISIN_Ordem", "Valor": ordem.get("ISIN_Ordem", "")},
        {"Item": "Codigo_ISIN_Ordem", "Valor": ordem.get("Codigo_ISIN_Ordem", "")},
        {"Item": "Nome_Cota_Identificada", "Valor": ordem.get("Nome_Cota_Identificada", "")},
        {"Item": "Tipo_Cota_Identificado", "Valor": ordem.get("Tipo_Cota_Identificado", "")},
        {"Item": "Status_Identificacao_ISIN", "Valor": ordem.get("Status_Identificacao_ISIN", "")},
        {"Item": "Origem_Identificacao_ISIN", "Valor": ordem.get("Origem_Identificacao_ISIN", "")},
        {"Item": "Motivo_Identificacao_ISIN", "Valor": ordem.get("Motivo_Identificacao_ISIN", "")},
        {"Item": "Qtd_Candidatos_ISIN", "Valor": ordem.get("Qtd_Candidatos_ISIN", "")},
        {"Item": "ISIN_Candidatos", "Valor": ordem.get("ISIN_Candidatos", "")},
        {"Item": "Emissor_Ordem", "Valor": ordem["Emissor_Ordem"]},
        {"Item": "Tipo_Instrumento_Ordem", "Valor": ordem["Tipo_Instrumento_Ordem"]},
        {"Item": "Subtipo_Instrumento_Ordem", "Valor": ordem["Subtipo_Instrumento_Ordem"]},
        {"Item": "Classe_Ativo_Ordem", "Valor": ordem["Classe_Ativo_Ordem"]},
        {"Item": "Subclasse_Ativo_Ordem", "Valor": ordem["Subclasse_Ativo_Ordem"]},
        {"Item": "Tipo_Emissor_Ordem", "Valor": ordem["Tipo_Emissor_Ordem"]},
        {"Item": "Publico_Alvo_Ordem", "Valor": ordem["Publico_Alvo_Ordem"]},
        {"Item": "Consultoria_Ordem", "Valor": ordem.get("Consultoria_Ordem", "")},
        {"Item": "Valor_Ordem", "Valor": ordem["Valor_Ordem"]},
        {"Item": "Valor_Ordem_Ajustado", "Valor": ordem["Valor_Ordem_Ajustado"]},
        {"Item": "PL_Estimado", "Valor": pl_estimado},
        {"Item": "Impacto_Estimado_pp", "Valor": impacto_pct},
        {"Item": "Qtd_Regras_Impactadas", "Valor": len(simulacao)},
        {"Item": "Decisao_Pre_Trade", "Valor": decisao},
    ]

    if not simulacao.empty and "Status_Pos_Trade" in simulacao.columns:
        for status, qtd in simulacao["Status_Pos_Trade"].value_counts(dropna=False).items():
            linhas.append({"Item": f"Qtd_Status_{status}", "Valor": int(qtd)})

    return pd.DataFrame(linhas)


def gerar_excel_bytes(
    data_base: str,
    fundo: str,
    cnpj_fundo: str,
    ordem: dict,
    pl_estimado: float,
    simulacao: pd.DataFrame,
    regras_fundo: pd.DataFrame,
    ativos_fundo: pd.DataFrame,
) -> bytes:
    from io import BytesIO

    resumo_ordem = montar_resumo_ordem(data_base, fundo, cnpj_fundo, ordem, pl_estimado, simulacao)

    if simulacao.empty:
        resultado = pd.DataFrame([{
            "aviso": "Nenhuma regra impactada pela heurística atual.",
            "observacao": "Revise o cadastro do ativo ou amplie o mapeamento de regras.",
        }])
    else:
        resultado = simulacao.copy()

    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        regras_consultoria = resultado.copy()

        if not regras_consultoria.empty:
            if "Tipo_Calculo_Pos_Trade" in regras_consultoria.columns:
                regras_consultoria = regras_consultoria[
                    regras_consultoria["Tipo_Calculo_Pos_Trade"].astype(str).str.upper().eq("CONSULTORIA")
                ].copy()
            elif "Motivo_Impacto" in regras_consultoria.columns:
                regras_consultoria = regras_consultoria[
                    regras_consultoria["Motivo_Impacto"].astype(str).str.contains("consultoria", case=False, na=False)
                ].copy()

        cols_identificacao = [
            c for c in [
                "Ativo",
                "Emissor",
                "valor_financeiro_num",
                "valor_pct_num",
                "ISIN_Identificado",
                "Codigo_ISIN_Identificado",
                "Tipo_Cota_Identificado",
                "Status_Identificacao_ISIN",
                "Motivo_Identificacao_ISIN",
                "Qtd_Candidatos_ISIN",
                "ISIN_Candidatos",
                "Valor_Regra_Identificacao_pct",
                "Descricao_Regra_Identificacao",
                "Agregacao_Regra_Identificacao",
                "Eh_Provisao_PreTrade",
                "Status_Consolidacao_Ativo",
                "Qtd_Linhas_Mesmo_Ativo_Emissor",
                "Qtd_Valores_Distintos_Ativo_Emissor",
                "Qtd_Linhas_Origem",
            ]
            if c in ativos_fundo.columns
        ]
        identificacao_isin = ativos_fundo[cols_identificacao].copy() if cols_identificacao else pd.DataFrame()

        abas = {
            "Resumo_Ordem": resumo_ordem,
            "Resultado_Simulacao": resultado,
            "Regras_Consultoria": regras_consultoria,
            "Identificacao_ISIN": identificacao_isin,
            "Candidatos_DePara_ISIN": candidatos_depara_sel,
            "Ativo_Selecionado": pd.DataFrame([ordem]),
            "Ativos_Fundo": ativos_fundo,
            "Regras_Base": regras_fundo,
        }

        for nome, df in abas.items():
            df.to_excel(writer, sheet_name=nome[:31], index=False)

            ws = writer.sheets[nome[:31]]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            for idx, col in enumerate(df.columns, start=1):
                serie = df[col].astype(str).fillna("")
                max_len = max([len(str(col))] + serie.map(len).head(1000).tolist())
                largura = min(max(max_len + 2, 10), 70)
                col_letter = ws.cell(row=1, column=idx).column_letter
                ws.column_dimensions[col_letter].width = largura

            for cell in ws[1]:
                cell.font = cell.font.copy(bold=True)
                cell.alignment = cell.alignment.copy(horizontal="center", vertical="center", wrap_text=True)

    return output.getvalue()



# =============================================================================
# VISUALIZAÇÃO / FORMATAÇÃO
# =============================================================================

def formatar_numero_br(valor, casas=4):
    if valor is None or pd.isna(valor):
        return ""

    try:
        return f"{float(valor):,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(valor)



def formatar_valor_input_br(valor) -> str:
    try:
        return f"{float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return ""


def parse_valor_ordem_input(valor_texto) -> float:
    valor = parse_numero(valor_texto)

    if valor is None:
        return 0.0

    return float(valor)


def normalizar_codigo_tecnico(valor) -> str:
    if valor is None:
        return ""

    try:
        if pd.isna(valor):
            return ""
    except Exception:
        pass

    return re.sub(r"[^A-Z0-9]+", "", str(valor).upper().strip())


def extrair_isins_texto(valor) -> list[str]:
    texto = str(valor or "").upper()
    return re.findall(r"\bBR[A-Z0-9]{10}\b", texto)


def extrair_codigo_emissor_isin(isin: str) -> str:
    isin = normalizar_codigo_tecnico(isin)

    if len(isin) == 12 and isin.startswith("BR"):
        return isin[2:6]

    return ""


def classificar_tipo_cota_por_regra(row: pd.Series) -> str:
    texto = normalizar_texto(
        " ".join([
            str(row.get("Descrição", "")),
            str(row.get("Descricao", "")),
            str(row.get("Agregação", "")),
            str(row.get("Agregacao", "")),
            str(row.get("Conjunto", "")),
            str(row.get("Grupo_Regra_Enquadramento", "")),
        ])
    )

    if "mezanino" in texto or "mezz" in texto or " mez" in f" {texto} ":
        return "Mezanino"

    if "senior" in texto or "sênior" in texto or " sen" in f" {texto} ":
        return "Sênior"

    if "junior" in texto or "júnior" in texto or "subordinada" in texto or "subordinado" in texto:
        return "Subordinada/Júnior"

    return "Cota"


def montar_base_identificacao_isin_regras(regras_fundo: pd.DataFrame) -> pd.DataFrame:
    """
    Usa a própria saída do Everysk para identificar ISIN/série.

    O caso mais forte é a regra:
        Concentração individual em cotas mezanino
        Agregação = BRFE:BR0AWUCTF0B7

    A partir dela extraímos:
        ISIN = BR0AWUCTF0B7
        Código = 0AWU
        Tipo = Mezanino
        Valor atual da regra = 4,08%

    Esse valor ajuda a casar com a linha do ativo na carteira quando há várias séries
    do mesmo FIDC/código.
    """
    if regras_fundo.empty:
        return pd.DataFrame()

    linhas = []

    for _, row in regras_fundo.iterrows():
        partes = [
            str(row.get("Agregação", row.get("Agregacao", ""))),
            str(row.get("Descrição", row.get("Descricao", ""))),
            str(row.get("Conjunto", "")),
            str(row.get("Resolução", row.get("Resolucao", ""))),
        ]
        texto = " ".join(partes)

        isins = extrair_isins_texto(texto)

        if not isins:
            continue

        for isin in isins:
            codigo = extrair_codigo_emissor_isin(isin)

            if not codigo:
                continue

            linhas.append({
                "ISIN_Identificado": isin,
                "Codigo_ISIN_Identificado": codigo,
                "Tipo_Cota_Identificado": classificar_tipo_cota_por_regra(row),
                "Valor_Regra_Identificacao_pct": row.get("valor_atual_num", parse_numero(row.get("Valor", None))),
                "Limite_Regra_Identificacao_pct": row.get("limite_num", parse_numero(row.get("Limite", None))),
                "Descricao_Regra_Identificacao": row.get("Descrição", row.get("Descricao", "")),
                "Agregacao_Regra_Identificacao": row.get("Agregação", row.get("Agregacao", "")),
                "Criterio_Regra_Identificacao": row.get("Critério", row.get("Criterio", "")),
                "Resultado_Regra_Identificacao": row.get("Resultado", ""),
            })

    if not linhas:
        return pd.DataFrame()

    base = pd.DataFrame(linhas)
    base = base.drop_duplicates(
        subset=[
            "ISIN_Identificado",
            "Codigo_ISIN_Identificado",
            "Tipo_Cota_Identificado",
            "Valor_Regra_Identificacao_pct",
            "Descricao_Regra_Identificacao",
            "Agregacao_Regra_Identificacao",
        ],
        keep="first"
    ).reset_index(drop=True)

    return base


def valor_pct_ativo(row: pd.Series) -> float | None:
    for col in ["valor_pct_num", "exposicao_pct_num", "Valor %", "Valor_%", "Exposição", "Exposicao"]:
        if col in row.index:
            val = row.get(col)
            num = parse_numero(val)

            if num is not None:
                return float(num)

    return None


def escolher_candidato_isin(candidatos: pd.DataFrame, valor_pct: float | None) -> tuple[str, pd.DataFrame, str]:
    """
    Retorna:
        status, candidatos_filtrados, motivo

    Correção importante:
    - Antes, se existia apenas 1 ISIN nas regras para o código 05NF, o app marcava
      qualquer ativo 05NF como esse ISIN.
    - Isso é errado quando o FIDC tem várias séries. Ex. CONSIGA SEN5 5,22% não pode
      virar automaticamente BR05NFCTF043 se a regra individual de mezanino está em 4,55%.
    - Agora o match por regra só é aceito se código + Valor % baterem dentro da tolerância.
    """
    if candidatos.empty:
        return "Não identificado", candidatos, "Sem ISIN nas regras para o código/emissor do ativo"

    tolerancia_pp = 0.08

    if valor_pct is not None and "Valor_Regra_Identificacao_pct" in candidatos.columns:
        cand = candidatos.copy()
        cand["Dif_Valor_pct"] = cand["Valor_Regra_Identificacao_pct"].map(
            lambda x: abs(float(x) - float(valor_pct)) if x is not None and not pd.isna(x) else None
        )

        proximos = cand[cand["Dif_Valor_pct"].notna() & (cand["Dif_Valor_pct"] <= tolerancia_pp)].copy()

        if len(proximos) == 1:
            return "Identificado", proximos, "Match por código emissor do ISIN + Valor % da regra Everysk"

        if len(proximos) > 1:
            return "Ambíguo", proximos, "Mais de um ISIN próximo pelo Valor %"

        if len(cand) == 1:
            dif = cand["Dif_Valor_pct"].iloc[0]
            isin = cand["ISIN_Identificado"].iloc[0]
            valor_regra = cand["Valor_Regra_Identificacao_pct"].iloc[0]

            if dif is not None and not pd.isna(dif):
                return (
                    "Não identificado",
                    cand,
                    (
                        f"Código bate com {isin}, mas Valor % do ativo ({formatar_pct(valor_pct)}) "
                        f"difere da regra individual ({formatar_pct(valor_regra)}). "
                        "Provavelmente é outra série/cota do mesmo FIDC."
                    ),
                )

    if len(candidatos) == 1:
        return (
            "Ambíguo",
            candidatos,
            "Existe ISIN por código, mas sem Valor % suficiente para confirmar a série. Validar manualmente."
        )

    return "Ambíguo", candidatos, "Mais de um ISIN candidato para o código/emissor do ativo"
def resumir_candidatos_isin(candidatos: pd.DataFrame) -> str:
    if candidatos.empty:
        return ""

    partes = []

    for _, r in candidatos.iterrows():
        isin = str(r.get("ISIN_Identificado", "") or "")
        tipo = str(r.get("Tipo_Cota_Identificado", "") or "")
        valor = r.get("Valor_Regra_Identificacao_pct", None)

        if valor is not None and not pd.isna(valor):
            partes.append(f"{isin} ({tipo}; {formatar_pct(valor)})")
        else:
            partes.append(f"{isin} ({tipo})")

    return " | ".join(partes)


def enriquecer_ativos_com_identificacao_isin(ativos_fundo: pd.DataFrame, regras_fundo: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Adiciona no dataframe de ativos:
        ISIN_Identificado
        Codigo_ISIN_Identificado
        Tipo_Cota_Identificado
        Status_Identificacao_ISIN
        Motivo_Identificacao_ISIN
        Qtd_Candidatos_ISIN
        ISIN_Candidatos
        Label_Identificacao_ISIN

    Não altera o cálculo. É camada de interface/evidência.
    """
    base = ativos_fundo.copy()
    mapa = montar_base_identificacao_isin_regras(regras_fundo)

    col_emissor = encontrar_coluna(base, ["Emissor"])
    col_ativo = encontrar_coluna(base, ["Ativo"])

    colunas_novas = [
        "ISIN_Identificado",
        "Codigo_ISIN_Identificado",
        "Tipo_Cota_Identificado",
        "Status_Identificacao_ISIN",
        "Motivo_Identificacao_ISIN",
        "Qtd_Candidatos_ISIN",
        "ISIN_Candidatos",
        "Label_Identificacao_ISIN",
        "Valor_Regra_Identificacao_pct",
        "Descricao_Regra_Identificacao",
        "Agregacao_Regra_Identificacao",
    ]

    for col in colunas_novas:
        base[col] = ""

    if base.empty or mapa.empty or not col_emissor:
        base["Status_Identificacao_ISIN"] = "Não identificado"
        base["Motivo_Identificacao_ISIN"] = "Sem mapa de ISIN por regras ou sem coluna Emissor"
        return base, mapa

    registros = []

    for _, row in base.iterrows():
        row_dict = row.to_dict()

        emissor = normalizar_codigo_tecnico(row.get(col_emissor, ""))
        ativo = str(row.get(col_ativo, "")) if col_ativo else ""
        valor_pct = valor_pct_ativo(row)

        candidatos = mapa[
            mapa["Codigo_ISIN_Identificado"].astype(str).map(normalizar_codigo_tecnico).eq(emissor)
        ].copy()

        status, escolhidos, motivo = escolher_candidato_isin(candidatos, valor_pct)

        row_dict["Status_Identificacao_ISIN"] = status
        row_dict["Motivo_Identificacao_ISIN"] = motivo
        row_dict["Qtd_Candidatos_ISIN"] = len(candidatos)
        row_dict["ISIN_Candidatos"] = resumir_candidatos_isin(candidatos)

        if status == "Identificado" and not escolhidos.empty:
            escolhido = escolhidos.iloc[0]

            for col in [
                "ISIN_Identificado",
                "Codigo_ISIN_Identificado",
                "Tipo_Cota_Identificado",
                "Valor_Regra_Identificacao_pct",
                "Descricao_Regra_Identificacao",
                "Agregacao_Regra_Identificacao",
            ]:
                row_dict[col] = escolhido.get(col, "")

            row_dict["Label_Identificacao_ISIN"] = (
                f"{escolhido.get('Tipo_Cota_Identificado', '')} | "
                f"{escolhido.get('ISIN_Identificado', '')}"
            )

        elif status == "Ambíguo":
            row_dict["Label_Identificacao_ISIN"] = f"Ambíguo: {len(candidatos)} ISINs possíveis"

        else:
            row_dict["Label_Identificacao_ISIN"] = "Série/ISIN não identificado"

        registros.append(row_dict)

    return pd.DataFrame(registros), mapa


def montar_label_ativo_pre_trade(row: pd.Series, col_ativo: str, col_emissor: str | None) -> str:
    ativo = str(row.get(col_ativo, "") or "")
    emissor = str(row.get(col_emissor, "") or "") if col_emissor else ""
    valor = formatar_moeda(row.get("valor_financeiro_num", None))
    pct = formatar_pct(row.get("valor_pct_num", None))
    ident = str(row.get("Label_Identificacao_ISIN", "") or "")
    status = str(row.get("Status_Identificacao_ISIN", "") or "")
    status_cons = str(row.get("Status_Consolidacao_Ativo", "") or "")

    sufixo = f"{valor} | {pct}"

    if status_cons and "múltiplas" in status_cons:
        sufixo = f"{sufixo} | múltiplas séries"

    if ident and status == "Identificado":
        return f"{ident} | {ativo} | {emissor} | {sufixo}"

    if ident and status == "Ambíguo":
        return f"{ativo} | {emissor} | {ident} | {sufixo}"

    return f"{ativo} | {emissor} | {sufixo}"


def ativo_eh_provisao(row: pd.Series, col_ativo: str | None) -> bool:
    partes = []

    if col_ativo and col_ativo in row.index:
        partes.append(str(row.get(col_ativo, "") or ""))

    for col in [
        "Tipo Instrumento", "Tipo_Instrumento",
        "Subtipo Instrumento", "Subtipo_Instrumento",
        "Classe Ativo", "Classe_Ativo",
        "Subclasse Ativo", "Subclasse_Ativo",
    ]:
        if col in row.index:
            partes.append(str(row.get(col, "") or ""))

    texto = normalizar_texto(" ".join(partes))

    if not texto:
        return False

    return (
        texto.startswith("prov")
        or " prov:" in f" {texto}"
        or "provision" in texto
        or "provisao" in texto
        or "provisão" in texto
    )


def identificar_tipo_cota_por_nome(nome: str) -> str:
    nome_n = normalizar_texto(nome)

    if re.search(r"\bmez|mezanino|mezz", nome_n):
        return "Mezanino"

    if re.search(r"\bsen|senior|sênior", nome_n):
        return "Sênior"

    if re.search(r"\bsub|jun|junior|júnior|subordinad", nome_n):
        return "Subordinada/Júnior"

    return "Cota"


@st.cache_data(show_spinner=False)
def carregar_depara_cotas_isin() -> pd.DataFrame:
    caminho = next((p for p in ARQUIVOS_DEPARA_COTAS_ISIN if p.exists()), None)

    colunas_vazias = [
        "Nome_Cota_DePara",
        "ISIN_DePara",
        "CNPJ_Fundo_DePara",
        "Codigo_ISIN_DePara",
        "Tipo_Cota_DePara",
        "Label_DePara",
        "Arquivo_DePara_Cotas",
    ]

    if caminho is None:
        return pd.DataFrame(columns=colunas_vazias)

    try:
        bruto = pd.read_excel(caminho, dtype=str)
    except Exception:
        return pd.DataFrame(columns=colunas_vazias)

    if bruto.empty:
        return pd.DataFrame(columns=colunas_vazias)

    cols = list(bruto.columns)

    col_isin = next((c for c in cols if "isin" in normalizar_texto(c)), None)
    col_cnpj = next((c for c in cols if "cnpj" in normalizar_texto(c)), None)

    # Na sua planilha, normalmente a primeira coluna é COTA.
    col_cota = next(
        (
            c for c in cols
            if any(t in normalizar_texto(c) for t in ["cota", "nome", "fundo", "classe"])
            and c != col_isin
            and c != col_cnpj
        ),
        cols[0],
    )

    if not col_isin:
        return pd.DataFrame(columns=colunas_vazias)

    out = pd.DataFrame()
    out["Nome_Cota_DePara"] = bruto[col_cota].map(normalizar_texto)
    out["ISIN_DePara"] = bruto[col_isin].map(lambda x: extrair_isins_texto(str(x))[0] if extrair_isins_texto(str(x)) else "")
    out["CNPJ_Fundo_DePara"] = bruto[col_cnpj].map(limpar_cnpj) if col_cnpj else ""
    out["Codigo_ISIN_DePara"] = out["ISIN_DePara"].map(extrair_codigo_emissor_isin)
    out["Tipo_Cota_DePara"] = out["Nome_Cota_DePara"].map(identificar_tipo_cota_por_nome)
    out["Arquivo_DePara_Cotas"] = str(caminho)

    out = out[
        (out["Nome_Cota_DePara"].astype(str).str.strip() != "") &
        (out["ISIN_DePara"].astype(str).str.len() == 12)
    ].copy()

    out = out.drop_duplicates(
        subset=["Nome_Cota_DePara", "ISIN_DePara", "CNPJ_Fundo_DePara"],
        keep="first"
    ).reset_index(drop=True)

    out["Label_DePara"] = (
        out["Nome_Cota_DePara"].astype(str) + " | " +
        out["ISIN_DePara"].astype(str) + " | " +
        out["Tipo_Cota_DePara"].astype(str)
    )

    return out


def extrair_cnpj_de_ativo_everysk(valor) -> str:
    """
    Extrai CNPJ de nomes de ativos do Everysk.

    Ex.:
    - FIDC37284201000178 -> 37284201000178
    - 37.284.201/0001-78 -> 37284201000178

    Mantém vazio quando não houver CNPJ identificável.
    """
    if valor is None:
        return ""

    texto = str(valor)
    match = re.search(r"\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}", texto)

    if match:
        return limpar_cnpj(match.group(0))

    digitos = re.sub(r"\D", "", texto)

    if len(digitos) >= 14:
        return digitos[:14]

    return ""


def candidatos_depara_para_ativo(ativo_nome: str, emissor: str, depara_cotas: pd.DataFrame) -> pd.DataFrame:
    if depara_cotas.empty:
        return pd.DataFrame()

    cnpj_ativo = extrair_cnpj_de_ativo_everysk(ativo_nome)
    emissor_n = normalizar_codigo_tecnico(emissor)

    base = depara_cotas.copy()
    base["CNPJ_N"] = base["CNPJ_Fundo_DePara"].map(limpar_cnpj)
    base["Codigo_N"] = base["Codigo_ISIN_DePara"].map(normalizar_codigo_tecnico)

    if cnpj_ativo and emissor_n:
        cand = base[
            base["CNPJ_N"].eq(cnpj_ativo) &
            base["Codigo_N"].eq(emissor_n)
        ].copy()
    elif emissor_n:
        cand = base[base["Codigo_N"].eq(emissor_n)].copy()
    elif cnpj_ativo:
        cand = base[base["CNPJ_N"].eq(cnpj_ativo)].copy()
    else:
        cand = pd.DataFrame()

    if cand.empty:
        return cand

    ordem_tipo = {"Mezanino": 1, "Sênior": 2, "Subordinada/Júnior": 3, "Cota": 4}
    cand["ordem_tipo"] = cand["Tipo_Cota_DePara"].map(ordem_tipo).fillna(9)
    cand = cand.sort_values(["ordem_tipo", "Nome_Cota_DePara", "ISIN_DePara"]).drop(columns=["ordem_tipo"])

    return cand.reset_index(drop=True)


def aplicar_escolha_manual_isin(
    escolha_label: str,
    candidatos: pd.DataFrame,
    isin_auto: str,
    tipo_auto: str,
    status_auto: str,
    motivo_auto: str,
) -> dict:
    if escolha_label == "Manter identificação automática":
        return {
            "isin": isin_auto,
            "codigo": extrair_codigo_emissor_isin(isin_auto),
            "tipo": tipo_auto,
            "nome_cota": "",
            "status": status_auto,
            "motivo": motivo_auto,
            "origem": "REGRA_EVERYSK",
        }

    if escolha_label == "Sem seleção manual":
        return {
            "isin": isin_auto,
            "codigo": extrair_codigo_emissor_isin(isin_auto),
            "tipo": tipo_auto,
            "nome_cota": "",
            "status": status_auto,
            "motivo": motivo_auto,
            "origem": "SEM_SELECAO_MANUAL",
        }

    if candidatos.empty:
        return {
            "isin": isin_auto,
            "codigo": extrair_codigo_emissor_isin(isin_auto),
            "tipo": tipo_auto,
            "nome_cota": "",
            "status": status_auto,
            "motivo": motivo_auto,
            "origem": "SEM_DEPARA",
        }

    linha = candidatos[candidatos["Label_DePara"].eq(escolha_label)].copy()

    if linha.empty:
        return {
            "isin": isin_auto,
            "codigo": extrair_codigo_emissor_isin(isin_auto),
            "tipo": tipo_auto,
            "nome_cota": "",
            "status": status_auto,
            "motivo": motivo_auto,
            "origem": "SELECAO_INVALIDA",
        }

    r = linha.iloc[0]

    return {
        "isin": str(r.get("ISIN_DePara", "") or ""),
        "codigo": str(r.get("Codigo_ISIN_DePara", "") or ""),
        "tipo": str(r.get("Tipo_Cota_DePara", "") or ""),
        "nome_cota": str(r.get("Nome_Cota_DePara", "") or ""),
        "status": "Selecionado manualmente",
        "motivo": "Selecionado manualmente no de-para Cotas x ISIN",
        "origem": "DEPARA_COTAS_ISIN",
    }


def preparar_visao_simulacao(simulacao: pd.DataFrame) -> pd.DataFrame:
    if simulacao.empty:
        return simulacao

    df = simulacao.copy()

    # Cria colunas formatadas para evitar notação científica e melhorar leitura.
    if "Limite_Num" in df.columns:
        df["Limite_Formatado"] = df["Limite_Num"].map(lambda x: formatar_pct(x))

    if "Valor_Atual_Regra" in df.columns:
        df["Valor_Atual_Regra_Formatado"] = df["Valor_Atual_Regra"].map(lambda x: formatar_pct(x))

    if "Valor_Atual_Calculado_pct" in df.columns:
        df["Valor_Atual_Calculado_Formatado"] = df["Valor_Atual_Calculado_pct"].map(lambda x: formatar_pct(x))

    if "Valor_Base_Financeiro_Calculado" in df.columns:
        df["Valor_Base_Financeiro_Formatado"] = df["Valor_Base_Financeiro_Calculado"].map(lambda x: formatar_moeda(x))

    if "Valor_Pos_Trade_Estimado" in df.columns:
        df["Valor_Pos_Trade_Formatado"] = df["Valor_Pos_Trade_Estimado"].map(lambda x: formatar_pct(x))

    if "Delta_Estimado_pp" in df.columns:
        df["Delta_Estimado_Formatado"] = df["Delta_Estimado_pp"].map(lambda x: formatar_pct(x))

    if "Folga_Pos_Trade_pp" in df.columns:
        df["Folga_Pos_Trade_Formatada"] = df["Folga_Pos_Trade_pp"].map(lambda x: formatar_pct(x))

    if "Uso_Limite_Pos_Trade" in df.columns:
        df["Uso_Limite_Pos_Trade_Formatado"] = df["Uso_Limite_Pos_Trade"].map(
            lambda x: formatar_pct(float(x) * 100) if x is not None and not pd.isna(x) else ""
        )

    colunas = [
        "Status_Pos_Trade",
        "Acao_Recomendada",
        "Tipo_Regra_Enquadramento",
        "Grupo_Regra_Enquadramento",
        "Resolução",
        "Descrição",
        "Critério",
        "Limite_Formatado",
        "Valor_Atual_Regra_Formatado",
        "Valor_Atual_Calculado_Formatado",
        "Valor_Base_Financeiro_Formatado",
        "Delta_Estimado_Formatado",
        "Valor_Pos_Trade_Formatado",
        "Folga_Pos_Trade_Formatada",
        "Uso_Limite_Pos_Trade_Formatado",
        "Tipo_Calculo_Pos_Trade",
        "Consultoria_Ordem",
        "ISIN_Ordem",
        "Nome_Cota_Identificada",
        "Tipo_Cota_Identificado",
        "Status_Identificacao_ISIN",
        "Origem_Identificacao_ISIN",
        "Consultoria_Regra",
        "Metodologia_Calculo",
        "Confianca_Match",
        "Motivo_Impacto",
    ]

    colunas_existentes = [c for c in colunas if c in df.columns]
    df = df[colunas_existentes].copy()

    renomear = {
        "Status_Pos_Trade": "Status",
        "Acao_Recomendada": "Acao",
        "Tipo_Regra_Enquadramento": "Tipo",
        "Grupo_Regra_Enquadramento": "Grupo",
        "Resolução": "Resolucao",
        "Descrição": "Descricao",
        "Critério": "Criterio",
        "Limite_Formatado": "Limite",
        "Valor_Atual_Regra_Formatado": "Valor Atual Regra",
        "Valor_Atual_Calculado_Formatado": "Valor Atual Calculado",
        "Valor_Base_Financeiro_Formatado": "Base Financeira Calc.",
        "Delta_Estimado_Formatado": "Delta Ordem",
        "Valor_Pos_Trade_Formatado": "Valor Pos-Trade",
        "Folga_Pos_Trade_Formatada": "Folga Pos-Trade",
        "Uso_Limite_Pos_Trade_Formatado": "Uso Limite",
        "Tipo_Calculo_Pos_Trade": "Tipo Calculo",
        "Consultoria_Ordem": "Consultoria Ativo",
        "ISIN_Ordem": "ISIN Ativo",
        "Nome_Cota_Identificada": "Nome Cota",
        "Tipo_Cota_Identificado": "Tipo Cota",
        "Status_Identificacao_ISIN": "Status ISIN",
        "Origem_Identificacao_ISIN": "Origem ISIN",
        "Consultoria_Regra": "Consultoria Regra",
        "Metodologia_Calculo": "Metodologia",
        "Confianca_Match": "Confianca",
        "Motivo_Impacto": "Motivo",
    }

    df = df.rename(columns=renomear)

    return df




def consolidar_ativos_dropdown(ativos_fundo: pd.DataFrame) -> pd.DataFrame:
    """
    Base oficial do dropdown.

    Usa exatamente a mesma lógica da consolidação segura:
    - não soma;
    - não usa MAX;
    - Ativo + Emissor fica uma única vez;
    - menor valor positivo é o valor oficial.
    """
    if ativos_fundo.empty:
        return ativos_fundo.copy()

    base = ativos_fundo.copy()

    col_ativo = encontrar_coluna(base, ["Ativo"])

    if not col_ativo:
        return base

    base = base[base[col_ativo].astype(str).str.strip().str.lower() != "total"].copy()

    if base.empty:
        return base

    # Garante que Data_Base/Fundo/CNPJ existam se vierem da base filtrada.
    # A função segura usará essas colunas se existirem.
    out = consolidar_posicoes_ativos_pre_trade(base)

    # Não derruba mais linhas distintas do mesmo Ativo+Emissor.
    # O Everysk pode trazer várias séries/cotas com mesmo CNPJ/código e valores diferentes.
    # Essas linhas precisam aparecer no dropdown para seleção correta.
    return out.reset_index(drop=True)



# =============================================================================
# STREAMLIT
# =============================================================================

st.set_page_config(
    page_title="Pré-Trade | Risco Artesanal",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

def aplicar_css():
    st.markdown(
        """
        <style>
            .stApp {
                background-color: #f4f7fb;
                color: #111827;
            }

            section[data-testid="stSidebar"] {
                background: linear-gradient(180deg, #06264a 0%, #031b35 100%);
                border-right: 1px solid rgba(255,255,255,0.08);
            }

            section[data-testid="stSidebar"] * {
                color: #ffffff !important;
            }

            section[data-testid="stSidebar"] input {
                background-color: rgba(255,255,255,0.10) !important;
                border: 1px solid rgba(255,255,255,0.20) !important;
                color: white !important;
            }

            section[data-testid="stSidebar"] button {
                background-color: rgba(255,255,255,0.10) !important;
                color: #ffffff !important;
                border: 1px solid rgba(255,255,255,0.25) !important;
                border-radius: 10px !important;
            }

            section[data-testid="stSidebar"] button:hover {
                background-color: rgba(255,255,255,0.18) !important;
                border-color: rgba(255,255,255,0.45) !important;
            }

            .main .block-container {
                padding-top: 1.4rem;
                padding-left: 2rem;
                padding-right: 2rem;
                max-width: 1500px;
            }

            h1, h2, h3 {
                color: #111827 !important;
                letter-spacing: -0.02em;
            }

            div[data-baseweb="select"] > div,
            div[data-baseweb="input"] > div,
            div[data-baseweb="textarea"] > div,
            .stNumberInput input {
                background-color: #ffffff !important;
                border: 1px solid #e5e7eb !important;
                border-radius: 10px !important;
                color: #111827 !important;
            }

            .stButton > button {
                border-radius: 12px !important;
                border: 0 !important;
                min-height: 42px;
                font-weight: 700 !important;
                background-color: #ef3b3f !important;
                color: #ffffff !important;
            }

            .stButton > button:hover {
                background-color: #d92d31 !important;
                color: #ffffff !important;
            }

            .stDownloadButton > button {
                border-radius: 12px !important;
                border: 0 !important;
                min-height: 42px;
                font-weight: 700 !important;
                background-color: #0b3a70 !important;
                color: #ffffff !important;
            }

            div[data-testid="stMetric"] {
                background: #ffffff;
                border: 1px solid #e5e7eb;
                padding: 16px 18px;
                border-radius: 18px;
                box-shadow: 0 8px 24px rgba(15, 23, 42, 0.04);
            }

            div[data-testid="stMetricLabel"] {
                color: #6b7280 !important;
                font-size: 0.82rem;
            }

            div[data-testid="stMetricValue"] {
                color: #111827 !important;
                font-weight: 800;
            }

            div[data-testid="stDataFrame"] {
                border-radius: 16px;
                overflow: hidden;
                border: 1px solid #e5e7eb;
                background-color: #ffffff;
            }

            details {
                background: #ffffff !important;
                border: 1px solid #e5e7eb !important;
                border-radius: 14px !important;
            }

            #MainMenu {visibility: hidden;}
            footer {visibility: hidden;}
        </style>
        """,
        unsafe_allow_html=True,
    )


def bloco_header():
    col_h1, col_h2 = st.columns([0.78, 0.22])

    with col_h1:
        st.markdown(
            """
            <div style="display:flex;align-items:center;gap:14px;margin-bottom:14px;">
                <div style="width:52px;height:52px;border-radius:16px;background:#eef4ff;border:1px solid #dbeafe;display:flex;align-items:center;justify-content:center;font-size:26px;">📊</div>
                <div>
                    <div style="font-size:34px;line-height:1.05;font-weight:850;color:#111827;letter-spacing:-0.035em;">Pré-Trade | Simulador com base Everysk</div>
                    <div style="margin-top:7px;color:#6b7280;font-size:14px;">Validação pré-trade usando regras e cadastro de ativos extraídos do Everysk. Versão: v25 regras e ativos revisados.</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_h2:
        st.markdown(
            """
            <div style="background:#ffffff;border:1px solid #e5e7eb;border-radius:999px;padding:8px 14px;display:flex;align-items:center;gap:10px;box-shadow:0 8px 24px rgba(15,23,42,0.04);margin-top:4px;">
                <div style="width:34px;height:34px;border-radius:999px;background:#eef4ff;color:#0b3a70;display:flex;align-items:center;justify-content:center;font-weight:800;">R</div>
                <div>
                    <div style="font-weight:800;color:#111827;font-size:13px;">Risco Artesanal</div>
                    <div style="color:#6b7280;font-size:12px;">Pré-Trade</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )


def sidebar_brand():
    st.sidebar.markdown(
        """
        <div style="padding:18px 4px 22px 4px;">
            <div style="width:42px;height:42px;border-radius:12px;background:rgba(255,255,255,0.10);border:1px solid rgba(255,255,255,0.18);display:flex;align-items:center;justify-content:center;font-size:22px;margin-bottom:12px;">📊</div>
            <div style="font-size:20px;font-weight:850;line-height:1.05;color:white;">Pré-Trade<br>Everysk</div>
            <div style="color:#b7c7dc;font-size:12px;margin-top:8px;font-weight:600;">Risco Artesanal</div>
            <div style="margin-top:10px;padding:6px 8px;border-radius:8px;background:rgba(255,255,255,0.10);font-size:11px;color:#dbeafe;">v25 regras e ativos revisados</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def card_info(titulo: str, valor: str, subtitulo: str = "", icone: str = "•"):
    html = f"""
    <div style="background:#ffffff;border:1px solid #e5e7eb;border-radius:18px;padding:18px 18px;box-shadow:0 8px 24px rgba(15,23,42,0.04);min-height:96px;">
        <div style="display:flex;justify-content:space-between;align-items:start;">
            <div>
                <div style="color:#6b7280;font-size:12px;font-weight:700;">{titulo}</div>
                <div style="color:#111827;font-size:24px;font-weight:850;margin-top:8px;">{valor}</div>
                <div style="color:#16a34a;font-size:12px;font-weight:700;margin-top:5px;">{subtitulo}</div>
            </div>
            <div style="width:34px;height:34px;border-radius:999px;background:#eef4ff;color:#0b3a70;display:flex;align-items:center;justify-content:center;font-weight:800;">{icone}</div>
        </div>
    </div>
    """
    st.markdown(html, unsafe_allow_html=True)


aplicar_css()
bloco_header()

with st.sidebar:
    sidebar_brand()
    st.markdown("### Configuração")

    caminho_banco = st.text_input(
        "Banco SQLite",
        value=str(BANCO),
    )

    if st.button("Atualizar base"):
        try:
            st.cache_data.clear()
        except Exception:
            pass
        st.rerun()

try:
    regras_raw, ativos_raw = carregar_tabelas(caminho_banco)
except Exception as erro:
    st.error(f"Erro ao carregar banco: {type(erro).__name__} - {erro}")
    st.stop()

regras = preparar_colunas_regras(regras_raw)

# Base bruta vinda do Everysk.
# ATENÇÃO:
# Não consolidar globalmente aqui.
# A consolidação global antiga usava MAX e podia transformar VAMO22 de 1.968.099,35 em 3.936.198,70.
# Agora a base só será consolidada DEPOIS do filtro de Data_Base/Fundo.
ativos = aplicar_consultoria_ativos(preparar_colunas_ativos(ativos_raw))

linhas_removidas_duplicidade = 0
linhas_antes_consolidacao = len(ativos)
linhas_depois_consolidacao = len(ativos)

if "Data_Base" not in regras.columns:
    st.error("Coluna Data_Base não encontrada na tabela de regras.")
    st.stop()

datas = sorted(regras["Data_Base"].dropna().astype(str).unique().tolist())

if not datas:
    st.error("Nenhuma Data_Base encontrada.")
    st.stop()

col_top1, col_top2, col_top3 = st.columns(3)

with col_top1:
    data_base = st.selectbox("Data-base", options=datas, index=len(datas) - 1)

fundos_df = (
    regras[regras["Data_Base"].astype(str) == str(data_base)]
    [[c for c in ["Fundo", "CNPJ_Fundo"] if c in regras.columns]]
    .drop_duplicates()
    .sort_values([c for c in ["Fundo", "CNPJ_Fundo"] if c in regras.columns])
    .reset_index(drop=True)
)

if fundos_df.empty:
    st.error("Nenhum fundo encontrado para a data-base selecionada.")
    st.stop()

fundos_df["label_fundo"] = fundos_df.apply(
    lambda r: f"{r.get('Fundo', '')} | {r.get('CNPJ_Fundo', '')}",
    axis=1
)

with col_top2:
    label_fundo = st.selectbox("Fundo", options=fundos_df["label_fundo"].tolist())

linha_fundo = fundos_df[fundos_df["label_fundo"] == label_fundo].iloc[0]
fundo = str(linha_fundo.get("Fundo", ""))
cnpj_fundo = str(linha_fundo.get("CNPJ_Fundo", ""))

regras_fundo = filtrar_por_fundo(regras, data_base, fundo, cnpj_fundo)

# Primeiro filtra somente a carteira da Data_Base/Fundo selecionados.
ativos_fundo_raw = filtrar_por_fundo(ativos, data_base, fundo, cnpj_fundo)

if ativos_fundo_raw.empty:
    st.warning("Nenhum ativo encontrado para esse fundo/data-base.")
    st.stop()

# PL vem da base bruta, pois nela existe a linha Total.
pl_estimado = calcular_pl_estimado(ativos_fundo_raw)

# Base oficial usada pelo app para dropdown e cálculos.
# Esta função NÃO soma: Ativo + Emissor -> menor valor positivo.
depara_cotas_isin = carregar_depara_cotas_isin()

ativos_fundo = aplicar_consultoria_ativos(consolidar_ativos_dropdown(ativos_fundo_raw))
ativos_fundo, mapa_identificacao_isin = enriquecer_ativos_com_identificacao_isin(ativos_fundo, regras_fundo)

linhas_antes_consolidacao = len(
    ativos_fundo_raw[
        ativos_fundo_raw[encontrar_coluna(ativos_fundo_raw, ["Ativo"])].astype(str).str.strip().str.lower() != "total"
    ]
) if encontrar_coluna(ativos_fundo_raw, ["Ativo"]) else len(ativos_fundo_raw)

linhas_depois_consolidacao = len(ativos_fundo)
linhas_removidas_duplicidade = max(linhas_antes_consolidacao - linhas_depois_consolidacao, 0)

with col_top3:
    st.metric("PL estimado", formatar_moeda(pl_estimado))

st.markdown("")
card1, card2, card3, card4 = st.columns(4)
with card1:
    card_info("Data-base", str(data_base), "Base carregada", "D")
with card2:
    card_info("Fundo", fundo.replace("_", " "), "Selecionado", "F")
with card3:
    card_info("PL estimado", formatar_moeda(pl_estimado), "Everysk", "↗")
with card4:
    card_info("Regras", str(len(regras_fundo)), "regras carregadas", "✓")


with st.expander("Diagnóstico anti-dobra da carteira"):
    st.write("Base bruta filtrada por Data_Base/Fundo")
    st.dataframe(ativos_fundo_raw, use_container_width=True, hide_index=True)

    st.write("Base oficial usada no dropdown e nos cálculos")
    st.dataframe(ativos_fundo, use_container_width=True, hide_index=True)

    st.write("Mapa de identificação ISIN extraído das regras do Everysk")
    if "mapa_identificacao_isin" in globals() and not mapa_identificacao_isin.empty:
        st.dataframe(mapa_identificacao_isin, use_container_width=True, hide_index=True)
    else:
        st.caption("Nenhum ISIN encontrado nas regras do fundo selecionado.")

    st.write("De-para Cotas x ISIN disponível")
    if "depara_cotas_isin" in globals() and not depara_cotas_isin.empty:
        st.caption(f"{len(depara_cotas_isin):,} linhas carregadas do de-para.")
        st.dataframe(depara_cotas_isin.head(1000), use_container_width=True, hide_index=True)
    else:
        st.caption("De-para não encontrado. Salve CotasVsISIN 2.xlsx na pasta config do projeto.")

    try:
        col_ativo_dbg = encontrar_coluna(ativos_fundo_raw, ["Ativo"])
        if col_ativo_dbg:
            bruto_vamo = ativos_fundo_raw[
                ativos_fundo_raw[col_ativo_dbg].astype(str).str.upper().eq("VAMO22")
            ].copy()
            oficial_vamo = ativos_fundo[
                ativos_fundo[col_ativo_dbg].astype(str).str.upper().eq("VAMO22")
            ].copy() if col_ativo_dbg in ativos_fundo.columns else pd.DataFrame()

            if not bruto_vamo.empty or not oficial_vamo.empty:
                st.write("Debug específico VAMO22 - bruto")
                st.dataframe(bruto_vamo, use_container_width=True, hide_index=True)

                st.write("Debug específico VAMO22 - oficial")
                st.dataframe(oficial_vamo, use_container_width=True, hide_index=True)
    except Exception as e:
        st.caption(f"Debug VAMO22 indisponível: {e}")

st.divider()

st.subheader("1. Selecione o ativo da ordem")

col_ativo = encontrar_coluna(ativos_fundo, ["Ativo"])

if not col_ativo:
    st.error("Coluna Ativo não encontrada na tabela everysk_ativos_consolidado.")
    st.stop()

ativos_opcoes = ativos_fundo.copy()

if ativos_opcoes.empty:
    st.error("A base só possui linha Total. Não há ativos selecionáveis.")
    st.stop()

# Recalcula coluna ativo depois da consolidação.
col_ativo = encontrar_coluna(ativos_opcoes, ["Ativo"])
col_emissor_dropdown = encontrar_coluna(ativos_opcoes, ["Emissor"])

ativos_opcoes["Eh_Provisao_PreTrade"] = ativos_opcoes.apply(
    lambda r: ativo_eh_provisao(r, col_ativo),
    axis=1
)

ativos_opcoes["label_ativo"] = ativos_opcoes.apply(
    lambda r: montar_label_ativo_pre_trade(r, col_ativo, col_emissor_dropdown),
    axis=1
)

# ID técnico estável para evitar o Streamlit manter seleção antiga quando o filtro muda.
ativos_opcoes = ativos_opcoes.reset_index(drop=False).rename(columns={"index": "_idx_original"})
ativos_opcoes["_row_id_selecao"] = ativos_opcoes.apply(
    lambda r: f"{int(r.name)}_{str(r.get(col_ativo, ''))}_{str(r.get(col_emissor_dropdown, '')) if col_emissor_dropdown else ''}_{str(r.get('valor_financeiro_num', ''))}",
    axis=1
)

# Se ainda houver labels duplicados, adiciona um ID técnico para diferenciar.
if ativos_opcoes["label_ativo"].duplicated().any():
    ativos_opcoes["label_ativo"] = ativos_opcoes.apply(
        lambda r: f"{r['label_ativo']} | id {r['_idx_original']}",
        axis=1
    )

mostrar_provisoes = st.checkbox(
    "Mostrar provisões/cash no seletor",
    value=False,
    help="Deixe desligado para evitar selecionar linhas PROV/Provision por engano."
)

base_para_filtro = ativos_opcoes.copy()

if not mostrar_provisoes:
    base_para_filtro = base_para_filtro[~base_para_filtro["Eh_Provisao_PreTrade"]].copy()

busca_ativo = st.text_input("Filtro de ativo", value="")

if busca_ativo:
    termo_busca = normalizar_texto(busca_ativo)
    base_busca = (
        base_para_filtro["label_ativo"].astype(str) + " " +
        base_para_filtro.get("ISIN_Identificado", "").astype(str) + " " +
        base_para_filtro.get("ISIN_Candidatos", "").astype(str) + " " +
        base_para_filtro.get("Tipo_Cota_Identificado", "").astype(str) + " " +
        base_para_filtro.get("Status_Identificacao_ISIN", "").astype(str)
    ).map(normalizar_texto)
    mask = base_busca.str.contains(termo_busca, na=False)
    ativos_filtrados = base_para_filtro[mask].copy()
else:
    ativos_filtrados = base_para_filtro.copy()

if ativos_filtrados.empty:
    st.warning("Nenhum ativo encontrado com esse filtro.")
    st.stop()

ativos_filtrados = ativos_filtrados.reset_index(drop=True)
labels_por_id = dict(zip(ativos_filtrados["_row_id_selecao"], ativos_filtrados["label_ativo"]))

key_ativo = (
    f"ativo_select_{data_base}_{cnpj_fundo}_"
    f"{normalizar_codigo_tecnico(busca_ativo)}_"
    f"{int(mostrar_provisoes)}_{len(ativos_filtrados)}"
)

row_id_ativo = st.selectbox(
    "Ativo do Everysk",
    options=ativos_filtrados["_row_id_selecao"].tolist(),
    format_func=lambda x: labels_por_id.get(x, str(x)),
    key=key_ativo,
)

ativo_sel = ativos_filtrados[ativos_filtrados["_row_id_selecao"] == row_id_ativo].iloc[0]

st.caption(f"Ativo selecionado: {labels_por_id.get(row_id_ativo, '')}")

def get_col_value(row, candidatos, default=""):
    col = encontrar_coluna(pd.DataFrame([row]), candidatos)
    if col and col in row.index:
        val = row.get(col, default)
        if pd.isna(val):
            return default
        return str(val)
    return default


ativo_nome = str(ativo_sel.get(col_ativo, ""))
emissor = get_col_value(ativo_sel, ["Emissor"])
tipo_instrumento = get_col_value(ativo_sel, ["Tipo Instrumento", "Tipo_Instrumento"])
subtipo_instrumento = get_col_value(ativo_sel, ["Subtipo Instrumento", "Subtipo_Instrumento"])
classe_ativo = get_col_value(ativo_sel, ["Classe Ativo", "Classe_Ativo"])
subclasse_ativo = get_col_value(ativo_sel, ["Subclasse Ativo", "Subclasse_Ativo"])
tipo_emissor = get_col_value(ativo_sel, ["Tipo Emissor", "Tipo_Emissor"])
publico_alvo = get_col_value(ativo_sel, ["Público Alvo", "Publico Alvo", "Publico_Alvo"])
consultoria_ativo = str(ativo_sel.get("Consultoria", "") or "")
isin_identificado = str(ativo_sel.get("ISIN_Identificado", "") or "")
codigo_isin_identificado = str(ativo_sel.get("Codigo_ISIN_Identificado", "") or "")
tipo_cota_identificado = str(ativo_sel.get("Tipo_Cota_Identificado", "") or "")
status_identificacao_isin = str(ativo_sel.get("Status_Identificacao_ISIN", "") or "")
motivo_identificacao_isin = str(ativo_sel.get("Motivo_Identificacao_ISIN", "") or "")
qtd_candidatos_isin = ativo_sel.get("Qtd_Candidatos_ISIN", "")
isin_candidatos = str(ativo_sel.get("ISIN_Candidatos", "") or "")
label_identificacao_isin = str(ativo_sel.get("Label_Identificacao_ISIN", "") or "")

st.subheader("2. Cadastro puxado do Everysk")

c1, c2, c3, c4 = st.columns(4)

c1.text_input("Ativo", value=ativo_nome, disabled=True)
c2.text_input("Emissor", value=emissor, disabled=True)
c3.text_input("Tipo Instrumento", value=tipo_instrumento, disabled=True)
c4.text_input("Subtipo Instrumento", value=subtipo_instrumento, disabled=True)

c5, c6, c7, c8 = st.columns(4)

c5.text_input("Classe Ativo", value=classe_ativo, disabled=True)
c6.text_input("Subclasse Ativo", value=subclasse_ativo, disabled=True)
c7.text_input("Tipo Emissor", value=tipo_emissor, disabled=True)
c8.text_input("Público Alvo", value=publico_alvo, disabled=True)

c9, c10, c11, c12 = st.columns(4)
c9.text_input("Consultoria", value=consultoria_ativo if consultoria_ativo else "Não mapeada", disabled=True)
c10.text_input("ISIN identificado", value=isin_identificado if isin_identificado else "Não identificado", disabled=True)
c11.text_input("Tipo cota", value=tipo_cota_identificado if tipo_cota_identificado else "-", disabled=True)
c12.text_input("Status ISIN", value=status_identificacao_isin if status_identificacao_isin else "Não identificado", disabled=True)

if status_identificacao_isin == "Ambíguo" and isin_candidatos:
    st.warning("Existe mais de um ISIN possível pela regra do Everysk. Valide a série/cota antes de operar.")
    st.caption(isin_candidatos)
elif status_identificacao_isin == "Identificado":
    st.success(f"ISIN identificado pela própria regra Everysk: {isin_identificado}")
elif motivo_identificacao_isin:
    st.info(motivo_identificacao_isin)

candidatos_depara_sel = candidatos_depara_para_ativo(ativo_nome, emissor, depara_cotas_isin)

st.markdown("#### Identificação da série/cota para a ordem")

if candidatos_depara_sel.empty:
    st.caption("Nenhum candidato encontrado no de-para Cotas x ISIN para este CNPJ/código.")
    escolha_serie_label = "Manter identificação automática" if isin_identificado else "Sem seleção manual"
else:
    opcoes_serie = []

    if status_identificacao_isin == "Identificado" and isin_identificado:
        opcoes_serie.append("Manter identificação automática")
    else:
        opcoes_serie.append("Sem seleção manual")

    opcoes_serie += candidatos_depara_sel["Label_DePara"].tolist()

    # Quando a regra automática identificou um ISIN, tenta deixar a mesma opção selecionada.
    index_default = 0
    if isin_identificado:
        labels_match = candidatos_depara_sel[
            candidatos_depara_sel["ISIN_DePara"].astype(str).eq(isin_identificado)
        ]["Label_DePara"].tolist()
        if labels_match and labels_match[0] in opcoes_serie:
            index_default = opcoes_serie.index(labels_match[0])

    escolha_serie_label = st.selectbox(
        "Série/ISIN da ordem",
        options=opcoes_serie,
        index=index_default,
        help=(
            "Use este campo quando o Everysk mostra apenas o FIDC/CNPJ/código, mas existem várias séries. "
            "Ex.: CONSIGA_FIDC_SEN5 deve ser selecionado aqui quando a posição for a série SEN 5."
        ),
    )

    with st.expander("Candidatos do de-para Cotas x ISIN para este ativo"):
        st.dataframe(candidatos_depara_sel, use_container_width=True, hide_index=True)

escolha_final_isin = aplicar_escolha_manual_isin(
    escolha_serie_label,
    candidatos_depara_sel,
    isin_identificado,
    tipo_cota_identificado,
    status_identificacao_isin,
    motivo_identificacao_isin,
)

isin_identificado = escolha_final_isin["isin"]
codigo_isin_identificado = escolha_final_isin["codigo"]
tipo_cota_identificado = escolha_final_isin["tipo"]
nome_cota_identificado = escolha_final_isin["nome_cota"]
status_identificacao_isin = escolha_final_isin["status"]
motivo_identificacao_isin = escolha_final_isin["motivo"]
origem_identificacao_isin = escolha_final_isin["origem"]

if status_identificacao_isin == "Selecionado manualmente":
    st.success(f"Série selecionada: {nome_cota_identificado} | {isin_identificado} | {tipo_cota_identificado}")

with st.expander("Ver linha completa do ativo selecionado"):
    st.dataframe(pd.DataFrame([ativo_sel]), use_container_width=True)

    try:
        col_ativo_raw = encontrar_coluna(ativos_raw, ["Ativo"])
        col_emissor_raw = encontrar_coluna(ativos_raw, ["Emissor"])
        if col_ativo_raw and col_emissor_raw:
            base_raw_sel = ativos_fundo_raw.copy()
            mask_raw = (
                (base_raw_sel[col_ativo_raw].astype(str).map(normalizar_texto) == normalizar_texto(ativo_nome)) &
                (base_raw_sel[col_emissor_raw].astype(str).map(normalizar_texto) == normalizar_texto(emissor))
            )

            raw_debug = base_raw_sel[mask_raw].copy()
            st.caption(f"Debug base bruta Everysk para o ativo selecionado: {len(raw_debug)} linha(s). O app usa a posição consolidada acima.")
            if not raw_debug.empty:
                st.dataframe(raw_debug, use_container_width=True, hide_index=True)
    except Exception as e:
        st.caption(f"Debug indisponível: {e}")



st.subheader("3. Dados da ordem")

col_ordem1, col_ordem2, col_ordem3 = st.columns(3)

with col_ordem1:
    operacao = st.selectbox("Operação", options=["Compra", "Venda"], index=0)

with col_ordem2:
    valor_ordem_txt = st.text_input(
        "Valor financeiro da ordem",
        value=formatar_valor_input_br(1_000_000.0),
        placeholder="Ex.: 1.000.000,00",
        help="Digite o valor no padrão brasileiro. Exemplo: 1.000.000,00",
    )

    valor_ordem = parse_valor_ordem_input(valor_ordem_txt)

    if valor_ordem <= 0:
        st.warning("Informe um valor financeiro válido para a ordem.")

with col_ordem3:
    impacto_estimado = valor_ordem / pl_estimado * 100 if pl_estimado else 0
    if operacao == "Venda":
        impacto_estimado = -impacto_estimado
    st.metric("Impacto estimado", formatar_pct(impacto_estimado))

valor_ajustado = valor_ordem if operacao == "Compra" else -valor_ordem

ordem = {
    "Operacao_Ordem": operacao,
    "Ativo_Ordem": ativo_nome,
    "Emissor_Ordem": emissor,
    "Tipo_Instrumento_Ordem": tipo_instrumento,
    "Subtipo_Instrumento_Ordem": subtipo_instrumento,
    "Classe_Ativo_Ordem": classe_ativo,
    "Subclasse_Ativo_Ordem": subclasse_ativo,
    "Tipo_Emissor_Ordem": tipo_emissor,
    "Publico_Alvo_Ordem": publico_alvo,
    "Consultoria_Ordem": consultoria_ativo,
    "ISIN_Ordem": isin_identificado,
    "Codigo_ISIN_Ordem": codigo_isin_identificado,
    "Nome_Cota_Identificada": nome_cota_identificado,
    "Tipo_Cota_Identificado": tipo_cota_identificado,
    "Status_Identificacao_ISIN": status_identificacao_isin,
    "Origem_Identificacao_ISIN": origem_identificacao_isin,
    "Motivo_Identificacao_ISIN": motivo_identificacao_isin,
    "Qtd_Candidatos_ISIN": qtd_candidatos_isin,
    "ISIN_Candidatos": isin_candidatos,
    "Label_Identificacao_ISIN": escolha_serie_label if escolha_serie_label else label_identificacao_isin,
    "Valor_Ordem": valor_ordem,
    "Valor_Ordem_Ajustado": valor_ajustado,
}

st.divider()

if st.button("Simular pré-trade", type="primary", use_container_width=True):
    simulacao = simular_regras(regras_fundo, ativos_fundo, ordem, pl_estimado)
    decisao = decidir_pre_trade(simulacao)

    st.subheader("Resultado")

    col_res1, col_res2, col_res3, col_res4 = st.columns(4)

    col_res1.metric("Decisão", decisao)
    col_res2.metric("Regras impactadas", len(simulacao))
    col_res3.metric("Valor ordem", formatar_moeda(valor_ordem))
    col_res4.metric("Impacto", formatar_pct(impacto_estimado))

    if decisao == "OK":
        st.success("Simulação sem alertas nas regras mapeadas.")
    elif decisao == "ALERTA":
        st.warning("Simulação gerou alerta. Revisar regras impactadas antes de operar.")
    elif decisao == "REPROVADO":
        st.error("Simulação reprovada nas regras mapeadas.")
    else:
        st.info("Nenhuma regra foi impactada pela heurística atual. Pode ser necessário ampliar o mapeamento.")

    if simulacao.empty:
        st.info("Nenhuma regra impactada encontrada.")
    else:
        st.subheader("Regras impactadas")

        visao = preparar_visao_simulacao(simulacao)

        confiancas = ["Alta", "Media", "Baixa"]
        conf_disponiveis = [c for c in confiancas if "Confianca" in visao.columns and c in visao["Confianca"].astype(str).unique().tolist()]

        if conf_disponiveis:
            conf_sel = st.multiselect(
                "Filtrar confiança do match",
                options=conf_disponiveis,
                default=conf_disponiveis,
            )
            if conf_sel and "Confianca" in visao.columns:
                visao = visao[visao["Confianca"].isin(conf_sel)].copy()

        st.dataframe(
            visao,
            use_container_width=True,
            hide_index=True,
            height=420,
        )

        with st.expander("Ver simulacao completa"):
            st.dataframe(simulacao, use_container_width=True, hide_index=True)

    st.subheader("Download da evidência")

    excel_bytes = gerar_excel_bytes(
        data_base=data_base,
        fundo=fundo,
        cnpj_fundo=cnpj_fundo,
        ordem=ordem,
        pl_estimado=pl_estimado,
        simulacao=simulacao,
        regras_fundo=regras_fundo,
        ativos_fundo=ativos_fundo,
    )

    arquivo_nome = (
        f"simulacao_pre_trade_{data_base}_"
        f"{re.sub(r'[^A-Za-z0-9_]+', '_', fundo)[:40]}_"
        f"{re.sub(r'[^A-Za-z0-9_]+', '_', ativo_nome)[:30]}_"
        f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    )

    st.download_button(
        label="⬇️ Baixar Excel da simulação",
        data=excel_bytes,
        file_name=arquivo_nome,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

st.divider()

with st.expander("Base do fundo"):
    st.write("Ativos brutos do fundo/data")
    st.dataframe(ativos_fundo_raw, use_container_width=True, hide_index=True)

    st.write("Ativos oficiais usados pelo app")
    st.dataframe(ativos_fundo, use_container_width=True, hide_index=True)

    st.write("Regras do fundo")
    st.dataframe(regras_fundo, use_container_width=True, hide_index=True)
