from pathlib import Path
from datetime import datetime
import sqlite3
import re
import warnings

warnings.filterwarnings("ignore", category=DeprecationWarning)

import pandas as pd


# =============================================================================
# PROJETO PRÉ-TRADE
# APP STREAMLIT - SIMULADOR PRÉ-TRADE
# =============================================================================
# Objetivo:
# - Ler o banco SQLite do projeto;
# - Usar os ativos vindos do Everysk como cadastro base;
# - Permitir selecionar Data_Base, Fundo e Ativo;
# - Preencher automaticamente características do ativo;
# - Simular compra/venda;
# - Estimar impacto percentual no PL;
# - Identificar regras possivelmente impactadas;
# - Exibir decisão: OK / ALERTA / REPROVADO / SEM MATCH;
# - Permitir download do Excel de evidência.
#
# Caminho sugerido:
# X:\Projeto_Pre_Trade\app\app_pre_trade.py
#
# Rodar:
# streamlit run X:\Projeto_Pre_Trade\app\app_pre_trade.py
# =============================================================================


# =============================================================================
# CONFIGURAÇÕES
# =============================================================================

CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"
PASTA_SAIDA = CORE_DIR / "saida" / "validacoes"
PASTA_CONFIG = CORE_DIR / "config"
PASTA_FONTES_B3 = CORE_DIR / "fontes_b3" / "isinp"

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
    """
    Filtro robusto por Data_Base/Fundo.

    Correção v2 do bot:
    - CNPJ no banco pode vir como texto, inteiro ou "49520420000198.0".
    - O bot limpava o CNPJ na lista de fundos, mas a função antiga comparava
      CNPJ_Fundo bruto com o CNPJ limpo. Resultado: 0 regras e 0 ativos.
    """
    base = df.copy()

    if base.empty:
        return base

    if "Data_Base" in base.columns:
        base = base[base["Data_Base"].astype(str).str.strip() == str(data_base).strip()].copy()

    cnpj_limpo = limpar_cnpj(cnpj_fundo)

    if cnpj_limpo and "CNPJ_Fundo" in base.columns:
        base = base[base["CNPJ_Fundo"].map(limpar_cnpj).eq(cnpj_limpo)].copy()
    elif fundo and "Fundo" in base.columns:
        base = base[base["Fundo"].astype(str).str.strip().eq(str(fundo).strip())].copy()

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
    """
    Match textual com segurança.

    Corrige falso positivo clássico:
    - termo "acoes" não pode bater dentro de "operacoes".
    - termo "fii" não pode bater dentro de outra palavra.
    Para frases com espaço, mantém contains.
    Para termos curtos/uma palavra, usa fronteira alfanumérica.
    """
    texto_regra_n = normalizar_texto(texto_regra)
    texto_espacado = re.sub(r"[^a-z0-9]+", " ", texto_regra_n)
    texto_espacado = re.sub(r"\s+", " ", texto_espacado).strip()

    for termo in termos:
        termo_n = normalizar_texto(termo)
        termo_espacado = re.sub(r"[^a-z0-9]+", " ", termo_n)
        termo_espacado = re.sub(r"\s+", " ", termo_espacado).strip()

        if not termo_espacado:
            continue

        if " " in termo_espacado:
            if termo_espacado in texto_espacado:
                return True
        else:
            padrao = rf"(?<![a-z0-9]){re.escape(termo_espacado)}(?![a-z0-9])"
            if re.search(padrao, texto_espacado):
                return True

    return False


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



def regra_eh_partes_relacionadas(texto_regra: str) -> bool:
    texto = normalizar_texto(texto_regra)

    return regra_tem_termo(
        texto,
        [
            "partes relacionadas",
            "parte relacionada",
            "gestor",
            "gestora",
            "administrador",
            "administradora",
            "controlador",
            "controladores",
            "coligadas",
            "grupo economico",
            "grupo econômico",
            "sociedades sob controle comum",
            "contraparte",
            "cedidos pela gestora",
            "originados pela gestora",
            "emissao do gestor",
            "emissão do gestor",
        ],
    )


def regra_eh_compromissada(texto_regra: str) -> bool:
    return regra_tem_termo(
        texto_regra,
        [
            "operacoes compromissadas",
            "operações compromissadas",
            "compromissadas",
            "compromissada",
        ],
    )


def regra_eh_derivativos(texto_regra: str) -> bool:
    return regra_tem_termo(
        texto_regra,
        [
            "derivativo",
            "derivativos",
            "mercado de derivativos",
        ],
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

    # Regras que dependem de contraparte, relacionamento ou tipo de operação não podem
    # ser inferidas apenas pelo ativo selecionado no backtest automático.
    if regra_eh_partes_relacionadas(texto_regra):
        return False, "Regra de partes relacionadas/contraparte ignorada no backtest automático", "Alta"

    if regra_eh_compromissada(texto_regra) and not ativo_compromissada:
        return False, "Regra de compromissadas ignorada: ativo não é operação compromissada", "Alta"

    if regra_eh_derivativos(texto_regra):
        return False, "Regra de derivativos ignorada no backtest automático", "Alta"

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
# BOT DE BACKTEST
# =============================================================================

PASTA_BACKTEST = CORE_DIR / "saida" / "backtest_pre_trade"
PASTA_BACKTEST.mkdir(parents=True, exist_ok=True)

VERSAO_BOT = "v3_backtest_auto_motor_revisado"

# Execução automática, sem perguntas no terminal.
# Padrão:
# - última Data_Base disponível no banco;
# - todos os fundos;
# - todos os ativos simuláveis;
# - compra e venda;
# - ordem padrão de R$ 1.000.000.
DATA_BASE_FIXA = ""
FILTRO_FUNDO_FIXO = ""
MAX_ATIVOS_POR_FUNDO = 0
VALORES_ORDEM_FIXOS = [1_000_000.0]
OPERACOES_FIXAS = ["Compra", "Venda"]


def input_default(prompt: str, default: str = "") -> str:
    txt = input(f"{prompt}{' [' + default + ']' if default else ''}: ").strip()

    if not txt:
        return default

    return txt


def parse_lista_valores(texto: str) -> list[float]:
    texto = str(texto or "").strip()

    if not texto:
        return [1_000_000.0]

    partes = re.split(r"[;,]", texto)
    valores = []

    for p in partes:
        val = parse_numero(p)
        if val is not None and val > 0:
            valores.append(float(val))

    return valores or [1_000_000.0]


def get_col_value_row(row: pd.Series, candidatos: list[str], default: str = "") -> str:
    for candidato in candidatos:
        for col in row.index:
            if normalizar_texto(col) == normalizar_texto(candidato):
                val = row.get(col, default)
                try:
                    if pd.isna(val):
                        return default
                except Exception:
                    pass
                return str(val)

    return default


def status_counts(simulacao: pd.DataFrame) -> dict:
    if simulacao.empty or "Status_Pos_Trade" not in simulacao.columns:
        return {
            "Qtd_Regras_Impactadas": 0,
            "Qtd_Reprovado": 0,
            "Qtd_Alerta": 0,
            "Qtd_OK": 0,
            "Qtd_Sem_Criterio": 0,
            "Qtd_Nao_Numerico": 0,
        }

    s = simulacao["Status_Pos_Trade"].astype(str)

    return {
        "Qtd_Regras_Impactadas": len(simulacao),
        "Qtd_Reprovado": int(s.str.contains("REPROVADO", case=False, na=False).sum()),
        "Qtd_Alerta": int(s.str.contains("ALERTA|ATENÇÃO|ATENCAO", case=False, na=False).sum()),
        "Qtd_OK": int(s.str.upper().eq("OK").sum()),
        "Qtd_Sem_Criterio": int(s.str.contains("SEM CRITÉRIO|SEM CRITERIO", case=False, na=False).sum()),
        "Qtd_Nao_Numerico": int(s.str.contains("NÃO NUMÉRICO|NAO NUMERICO", case=False, na=False).sum()),
    }


def texto_regra_sim(row: pd.Series) -> str:
    return normalizar_texto(
        " ".join([
            str(row.get("Resolução", "")),
            str(row.get("Descrição", "")),
            str(row.get("Conjunto", "")),
            str(row.get("Grupo_Regra_Enquadramento", "")),
            str(row.get("Agregação", row.get("Agregacao", ""))),
        ])
    )


def regra_agregacao_sem_valor(row: pd.Series) -> bool:
    grupo = normalizar_texto(row.get("Grupo_Regra_Enquadramento", ""))
    secao = normalizar_texto(row.get("Secao_Tabela_Everysk", ""))
    contexto = normalizar_texto(row.get("Contexto_Tabela_Everysk", ""))
    agreg = normalizar_texto(row.get("Agregação", row.get("Agregacao", "")))

    eh_agregacao = (
        "agregacao" in grupo
        or "agregação" in grupo
        or "agregacao" in secao
        or "agregação" in secao
        or "agregacao" in contexto
        or "agregação" in contexto
    )

    return eh_agregacao and agreg in ["", "no result", "no value", "-", "nan", "none"]


def diagnosticar_simulacao(simulacao: pd.DataFrame, ordem: dict, id_teste: str) -> pd.DataFrame:
    """
    Gera alertas de qualidade do motor.
    Não significa necessariamente erro de enquadramento, mas indica algo para revisar.
    """
    linhas = []

    if simulacao.empty:
        linhas.append({
            "ID_Teste": id_teste,
            "Severidade": "INFO",
            "Tipo_Diagnostico": "SEM_REGRAS_IMPACTADAS",
            "Descricao": "Nenhuma regra foi impactada pelo motor para este ativo/ordem.",
        })
        return pd.DataFrame(linhas)

    ativo_fidc = "fidc" in texto_ordem(ordem)

    for _, row in simulacao.iterrows():
        texto = texto_regra_sim(row)
        desc = str(row.get("Descrição", ""))
        agreg = str(row.get("Agregação", row.get("Agregacao", "")))
        motivo = str(row.get("Motivo_Impacto", ""))

        if regra_agregacao_sem_valor(row):
            linhas.append({
                "ID_Teste": id_teste,
                "Severidade": "ERRO",
                "Tipo_Diagnostico": "AGREGACAO_SEM_VALOR_IMPACTOU",
                "Descricao": "Regra de agregação sem agregação útil impactou a simulação.",
                "Regra": desc,
                "Agregacao": agreg,
                "Motivo_Impacto": motivo,
            })

        if ativo_fidc and regra_eh_np(texto) and "nao padronizado" not in texto_ordem(ordem) and "não padronizado" not in texto_ordem(ordem):
            linhas.append({
                "ID_Teste": id_teste,
                "Severidade": "ERRO",
                "Tipo_Diagnostico": "FIDC_NP_FALSO_POSITIVO",
                "Descricao": "Regra de FIDC-NP impactou ativo FIDC que não está marcado como NP.",
                "Regra": desc,
                "Agregacao": agreg,
                "Motivo_Impacto": motivo,
            })

        if ativo_fidc and regra_eh_profissional(texto) and "profissional" not in texto_ordem(ordem):
            linhas.append({
                "ID_Teste": id_teste,
                "Severidade": "ERRO",
                "Tipo_Diagnostico": "INVESTIDOR_PROFISSIONAL_FALSO_POSITIVO",
                "Descricao": "Regra de investidor profissional impactou ativo que não está marcado como profissional.",
                "Regra": desc,
                "Agregacao": agreg,
                "Motivo_Impacto": motivo,
            })

        if ativo_fidc and regra_tem_termo(texto, ["mesmo devedor", "coobrigacao", "coobrigação", "mesma pessoa", "mesma entidade"]):
            linhas.append({
                "ID_Teste": id_teste,
                "Severidade": "ERRO",
                "Tipo_Diagnostico": "DEVEDOR_COOBRIGACAO_EM_COTA_FIDC",
                "Descricao": "Regra de devedor/coobrigação impactou cota de FIDC. Normalmente deve ser bloqueada.",
                "Regra": desc,
                "Agregacao": agreg,
                "Motivo_Impacto": motivo,
            })

        if regra_eh_partes_relacionadas(texto):
            linhas.append({
                "ID_Teste": id_teste,
                "Severidade": "WARN",
                "Tipo_Diagnostico": "PARTES_RELACIONADAS_IMPACTOU",
                "Descricao": "Regra de partes relacionadas/contraparte impactou no backtest automático. Validar se há cadastro de relação com o emissor.",
                "Regra": desc,
                "Agregacao": agreg,
                "Motivo_Impacto": motivo,
            })

        if regra_eh_compromissada(texto) and "compromissada" not in texto_ordem(ordem):
            linhas.append({
                "ID_Teste": id_teste,
                "Severidade": "WARN",
                "Tipo_Diagnostico": "COMPROMISSADA_IMPACTOU_ATIVO_NAO_COMPROMISSADA",
                "Descricao": "Regra de compromissadas impactou ativo que não parece operação compromissada.",
                "Regra": desc,
                "Agregacao": agreg,
                "Motivo_Impacto": motivo,
            })

        if regra_eh_derivativos(texto):
            linhas.append({
                "ID_Teste": id_teste,
                "Severidade": "WARN",
                "Tipo_Diagnostico": "DERIVATIVO_IMPACTOU",
                "Descricao": "Regra de derivativos impactou no backtest automático. Validar tipo de operação.",
                "Regra": desc,
                "Agregacao": agreg,
                "Motivo_Impacto": motivo,
            })

        status = normalizar_texto(row.get("Status_Pos_Trade", ""))
        if "criterio nao mapeado" in status or "critério não mapeado" in status:
            linhas.append({
                "ID_Teste": id_teste,
                "Severidade": "WARN",
                "Tipo_Diagnostico": "CRITERIO_NAO_MAPEADO",
                "Descricao": "Regra impactada com critério não mapeado.",
                "Regra": desc,
                "Agregacao": agreg,
                "Motivo_Impacto": motivo,
            })

        if "nao numerico" in status or "não numerico" in status or "não numérico" in status:
            linhas.append({
                "ID_Teste": id_teste,
                "Severidade": "WARN",
                "Tipo_Diagnostico": "REGRA_NAO_NUMERICA",
                "Descricao": "Regra impactada sem limite/valor numérico suficiente.",
                "Regra": desc,
                "Agregacao": agreg,
                "Motivo_Impacto": motivo,
            })

    if not linhas:
        linhas.append({
            "ID_Teste": id_teste,
            "Severidade": "OK",
            "Tipo_Diagnostico": "SEM_ALERTAS",
            "Descricao": "Nenhum alerta automático encontrado neste teste.",
        })

    return pd.DataFrame(linhas)


def escolher_data_base_para_backtest(regras: pd.DataFrame) -> str:
    datas = sorted(regras["Data_Base"].dropna().astype(str).unique().tolist())

    if not datas:
        raise ValueError("Nenhuma Data_Base encontrada em regras.")

    if DATA_BASE_FIXA:
        data_base = str(DATA_BASE_FIXA).strip()
    else:
        data_base = datas[-1]

    print("Data-base automática:", data_base)
    return data_base


def preparar_fundos_data(regras: pd.DataFrame, data_base: str, filtro_fundo: str = "") -> pd.DataFrame:
    base = regras[regras["Data_Base"].astype(str).eq(str(data_base))].copy()

    colunas = [c for c in ["Fundo", "CNPJ_Fundo"] if c in base.columns]

    fundos = (
        base[colunas]
        .drop_duplicates()
        .sort_values(colunas)
        .reset_index(drop=True)
    )

    if "CNPJ_Fundo" in fundos.columns:
        fundos["CNPJ_Fundo"] = fundos["CNPJ_Fundo"].map(limpar_cnpj)

    filtro = normalizar_texto(filtro_fundo)

    if filtro:
        mask = (
            fundos["Fundo"].astype(str).map(normalizar_texto).str.contains(filtro, na=False)
            if "Fundo" in fundos.columns else False
        )

        if "CNPJ_Fundo" in fundos.columns:
            mask = mask | fundos["CNPJ_Fundo"].astype(str).str.contains(limpar_cnpj(filtro_fundo), na=False)

        fundos = fundos[mask].copy()

    return fundos.reset_index(drop=True)


def ativo_simulavel(row: pd.Series, col_ativo: str | None) -> bool:
    if not col_ativo:
        return False

    ativo = normalizar_texto(row.get(col_ativo, ""))

    if not ativo or ativo == "total":
        return False

    if ativo.startswith("cash:"):
        return False

    if ativo_eh_provisao(row, col_ativo):
        return False

    valor = parse_numero(row.get("valor_financeiro_num", None))

    if valor is None or valor <= 0:
        return False

    return True


def selecionar_ativos_backtest(ativos_fundo: pd.DataFrame, max_ativos: int = 25) -> pd.DataFrame:
    if ativos_fundo.empty:
        return ativos_fundo.copy()

    col_ativo = encontrar_coluna(ativos_fundo, ["Ativo"])

    if not col_ativo:
        return pd.DataFrame()

    base = ativos_fundo.copy()
    base = base[base.apply(lambda r: ativo_simulavel(r, col_ativo), axis=1)].copy()

    if base.empty:
        return base

    base["_valor_sort"] = pd.to_numeric(base.get("valor_financeiro_num"), errors="coerce").fillna(0)
    base = base.sort_values("_valor_sort", ascending=False).drop(columns=["_valor_sort"])

    if max_ativos and max_ativos > 0:
        base = base.head(max_ativos).copy()

    return base.reset_index(drop=True)


def montar_ordem_backtest(row: pd.Series, operacao: str, valor_ordem: float) -> dict:
    ativo_nome = get_col_value_row(row, ["Ativo"])
    emissor = get_col_value_row(row, ["Emissor"])
    tipo_instrumento = get_col_value_row(row, ["Tipo Instrumento", "Tipo_Instrumento"])
    subtipo_instrumento = get_col_value_row(row, ["Subtipo Instrumento", "Subtipo_Instrumento"])
    classe_ativo = get_col_value_row(row, ["Classe Ativo", "Classe_Ativo"])
    subclasse_ativo = get_col_value_row(row, ["Subclasse Ativo", "Subclasse_Ativo"])
    tipo_emissor = get_col_value_row(row, ["Tipo Emissor", "Tipo_Emissor"])
    publico_alvo = get_col_value_row(row, ["Público Alvo", "Publico Alvo", "Publico_Alvo"])
    consultoria_ativo = str(row.get("Consultoria", "") or "")
    isin_identificado = str(row.get("ISIN_Identificado", "") or "")
    codigo_isin_identificado = str(row.get("Codigo_ISIN_Identificado", "") or "")
    tipo_cota_identificado = str(row.get("Tipo_Cota_Identificado", "") or "")
    status_identificacao_isin = str(row.get("Status_Identificacao_ISIN", "") or "")
    motivo_identificacao_isin = str(row.get("Motivo_Identificacao_ISIN", "") or "")
    qtd_candidatos_isin = row.get("Qtd_Candidatos_ISIN", "")
    isin_candidatos = str(row.get("ISIN_Candidatos", "") or "")

    valor_ajustado = valor_ordem if operacao == "Compra" else -valor_ordem

    return {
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
        "Nome_Cota_Identificada": "",
        "Tipo_Cota_Identificado": tipo_cota_identificado,
        "Status_Identificacao_ISIN": status_identificacao_isin,
        "Origem_Identificacao_ISIN": "BOT_AUTO",
        "Motivo_Identificacao_ISIN": motivo_identificacao_isin,
        "Qtd_Candidatos_ISIN": qtd_candidatos_isin,
        "ISIN_Candidatos": isin_candidatos,
        "Valor_Ordem": valor_ordem,
        "Valor_Ordem_Ajustado": valor_ajustado,
    }


def colunas_resultado_resumido(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df

    colunas = [
        "ID_Teste",
        "Data_Base",
        "Fundo",
        "CNPJ_Fundo",
        "Operacao_Ordem",
        "Valor_Ordem",
        "Ativo_Ordem",
        "Emissor_Ordem",
        "Consultoria_Ordem",
        "ISIN_Ordem",
        "Tipo_Cota_Identificado",
        "Status_Identificacao_ISIN",
        "Decisao_Pre_Trade",
        "Qtd_Regras_Impactadas",
        "Qtd_Reprovado",
        "Qtd_Alerta",
        "Qtd_OK",
        "Qtd_Erros_Diagnostico",
        "Qtd_Warnings_Diagnostico",
        "PL_Estimado",
        "Impacto_Estimado_pp",
    ]

    colunas = [c for c in colunas if c in df.columns]
    return df[colunas + [c for c in df.columns if c not in colunas]].copy()


def ajustar_excel_backtest(writer, abas: dict[str, pd.DataFrame]) -> None:
    for nome, df in abas.items():
        ws = writer.sheets[nome]

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for idx, col in enumerate(df.columns, start=1):
            serie = df[col].astype(str).fillna("")
            max_len = max([len(str(col))] + serie.map(len).head(1000).tolist())
            largura = min(max(max_len + 2, 10), 65)
            ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = largura

        for cell in ws[1]:
            cell.font = cell.font.copy(bold=True)
            cell.alignment = cell.alignment.copy(horizontal="center", vertical="center", wrap_text=True)


def main_backtest():
    print("=" * 100)
    print("BOT BACKTEST PRÉ-TRADE")
    print("=" * 100)
    print("Banco:", BANCO)
    print("Versão:", VERSAO_BOT)
    print()

    regras_raw, ativos_raw = carregar_tabelas(str(BANCO))

    regras = preparar_colunas_regras(regras_raw)
    ativos = aplicar_consultoria_ativos(preparar_colunas_ativos(ativos_raw))

    if "Data_Base" not in regras.columns:
        raise ValueError("Coluna Data_Base não encontrada em regras.")

    data_base = escolher_data_base_para_backtest(regras)

    filtro_fundo = FILTRO_FUNDO_FIXO
    max_ativos = int(MAX_ATIVOS_POR_FUNDO or 0)
    valores_teste = [float(v) for v in VALORES_ORDEM_FIXOS if float(v) > 0]
    operacoes = list(OPERACOES_FIXAS)

    fundos = preparar_fundos_data(regras, data_base, filtro_fundo)

    if fundos.empty:
        raise ValueError("Nenhum fundo encontrado para os filtros informados.")

    print()
    print("Modo:", "AUTOMÁTICO SEM PARÂMETROS")
    print("Fundos:", len(fundos))
    print("Filtro fundo:", filtro_fundo if filtro_fundo else "Todos")
    print("Máximo ativos/fundo:", max_ativos if max_ativos else "Todos")
    print("Valores:", valores_teste)
    print("Operações:", operacoes)
    print()

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    pasta_rodada = PASTA_BACKTEST / str(data_base) / timestamp
    pasta_rodada.mkdir(parents=True, exist_ok=True)

    linhas_testes = []
    linhas_regras = []
    linhas_diagnostico = []
    linhas_ativos = []
    linhas_fundos = []

    total_testes = 0

    for idx_fundo, fundo_row in fundos.iterrows():
        fundo = str(fundo_row.get("Fundo", "") or "")
        cnpj_fundo = limpar_cnpj(fundo_row.get("CNPJ_Fundo", ""))

        print(f"[{idx_fundo + 1}/{len(fundos)}] {fundo} | {cnpj_fundo}")

        regras_fundo = filtrar_por_fundo(regras, data_base, fundo, cnpj_fundo)
        ativos_fundo_raw = filtrar_por_fundo(ativos, data_base, fundo, cnpj_fundo)

        if regras_fundo.empty or ativos_fundo_raw.empty:
            linhas_fundos.append({
                "Data_Base": data_base,
                "Fundo": fundo,
                "CNPJ_Fundo": cnpj_fundo,
                "Status_Fundo": "SEM_REGRAS_OU_ATIVOS",
                "Qtd_Regras": len(regras_fundo),
                "Qtd_Ativos_Raw": len(ativos_fundo_raw),
                "Qtd_Ativos_Testados": 0,
                "Qtd_Testes": 0,
            })
            continue

        pl_estimado = calcular_pl_estimado(ativos_fundo_raw)
        ativos_fundo = aplicar_consultoria_ativos(consolidar_ativos_dropdown(ativos_fundo_raw))
        ativos_fundo, mapa_identificacao_isin = enriquecer_ativos_com_identificacao_isin(ativos_fundo, regras_fundo)

        ativos_teste = selecionar_ativos_backtest(ativos_fundo, max_ativos=max_ativos)

        qtd_testes_fundo = 0
        qtd_reprovado_fundo = 0
        qtd_alerta_fundo = 0
        qtd_erros_diag_fundo = 0

        for ativo_idx, ativo_row in ativos_teste.iterrows():
            for operacao in operacoes:
                for valor_ordem in valores_teste:
                    total_testes += 1
                    qtd_testes_fundo += 1

                    id_teste = f"T{total_testes:06d}"
                    ordem = montar_ordem_backtest(ativo_row, operacao, valor_ordem)

                    impacto_pct = ordem["Valor_Ordem_Ajustado"] / pl_estimado * 100 if pl_estimado else None

                    simulacao = simular_regras(regras_fundo, ativos_fundo, ordem, pl_estimado)
                    decisao = decidir_pre_trade(simulacao)
                    contagens = status_counts(simulacao)
                    diagnostico = diagnosticar_simulacao(simulacao, ordem, id_teste)

                    qtd_erros = 0
                    qtd_warnings = 0

                    if not diagnostico.empty:
                        qtd_erros = int(diagnostico["Severidade"].astype(str).str.upper().eq("ERRO").sum()) if "Severidade" in diagnostico.columns else 0
                        qtd_warnings = int(diagnostico["Severidade"].astype(str).str.upper().eq("WARN").sum()) if "Severidade" in diagnostico.columns else 0

                    qtd_erros_diag_fundo += qtd_erros

                    if decisao == "REPROVADO":
                        qtd_reprovado_fundo += 1

                    if decisao == "ALERTA":
                        qtd_alerta_fundo += 1

                    linha_teste = {
                        "ID_Teste": id_teste,
                        "Versao_Bot": VERSAO_BOT,
                        "Data_Base": data_base,
                        "Fundo": fundo,
                        "CNPJ_Fundo": cnpj_fundo,
                        "PL_Estimado": pl_estimado,
                        "Operacao_Ordem": operacao,
                        "Valor_Ordem": valor_ordem,
                        "Valor_Ordem_Ajustado": ordem["Valor_Ordem_Ajustado"],
                        "Impacto_Estimado_pp": impacto_pct,
                        "Ativo_Ordem": ordem["Ativo_Ordem"],
                        "Emissor_Ordem": ordem["Emissor_Ordem"],
                        "Tipo_Instrumento_Ordem": ordem["Tipo_Instrumento_Ordem"],
                        "Subtipo_Instrumento_Ordem": ordem["Subtipo_Instrumento_Ordem"],
                        "Classe_Ativo_Ordem": ordem["Classe_Ativo_Ordem"],
                        "Subclasse_Ativo_Ordem": ordem["Subclasse_Ativo_Ordem"],
                        "Tipo_Emissor_Ordem": ordem["Tipo_Emissor_Ordem"],
                        "Publico_Alvo_Ordem": ordem["Publico_Alvo_Ordem"],
                        "Consultoria_Ordem": ordem["Consultoria_Ordem"],
                        "ISIN_Ordem": ordem["ISIN_Ordem"],
                        "Tipo_Cota_Identificado": ordem["Tipo_Cota_Identificado"],
                        "Status_Identificacao_ISIN": ordem["Status_Identificacao_ISIN"],
                        "Decisao_Pre_Trade": decisao,
                        "Qtd_Erros_Diagnostico": qtd_erros,
                        "Qtd_Warnings_Diagnostico": qtd_warnings,
                    }
                    linha_teste.update(contagens)
                    linhas_testes.append(linha_teste)

                    ativo_export = ativo_row.to_dict()
                    ativo_export.update({
                        "ID_Teste": id_teste,
                        "Data_Base": data_base,
                        "Fundo": fundo,
                        "CNPJ_Fundo": cnpj_fundo,
                    })
                    linhas_ativos.append(ativo_export)

                    if not simulacao.empty:
                        sim_exp = simulacao.copy()
                        sim_exp.insert(0, "ID_Teste", id_teste)
                        sim_exp.insert(1, "Data_Base_Backtest", data_base)
                        sim_exp.insert(2, "Fundo_Backtest", fundo)
                        sim_exp.insert(3, "CNPJ_Fundo_Backtest", cnpj_fundo)
                        linhas_regras.append(sim_exp)

                    if not diagnostico.empty:
                        diagnostico = diagnostico.copy()
                        diagnostico.insert(1, "Data_Base", data_base)
                        diagnostico.insert(2, "Fundo", fundo)
                        diagnostico.insert(3, "CNPJ_Fundo", cnpj_fundo)
                        diagnostico.insert(4, "Ativo_Ordem", ordem["Ativo_Ordem"])
                        diagnostico.insert(5, "Emissor_Ordem", ordem["Emissor_Ordem"])
                        diagnostico.insert(6, "Operacao_Ordem", operacao)
                        diagnostico.insert(7, "Valor_Ordem", valor_ordem)
                        linhas_diagnostico.append(diagnostico)

        linhas_fundos.append({
            "Data_Base": data_base,
            "Fundo": fundo,
            "CNPJ_Fundo": cnpj_fundo,
            "Status_Fundo": "OK",
            "Qtd_Regras": len(regras_fundo),
            "Qtd_Ativos_Raw": len(ativos_fundo_raw),
            "Qtd_Ativos_Tratados": len(ativos_fundo),
            "Qtd_Ativos_Testados": len(ativos_teste),
            "Qtd_Testes": qtd_testes_fundo,
            "Qtd_Testes_Reprovado": qtd_reprovado_fundo,
            "Qtd_Testes_Alerta": qtd_alerta_fundo,
            "Qtd_Erros_Diagnostico": qtd_erros_diag_fundo,
            "PL_Estimado": pl_estimado,
        })

    df_testes = pd.DataFrame(linhas_testes)
    df_regras = pd.concat(linhas_regras, ignore_index=True) if linhas_regras else pd.DataFrame()
    df_diagnostico = pd.concat(linhas_diagnostico, ignore_index=True) if linhas_diagnostico else pd.DataFrame()
    df_ativos = pd.DataFrame(linhas_ativos)
    df_fundos = pd.DataFrame(linhas_fundos)

    if not df_testes.empty:
        df_testes = colunas_resultado_resumido(df_testes)

    if not df_testes.empty and "Decisao_Pre_Trade" in df_testes.columns:
        resumo_decisao = (
            df_testes["Decisao_Pre_Trade"]
            .fillna("")
            .astype(str)
            .value_counts(dropna=False)
            .rename_axis("Decisao_Pre_Trade")
            .reset_index(name="Quantidade")
        )
    else:
        resumo_decisao = pd.DataFrame()

    if not df_regras.empty and "Motivo_Impacto" in df_regras.columns:
        resumo_motivos = (
            df_regras["Motivo_Impacto"]
            .fillna("")
            .astype(str)
            .value_counts(dropna=False)
            .rename_axis("Motivo_Impacto")
            .reset_index(name="Quantidade")
        )
    else:
        resumo_motivos = pd.DataFrame()

    if not df_regras.empty and "Status_Pos_Trade" in df_regras.columns:
        resumo_status_regras = (
            df_regras["Status_Pos_Trade"]
            .fillna("")
            .astype(str)
            .value_counts(dropna=False)
            .rename_axis("Status_Pos_Trade")
            .reset_index(name="Quantidade")
        )
    else:
        resumo_status_regras = pd.DataFrame()

    if not df_diagnostico.empty and "Tipo_Diagnostico" in df_diagnostico.columns:
        resumo_diagnostico = (
            df_diagnostico["Tipo_Diagnostico"]
            .fillna("")
            .astype(str)
            .value_counts(dropna=False)
            .rename_axis("Tipo_Diagnostico")
            .reset_index(name="Quantidade")
        )
    else:
        resumo_diagnostico = pd.DataFrame()

    resumo = pd.DataFrame([
        {"Item": "Versao_Bot", "Valor": VERSAO_BOT},
        {"Item": "Data_Base", "Valor": data_base},
        {"Item": "Filtro_Fundo", "Valor": filtro_fundo},
        {"Item": "Qtd_Fundos", "Valor": len(fundos)},
        {"Item": "Qtd_Testes", "Valor": len(df_testes)},
        {"Item": "Qtd_Regras_Impactadas_Total", "Valor": len(df_regras)},
        {"Item": "Qtd_Diagnosticos", "Valor": len(df_diagnostico)},
        {"Item": "Qtd_Diagnosticos_ERRO", "Valor": int(df_diagnostico["Severidade"].astype(str).str.upper().eq("ERRO").sum()) if not df_diagnostico.empty and "Severidade" in df_diagnostico.columns else 0},
        {"Item": "Qtd_Diagnosticos_WARN", "Valor": int(df_diagnostico["Severidade"].astype(str).str.upper().eq("WARN").sum()) if not df_diagnostico.empty and "Severidade" in df_diagnostico.columns else 0},
        {"Item": "Valores_Teste", "Valor": ", ".join(map(str, valores_teste))},
        {"Item": "Operacoes", "Valor": ", ".join(operacoes)},
        {"Item": "Max_Ativos_Por_Fundo", "Valor": max_ativos if max_ativos else "Todos"},
        {"Item": "Pasta_Saida", "Valor": str(pasta_rodada)},
    ])

    caminho_excel = pasta_rodada / f"backtest_pre_trade_{data_base}_{timestamp}.xlsx"

    abas = {
        "Resumo": resumo,
        "Fundos_Resumo": df_fundos,
        "Resumo_Decisao": resumo_decisao,
        "Resumo_Motivos": resumo_motivos,
        "Resumo_Status_Regras": resumo_status_regras,
        "Resumo_Diagnostico": resumo_diagnostico,
        "Testes_Executados": df_testes,
        "Diagnostico_Motor": df_diagnostico,
        "Regras_Impactadas": df_regras,
        "Ativos_Testados": df_ativos,
    }

    with pd.ExcelWriter(caminho_excel, engine="openpyxl") as writer:
        abas_exportadas = {}

        for nome, df in abas.items():
            df_export = df.copy()

            if df_export.empty:
                df_export = pd.DataFrame([{"aviso": "Sem dados."}])

            sheet = nome[:31]
            df_export.to_excel(writer, sheet_name=sheet, index=False)
            abas_exportadas[sheet] = df_export

        ajustar_excel_backtest(writer, abas_exportadas)

    print()
    print("=" * 100)
    print("BACKTEST FINALIZADO")
    print("=" * 100)
    print("Pasta:", pasta_rodada)
    print("Excel:", caminho_excel)
    print("Testes:", len(df_testes))
    print("Regras impactadas:", len(df_regras))
    print("Diagnósticos:", len(df_diagnostico))


if __name__ == "__main__":
    main_backtest()
