from pathlib import Path
from datetime import datetime
import sqlite3
import re

import pandas as pd
import streamlit as st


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

    return re.sub(r"\D", "", str(txt))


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



# =============================================================================
# CONSULTORIA
# =============================================================================

def normalizar_chave_consultoria(valor) -> str:
    return _normalizar_chave_depara(valor)


def valor_textual_util(valor) -> bool:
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

    return texto.lower() not in ["nan", "none", "-", "no result", "no value"]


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

    return str(agregacao).strip().upper()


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
    Consolidação segura por ativo/emissor.

    Esta função NÃO soma e NÃO usa MAX.

    Para cada:
        Data_Base + Fundo + CNPJ_Fundo + Ativo + Emissor

    usa:
        menor valor financeiro positivo
        menor Valor % positivo
        menor Exposição positiva

    Objetivo:
    corrigir duplicidade do módulo Compliance do Everysk.
    Exemplo:
        VAMO22 vem 2 linhas de R$ 1.968.099,35.
        O app deve mostrar R$ 1.968.099,35, não R$ 3.936.198,70.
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

    colunas_grupo = [
        c for c in [
            "Data_Base",
            "Fundo",
            "CNPJ_Fundo",
            "Ativo",
            "Emissor",
        ]
        if c in base.columns
    ]

    if not colunas_grupo:
        consolidado = base.drop_duplicates().copy()
        consolidado.attrs["linhas_antes_consolidacao"] = linhas_antes
        consolidado.attrs["linhas_depois_consolidacao"] = len(consolidado)
        consolidado.attrs["linhas_consolidadas"] = linhas_antes - len(consolidado)
        return consolidado

    def menor_positivo(s):
        nums = pd.to_numeric(s, errors="coerce").dropna()

        if nums.empty:
            return None

        positivos = nums[nums > 0]

        if not positivos.empty:
            return float(positivos.min())

        return float(nums.abs().min())

    valores = (
        base
        .groupby(colunas_grupo, dropna=False)
        .agg(
            valor_financeiro_num=("valor_financeiro_num", menor_positivo),
            valor_pct_num=("valor_pct_num", menor_positivo),
            exposicao_pct_num=("exposicao_pct_num", menor_positivo),
            Qtd_Linhas_Origem=("valor_financeiro_num", "size"),
        )
        .reset_index()
    )

    base["_ordem_valor"] = pd.to_numeric(base["valor_financeiro_num"], errors="coerce")
    base["_ordem_valor"] = base["_ordem_valor"].where(base["_ordem_valor"] > 0, float("inf"))

    idx = (
        base
        .sort_values("_ordem_valor", ascending=True, na_position="last")
        .groupby(colunas_grupo, dropna=False)
        .head(1)
        .index
    )

    cadastro_base = base.loc[idx].copy()
    cadastro_base = cadastro_base.drop(
        columns=[
            "valor_financeiro_num",
            "valor_pct_num",
            "exposicao_pct_num",
            "Qtd_Linhas_Origem",
            "_ordem_valor",
        ],
        errors="ignore",
    )

    consolidado = cadastro_base.merge(valores, on=colunas_grupo, how="left")
    consolidado["Valor_Carteira_Atual"] = consolidado["valor_financeiro_num"]

    col_valor_txt = encontrar_coluna(consolidado, ["Valor $", "Valor"])
    col_valor_pct_txt = encontrar_coluna(consolidado, ["Valor %"])
    col_exp_txt = encontrar_coluna(consolidado, ["Exposição", "Exposicao"])

    if col_valor_txt:
        consolidado[col_valor_txt] = consolidado["valor_financeiro_num"]

    if col_valor_pct_txt:
        consolidado[col_valor_pct_txt] = consolidado["valor_pct_num"]

    if col_exp_txt:
        consolidado[col_exp_txt] = consolidado["exposicao_pct_num"]

    consolidado = consolidado.reset_index(drop=True)
    consolidado.attrs["linhas_antes_consolidacao"] = linhas_antes
    consolidado.attrs["linhas_depois_consolidacao"] = len(consolidado)
    consolidado.attrs["linhas_consolidadas"] = linhas_antes - len(consolidado)

    return consolidado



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
    Evita falso positivo por substring curta.
    Ex.: VAMO deve bater em VAMO, mas não em outra palavra maior.
    """
    a = normalizar_texto(agregacao)
    t = normalizar_texto(termo)

    if not a or not t:
        return False

    if len(t) < 3:
        return False

    tokens = re.split(r"[^a-z0-9]+", a)
    return t in tokens or a == t or a.startswith(t + " ") or a.endswith(" " + t)


def regra_tem_termo(texto_regra: str, termos: list[str]) -> bool:
    return any(normalizar_texto(t) in texto_regra for t in termos)


def regra_pode_ser_impactada(row: pd.Series, ordem: dict) -> tuple[bool, str, str]:
    """
    Match mais restrito, baseado no cadastro estruturado do Everysk.

    Regra principal:
    - Se a regra tem Agregação específica, só entra com match de Ativo/Emissor na Agregação.
    - Se a regra não tem Agregação, só entra se a descrição for compatível com o cadastro.
    """

    resolucao = normalizar_texto(row.get("Resolução", ""))
    descricao = normalizar_texto(row.get("Descrição", ""))
    conjunto = normalizar_texto(row.get("Conjunto", ""))
    grupo = normalizar_texto(row.get("Grupo_Regra_Enquadramento", ""))
    agregacao = normalizar_texto(row.get("Agregação", row.get("Agregacao", "")))

    texto_regra = f"{resolucao} {descricao} {conjunto} {grupo} {agregacao}"

    ativo = normalizar_texto(ordem.get("Ativo_Ordem", ""))
    emissor = normalizar_texto(ordem.get("Emissor_Ordem", ""))
    tipo_emissor = normalizar_texto(ordem.get("Tipo_Emissor_Ordem", ""))
    tipo = normalizar_texto(ordem.get("Tipo_Instrumento_Ordem", ""))
    subtipo = normalizar_texto(ordem.get("Subtipo_Instrumento_Ordem", ""))
    classe = normalizar_texto(ordem.get("Classe_Ativo_Ordem", ""))
    subclasse = normalizar_texto(ordem.get("Subclasse_Ativo_Ordem", ""))
    publico = normalizar_texto(ordem.get("Publico_Alvo_Ordem", ""))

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
    ativo_fidc = "fidc" in texto_o or "direitos creditorios" in texto_o or "direitos creditórios" in texto_o
    ativo_fii = "fii" in texto_o or "fundo imobiliario" in texto_o or "fundo imobiliário" in texto_o
    ativo_fip = "fip" in texto_o or "participacoes" in texto_o or "participações" in texto_o
    ativo_acao = any(x in texto_o for x in ["equity", "stock", "acao", "acoes", "ações", "renda variavel", "renda variável"])
    ativo_infra = any(x in texto_o for x in ["infraestrutura", "infra", "12.431", "12431"])
    ativo_spe = any(x in texto_o for x in ["spe", "sociedade de proposito especifico", "sociedade de propósito específico"])
    ativo_exterior = any(x in texto_o for x in ["exterior", "offshore", "foreign", "brazilian bond", "global bond"])
    ativo_compromissada = "compromissada" in texto_o or "repo" in texto_o
    ativo_divida_publica = any(x in texto_o for x in ["tesouro", "selic", "ntn", "lft", "ltn", "dívida pública", "divida publica"])
    ativo_conversivel = any(x in texto_o for x in ["conversivel", "conversível", "permutavel", "permutável", "participacao nos lucros", "participação nos lucros"])


    # ------------------------------------------------------------------
    # 0) Regras de concentração por consultoria.
    # A agregação da regra é a consultoria: FLOW, CERES, CONSIGA etc.
    # ------------------------------------------------------------------
    if regra_eh_consultoria(row):
        consultoria_ordem = normalizar_texto(ordem.get("Consultoria_Ordem", ""))
        consultoria_da_regra = normalizar_texto(consultoria_regra(row))

        if consultoria_ordem and consultoria_da_regra and consultoria_ordem == consultoria_da_regra:
            return True, "Match por consultoria", "Alta"

        if consultoria_ordem and not consultoria_da_regra:
            return True, "Regra de consultoria sem agregacao especifica", "Media"

        return False, "", ""

    # ------------------------------------------------------------------
    # 1) Regras com Agregação específica.
    # Exemplo: Limites por emissor | Agregação = VAMO.
    # ------------------------------------------------------------------
    if agregacao and agregacao not in ["no result", "-", "nan", "none", ""]:
        if token_match_agregacao(agregacao, ativo):
            return True, "Match direto na agregacao pelo ativo", "Alta"

        if token_match_agregacao(agregacao, emissor):
            return True, "Match direto na agregacao pelo emissor", "Alta"

        # Se existe agregação específica e não bateu, não impacta.
        return False, "", ""

    # ------------------------------------------------------------------
    # 2) Bloqueios por incompatibilidade clara de cadastro.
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
    # 3) Match por ativo/emissor no texto da regra.
    # ------------------------------------------------------------------
    if ativo and len(ativo) >= 4 and ativo in texto_regra:
        return True, "Match direto na regra pelo ativo", "Alta"

    if emissor and len(emissor) >= 3 and emissor in texto_regra:
        return True, "Match direto na regra pelo emissor", "Alta"

    # ------------------------------------------------------------------
    # 4) Regras genéricas compatíveis com cadastro.
    # ------------------------------------------------------------------

    # Companhia aberta.
    if ativo_cia_aberta and regra_tem_termo(texto_regra, ["ativos emitidos por companhia aberta", "companhia aberta"]):
        return True, "Regra compativel com Tipo Emissor = Cia Aberta", "Alta"

    # Debênture genérica.
    # Só se a regra falar de debênture sem os bloqueios específicos já tratados.
    if ativo_debenture and regra_tem_termo(texto_regra, ["debenture", "debênture", "debentures", "debêntures"]):
        return True, "Regra generica de debenture compativel com cadastro", "Media"

    # FIDC.
    if ativo_fidc and regra_tem_termo(texto_regra, ["fidc", "direitos creditorios", "direitos creditórios"]):
        return True, "Regra especifica de FIDC / direitos creditorios", "Alta"

    # Renda fixa privada: somente regras explicitamente amplas de crédito privado.
    # Não usa mais 'valores mobiliários' sozinho porque causava falso positivo.
    if ativo_rf_privada and regra_tem_termo(texto_regra, ["credito privado", "crédito privado", "renda fixa privada"]):
        return True, "Regra ampla de credito privado compativel com cadastro", "Media"

    # Fundo/cota de fundo.
    if ativo_fundo and regra_tem_termo(texto_regra, ["cotas de fundos", "cotas de fundo", "fundos de investimento"]):
        return True, "Regra de cotas de fundos compativel com cadastro", "Media"

    # Renda variável.
    if ativo_acao and regra_tem_termo(texto_regra, ["renda variavel", "renda variável", "acoes", "ações", "bdr", "etf de acoes", "etf de ações"]):
        return True, "Regra especifica de renda variavel / acoes", "Alta"

    return False, "", ""


def calcular_exposicao_atual_por_emissor(ativos_fundo: pd.DataFrame, emissor_ordem: str) -> tuple[float, float, int]:
    """
    Soma a exposição financeira atual do emissor.
    Antes de somar, consolida cada ativo do emissor pelo menor valor positivo.
    Assim evita dobrar VAMO22/MOVI17 quando o Compliance repete a mesma linha.
    """
    if ativos_fundo.empty:
        return 0.0, 0.0, 0

    emissor_n = normalizar_texto(emissor_ordem)

    if not emissor_n:
        return 0.0, 0.0, 0

    col_emissor = encontrar_coluna(ativos_fundo, ["Emissor"])
    col_ativo = encontrar_coluna(ativos_fundo, ["Ativo"])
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

    def menor_positivo(s):
        nums = pd.to_numeric(s, errors="coerce").dropna()
        if nums.empty:
            return 0.0
        positivos = nums[nums > 0]
        if not positivos.empty:
            return float(positivos.min())
        return float(nums.abs().min())

    if col_ativo:
        por_ativo = (
            base
            .groupby(col_ativo, dropna=False)[col_valor_calc]
            .apply(menor_positivo)
            .reset_index(name="valor_ativo")
        )
        valor_emissor = por_ativo["valor_ativo"].sum()
        qtd_linhas = len(base)
    else:
        valor_emissor = menor_positivo(base[col_valor_calc])
        qtd_linhas = len(base)

    return float(valor_emissor), 0.0, qtd_linhas



def calcular_exposicao_atual_por_ativo(ativos_fundo: pd.DataFrame, ativo_ordem: str) -> tuple[float, int]:
    """
    Calcula exposição do ativo sem somar linhas duplicadas do Compliance.
    Para um mesmo ativo, usa o menor valor positivo encontrado.
    """
    if ativos_fundo.empty:
        return 0.0, 0

    ativo_n = normalizar_texto(ativo_ordem)

    if not ativo_n:
        return 0.0, 0

    col_ativo = encontrar_coluna(ativos_fundo, ["Ativo"])
    col_valor = "valor_financeiro_num" if "valor_financeiro_num" in ativos_fundo.columns else encontrar_coluna(ativos_fundo, ["Valor $", "Valor"])

    if not col_ativo or not col_valor:
        return 0.0, 0

    base = ativos_fundo.copy()
    base = base[base[col_ativo].astype(str).map(normalizar_texto) == ativo_n].copy()

    if base.empty:
        return 0.0, 0

    if col_valor != "valor_financeiro_num":
        base["_valor_tmp"] = base[col_valor].map(parse_numero)
        col_valor_calc = "_valor_tmp"
    else:
        col_valor_calc = col_valor

    nums = pd.to_numeric(base[col_valor_calc], errors="coerce").dropna()
    positivos = nums[nums > 0]

    if not positivos.empty:
        valor_ativo = positivos.min()
    elif not nums.empty:
        valor_ativo = nums.abs().min()
    else:
        valor_ativo = 0.0

    return float(valor_ativo), len(base)



def detectar_tipo_calculo(row: pd.Series, motivo: str) -> str:
    if regra_eh_consultoria(row):
        return "CONSULTORIA"

    texto = normalizar_texto(
        " ".join([
            str(row.get("Resolução", "")),
            str(row.get("Descrição", "")),
            str(row.get("Conjunto", "")),
            str(row.get("Agregação", row.get("Agregacao", ""))),
            str(motivo),
        ])
    )

    if "emissor" in texto or "agregacao pelo emissor" in texto or "agregacao = emissor" in texto:
        return "EMISSOR"

    if "agregacao pelo ativo" in texto or "ativo" in texto and "emissor" not in texto:
        return "ATIVO"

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
            linha["Folga_Pos_Trade_pp"] = limite - valor_pos
            linha["Uso_Limite_Pos_Trade"] = valor_pos / limite if limite else None
        else:
            linha["Folga_Pos_Trade_pp"] = None
            linha["Uso_Limite_Pos_Trade"] = None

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

    if status.str.contains("ALERTA|ATENÇÃO|NÃO NUMÉRICO|NÃO MAPEADO|CRITÉRIO", case=False, na=False).any():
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

        abas = {
            "Resumo_Ordem": resumo_ordem,
            "Resultado_Simulacao": resultado,
            "Regras_Consultoria": regras_consultoria,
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

    # Segurança final: se ainda sobrar mais de uma linha por Ativo+Emissor, mantém a menor.
    col_ativo_out = encontrar_coluna(out, ["Ativo"])
    col_emissor_out = encontrar_coluna(out, ["Emissor"])

    chave = [c for c in [col_ativo_out, col_emissor_out] if c]

    if chave and "valor_financeiro_num" in out.columns:
        out["_ordem_valor"] = pd.to_numeric(out["valor_financeiro_num"], errors="coerce")
        out["_ordem_valor"] = out["_ordem_valor"].where(out["_ordem_valor"] > 0, float("inf"))

        out = (
            out
            .sort_values("_ordem_valor", ascending=True, na_position="last")
            .drop_duplicates(subset=chave, keep="first")
            .drop(columns=["_ordem_valor"], errors="ignore")
            .copy()
        )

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
                    <div style="margin-top:7px;color:#6b7280;font-size:14px;">Validação pré-trade usando regras e cadastro de ativos extraídos do Everysk. Versão: v14 consultoria corrigida.</div>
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
            <div style="margin-top:10px;padding:6px 8px;border-radius:8px;background:rgba(255,255,255,0.10);font-size:11px;color:#dbeafe;">v14 consultoria corrigida</div>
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
ativos_fundo = aplicar_consultoria_ativos(consolidar_ativos_dropdown(ativos_fundo_raw))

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

ativos_opcoes = aplicar_consultoria_ativos(consolidar_ativos_dropdown(ativos_fundo))

if ativos_opcoes.empty:
    st.error("A base só possui linha Total. Não há ativos selecionáveis.")
    st.stop()

# Recalcula coluna ativo depois da consolidação.
col_ativo = encontrar_coluna(ativos_opcoes, ["Ativo"])
col_emissor_dropdown = encontrar_coluna(ativos_opcoes, ["Emissor"])

ativos_opcoes["label_ativo"] = ativos_opcoes.apply(
    lambda r: (
        f"{r.get(col_ativo, '')} | "
        f"{r.get(col_emissor_dropdown, '') if col_emissor_dropdown else ''} | "
        f"{formatar_moeda(r.get('valor_financeiro_num', None))}"
    ),
    axis=1
)

# Se ainda houver labels duplicados, adiciona um ID técnico para diferenciar.
if ativos_opcoes["label_ativo"].duplicated().any():
    ativos_opcoes["label_ativo"] = ativos_opcoes.apply(
        lambda r: f"{r['label_ativo']} | id {r.name}",
        axis=1
    )

busca_ativo = st.text_input("Filtro de ativo", value="")

if busca_ativo:
    mask = ativos_opcoes["label_ativo"].astype(str).map(normalizar_texto).str.contains(normalizar_texto(busca_ativo), na=False)
    ativos_filtrados = ativos_opcoes[mask].copy()
else:
    ativos_filtrados = ativos_opcoes.copy()

if ativos_filtrados.empty:
    st.warning("Nenhum ativo encontrado com esse filtro.")
    st.stop()

label_ativo = st.selectbox("Ativo do Everysk", options=ativos_filtrados["label_ativo"].tolist())

ativo_sel = ativos_filtrados[ativos_filtrados["label_ativo"] == label_ativo].iloc[0]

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


with st.expander("Diagnóstico de consultoria"):
    regras_cons = regras_fundo[regras_fundo.apply(regra_eh_consultoria, axis=1)].copy() if not regras_fundo.empty else pd.DataFrame()
    diag_cons = diagnostico_consultoria_texto(regras_fundo, ativos_fundo, consultoria_ativo)

    st.write("Resumo consultoria")
    st.json(diag_cons)

    st.write("De-para de consultoria usado")
    st.dataframe(
        pd.DataFrame(DEPARA_CONSULTORIA_LISTA, columns=["chave", "consultoria"]).drop_duplicates(),
        use_container_width=True,
        hide_index=True,
    )

    if not regras_cons.empty:
        st.write("Regras de consultoria encontradas para o fundo")
        cols_cons = [c for c in ["Descrição", "Agregação", "Agregacao", "Critério", "Limite", "Valor", "limite_num", "valor_atual_num"] if c in regras_cons.columns]
        st.dataframe(regras_cons[cols_cons], use_container_width=True, hide_index=True)
    else:
        st.warning("Nenhuma regra de consultoria encontrada para o fundo/data selecionado.")

    st.write("Ativos oficiais com consultoria mapeada")
    cols_ativos_cons = [c for c in ["Ativo", "Valor $", "valor_financeiro_num", "Valor %", "Emissor", "Consultoria"] if c in ativos_fundo.columns]
    st.dataframe(ativos_fundo[cols_ativos_cons], use_container_width=True, hide_index=True)


st.subheader("3. Dados da ordem")

col_ordem1, col_ordem2, col_ordem3 = st.columns(3)

with col_ordem1:
    operacao = st.selectbox("Operação", options=["Compra", "Venda"], index=0)

with col_ordem2:
    valor_ordem = st.number_input(
        "Valor financeiro da ordem",
        min_value=0.0,
        value=1_000_000.0,
        step=100_000.0,
        format="%.2f",
    )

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
