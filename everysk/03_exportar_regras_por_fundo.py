from pathlib import Path
from datetime import datetime
import sqlite3
import re
import os

import pandas as pd


# =============================================================================
# PROJETO PRÉ-TRADE
# EXPORT REGRAS POR FUNDO v2
# =============================================================================
# Objetivo:
# - Ler as bases importadas do Everysk no SQLite;
# - Tratar regras e ativos por fundo;
# - Gerar 1 Excel por fundo com:
#     Resumo
#     Regras_Tratadas
#     Regras_Completas
#     Ativos_Tratados
#     Diagnostico_Regras
#     Diagnostico_Ativos
# - Gerar também um índice geral da rodada.
#
# Caminho sugerido:
# X:\Projeto_Pre_Trade\scripts\03_exportar_regras_por_fundo.py
#
# Rodar:
# python "X:\Projeto_Pre_Trade\scripts\03_exportar_regras_por_fundo.py"
# =============================================================================


# =============================================================================
# CONFIGURAÇÕES
# =============================================================================

CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"

TABELA_REGRAS = "everysk_regras_consolidado"
TABELA_ATIVOS = "everysk_ativos_consolidado"

PASTA_SAIDA = CORE_DIR / "saida" / "regras_por_fundo"
PASTA_SAIDA.mkdir(parents=True, exist_ok=True)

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


# =============================================================================
# UTILITÁRIOS
# =============================================================================

def normalizar_texto(txt) -> str:
    if txt is None:
        return ""

    try:
        if pd.isna(txt):
            return ""
    except Exception:
        pass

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
        "\xa0": " ",
    }

    for antigo, novo in trocas.items():
        txt = txt.replace(antigo, novo)

    txt = re.sub(r"\s+", " ", txt)
    return txt.strip()


def limpar_cnpj(txt) -> str:
    if txt is None:
        return ""

    try:
        if pd.isna(txt):
            return ""
    except Exception:
        pass

    if isinstance(txt, float):
        if txt.is_integer():
            txt = str(int(txt))
        else:
            txt = str(txt)

    texto = str(txt).strip()

    if re.fullmatch(r"\d+\.0", texto):
        texto = texto[:-2]

    return re.sub(r"\D", "", texto)


def normalizar_codigo(valor) -> str:
    if valor is None:
        return ""

    try:
        if pd.isna(valor):
            return ""
    except Exception:
        pass

    return re.sub(r"[^A-Z0-9]+", "", str(valor).upper().strip())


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

    if normalizar_texto(txt) in ["-", "no result", "no value", "nan", "none", "sem valor", "sem resultado"]:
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


def formatar_nome_arquivo(valor: str, max_len: int = 80) -> str:
    texto = str(valor or "").strip()
    texto = re.sub(r"[^A-Za-z0-9_\-]+", "_", texto)
    texto = re.sub(r"_+", "_", texto).strip("_")

    if not texto:
        texto = "SEM_NOME"

    return texto[:max_len]


def encontrar_coluna(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    mapa = {normalizar_texto(c): c for c in df.columns}

    for candidato in candidatos:
        chave = normalizar_texto(candidato)

        if chave in mapa:
            return mapa[chave]

    return None


def tabela_existe(conn: sqlite3.Connection, tabela: str) -> bool:
    cur = conn.execute(
        """
        select name
        from sqlite_master
        where type = 'table'
          and name = ?
        """,
        (tabela,),
    )
    return cur.fetchone() is not None


# =============================================================================
# CLASSIFICAÇÃO DE REGRAS
# =============================================================================

def regra_tem_termo(texto: str, termos: list[str]) -> bool:
    texto_n = normalizar_texto(texto)
    return any(normalizar_texto(t) in texto_n for t in termos)


def criterio_tem_limite(criterio) -> bool:
    c = normalizar_texto(criterio)

    if not c:
        return False

    return c not in [
        "nocriteria",
        "no criteria",
        "sem criterio",
        "sem critério",
        "-",
        "nan",
        "none",
    ]


def classificar_criterio(criterio) -> str:
    c = normalizar_texto(criterio)

    if not criterio_tem_limite(criterio):
        return "SEM_CRITERIO"

    if "lessorequal" in c or "menor" in c or "<=" in c:
        return "MAXIMO"

    if "greaterorequal" in c or "maior" in c or ">=" in c:
        return "MINIMO"

    if "prohibited" in c or "proibido" in c:
        return "PROIBIDO"

    return "NAO_MAPEADO"


def regra_eh_consultoria_texto(texto: str) -> bool:
    return regra_tem_termo(texto, ["consultoria", "consultor", "advisory"])


def regra_eh_np(texto: str) -> bool:
    return regra_tem_termo(
        texto,
        [
            "nao padronizado",
            "nao padronizados",
            "não padronizado",
            "não padronizados",
            "fidc np",
            "fidc-np",
            "direitos creditorios nao padronizados",
            "direitos creditórios não padronizados",
            "non standard",
            "non-standard",
        ],
    )


def regra_eh_profissional(texto: str) -> bool:
    return regra_tem_termo(
        texto,
        [
            "investidor profissional",
            "investidores profissionais",
            "professional investor",
            "professional investors",
        ],
    )


def regra_eh_liquidez_exclusiva(texto: str) -> bool:
    texto_n = normalizar_texto(texto)

    return (
        "ativos financeiros de liquidez" in texto_n
        and any(
            normalizar_texto(p) in texto_n
            for p in [
                "cotas de classes de fundos",
                "cotas de fundos",
                "fundos de investimento",
            ]
        )
    )


def regra_eh_mesmo_devedor_ou_coobrigacao(texto: str) -> bool:
    return regra_tem_termo(
        texto,
        [
            "mesmo devedor",
            "mesma pessoa",
            "mesma entidade",
            "coobrigacao",
            "coobrigação",
        ],
    )


def regra_eh_cota_fidc_investido(texto: str) -> bool:
    texto_n = normalizar_texto(texto)

    return (
        "fidc" in texto_n
        and any(
            p in texto_n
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


def classificar_categoria_regra(row: pd.Series) -> str:
    texto = normalizar_texto(
        " ".join([
            str(row.get("Resolução", "")),
            str(row.get("Descrição", "")),
            str(row.get("Conjunto", "")),
            str(row.get("Grupo_Regra_Enquadramento", "")),
            str(row.get("Secao_Tabela_Everysk", "")),
            str(row.get("Contexto_Tabela_Everysk", "")),
            str(row.get("Agregação", row.get("Agregacao", ""))),
        ])
    )

    if regra_eh_consultoria_texto(texto):
        return "CONSULTORIA"

    if regra_eh_np(texto):
        return "FIDC_NP"

    if regra_eh_profissional(texto):
        return "INVESTIDOR_PROFISSIONAL"

    if regra_eh_liquidez_exclusiva(texto):
        return "FUNDO_LIQUIDEZ"

    if regra_eh_mesmo_devedor_ou_coobrigacao(texto):
        return "DEVEDOR_COOBRIGACAO"

    if regra_eh_cota_fidc_investido(texto):
        return "COTA_FIDC_INVESTIDO"

    if regra_tem_termo(texto, ["debenture", "debênture", "debentures", "debêntures"]):
        return "DEBENTURE"

    if regra_tem_termo(texto, ["credito privado", "crédito privado", "renda fixa privada"]):
        return "CREDITO_PRIVADO"

    if regra_tem_termo(texto, ["titulos da divida publica", "títulos da dívida pública", "tesouro", "selic", "lft", "ltn", "ntn"]):
        return "TITULO_PUBLICO"

    if regra_tem_termo(texto, ["fii", "fundo imobiliario", "fundo imobiliário"]):
        return "FII"

    if regra_tem_termo(texto, ["fip", "participacoes", "participações"]):
        return "FIP"

    if regra_tem_termo(texto, ["acoes", "ações", "renda variavel", "renda variável", "bdr", "etf"]):
        return "RENDA_VARIAVEL"

    if regra_tem_termo(texto, ["infraestrutura", "12.431", "12431"]):
        return "INFRAESTRUTURA"

    if regra_tem_termo(texto, ["exterior", "offshore", "foreign"]):
        return "EXTERIOR"

    if regra_tem_termo(texto, ["fidc", "direitos creditorios", "direitos creditórios"]):
        return "FIDC_GENERICO"

    if regra_tem_termo(texto, ["fundo", "fundos de investimento", "cotas de fundos"]):
        return "FUNDOS"

    return "NAO_CLASSIFICADA"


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


def classificar_status_atual(tipo_criterio: str, limite: float | None, valor: float | None) -> str:
    if tipo_criterio == "SEM_CRITERIO":
        return "INFORMATIVA"

    if tipo_criterio == "NAO_MAPEADO":
        return "CRITERIO_NAO_MAPEADO"

    if limite is None or valor is None:
        return "NAO_NUMERICO"

    if tipo_criterio == "PROIBIDO":
        return "OK" if abs(valor) == 0 else "DESENQUADRADO"

    if tipo_criterio == "MAXIMO":
        if valor > limite:
            return "DESENQUADRADO"

        uso = valor / limite if limite else None
        folga = limite - valor

        if uso is not None and uso >= 0.90:
            return "ALERTA_90_LIMITE"

        if folga <= 2:
            return "ATENCAO_FOLGA_2PP"

        return "OK"

    if tipo_criterio == "MINIMO":
        if valor < limite:
            return "DESENQUADRADO"

        folga = valor - limite

        if folga <= 2:
            return "ATENCAO_FOLGA_2PP"

        return "OK"

    return "NAO_CLASSIFICADO"


def tratar_regras(regras: pd.DataFrame) -> pd.DataFrame:
    base = regras.copy()

    if base.empty:
        return base

    for col in ["Data_Base", "Fundo", "CNPJ_Fundo"]:
        if col in base.columns:
            base[col] = base[col].astype(str).str.strip()

    if "CNPJ_Fundo" in base.columns:
        base["CNPJ_Fundo_Limpo"] = base["CNPJ_Fundo"].map(limpar_cnpj)

    for col in ["Limite", "Valor", "Critério", "Agregação"]:
        if col not in base.columns:
            base[col] = ""

    base["limite_num"] = base["Limite"].map(parse_numero)
    base["valor_atual_num"] = base["Valor"].map(parse_numero)
    base["Tipo_Criterio_Tratado"] = base["Critério"].map(classificar_criterio)
    base["Categoria_Regra_Tratada"] = base.apply(classificar_categoria_regra, axis=1)

    base["Agregacao_Util"] = base["Agregação"].map(texto_util)
    base["Eh_Regra_Agregacao"] = base.apply(regra_eh_agregacao, axis=1)
    base["Eh_Consultoria"] = base["Categoria_Regra_Tratada"].eq("CONSULTORIA")
    base["Eh_FIDC_NP"] = base["Categoria_Regra_Tratada"].eq("FIDC_NP")
    base["Eh_Profissional"] = base["Categoria_Regra_Tratada"].eq("INVESTIDOR_PROFISSIONAL")
    base["Eh_Mesmo_Devedor_Coobrigacao"] = base["Categoria_Regra_Tratada"].eq("DEVEDOR_COOBRIGACAO")

    base["Status_Atual_Regra"] = base.apply(
        lambda r: classificar_status_atual(
            r.get("Tipo_Criterio_Tratado"),
            r.get("limite_num"),
            r.get("valor_atual_num"),
        ),
        axis=1,
    )

    def backtest_automatico(row):
        if row.get("Tipo_Criterio_Tratado") in ["NAO_MAPEADO", "SEM_CRITERIO"]:
            return "NAO"

        if row.get("Eh_Regra_Agregacao") and not row.get("Agregacao_Util"):
            return "NAO"

        if row.get("Categoria_Regra_Tratada") == "NAO_CLASSIFICADA":
            return "NAO"

        return "SIM"

    base["Pode_Backtest_Automatico"] = base.apply(backtest_automatico, axis=1)

    def motivo(row):
        if row.get("Tipo_Criterio_Tratado") == "NAO_MAPEADO":
            return "Critério não mapeado"

        if row.get("Tipo_Criterio_Tratado") == "SEM_CRITERIO":
            return "Regra sem critério numérico"

        if row.get("Eh_Regra_Agregacao") and not row.get("Agregacao_Util"):
            return "Regra de agregação sem agregação útil"

        if row.get("Categoria_Regra_Tratada") == "NAO_CLASSIFICADA":
            return "Categoria de regra não classificada"

        return "Regra apta para validação/backtest"

    base["Motivo_Tratamento_Regra"] = base.apply(motivo, axis=1)

    colunas_frente = [
        "Data_Base",
        "Fundo",
        "CNPJ_Fundo",
        "CNPJ_Fundo_Limpo",
        "Tipo_Regra_Enquadramento",
        "Grupo_Regra_Enquadramento",
        "Categoria_Regra_Tratada",
        "Tipo_Criterio_Tratado",
        "Status_Atual_Regra",
        "Pode_Backtest_Automatico",
        "Motivo_Tratamento_Regra",
        "Resolução",
        "Descrição",
        "Critério",
        "Limite",
        "Valor",
        "Agregação",
        "limite_num",
        "valor_atual_num",
        "Agregacao_Util",
        "Eh_Regra_Agregacao",
    ]

    colunas_frente = [c for c in colunas_frente if c in base.columns]
    outras = [c for c in base.columns if c not in colunas_frente]

    return base[colunas_frente + outras].copy()


# =============================================================================
# TRATAMENTO DE ATIVOS
# =============================================================================

def codigo_consultoria(valor) -> str:
    return normalizar_codigo(valor)


DEPARA_CONSULTORIA = {
    codigo_consultoria(chave): str(consultoria).strip().upper()
    for chave, consultoria in DEPARA_CONSULTORIA_LISTA
}


def buscar_consultoria(*valores) -> str:
    chaves = [codigo_consultoria(v) for v in valores if codigo_consultoria(v)]

    for chave in chaves:
        if chave in DEPARA_CONSULTORIA:
            return DEPARA_CONSULTORIA[chave]

    for chave in chaves:
        for codigo, consultoria in DEPARA_CONSULTORIA.items():
            if codigo and codigo in chave:
                return consultoria

    return ""


def extrair_cnpj_ativo_everysk(ativo) -> str:
    texto = str(ativo or "").upper()
    match = re.search(r"(?:FIDC|FICFIDC|FIC|FUNDO)?\D*(\d{14})", texto)

    if match:
        return match.group(1)

    return ""


def ativo_eh_provisao(row: pd.Series) -> bool:
    texto = normalizar_texto(
        " ".join([
            str(row.get("Ativo", "")),
            str(row.get("Tipo Instrumento", "")),
            str(row.get("Subtipo Instrumento", "")),
            str(row.get("Classe Ativo", "")),
            str(row.get("Subclasse Ativo", "")),
        ])
    )

    return (
        texto.startswith("prov")
        or " prov:" in f" {texto}"
        or "provision" in texto
        or "provisao" in texto
        or "provisão" in texto
    )


def classificar_tipo_ativo(row: pd.Series) -> str:
    texto = normalizar_texto(
        " ".join([
            str(row.get("Ativo", "")),
            str(row.get("Tipo Instrumento", "")),
            str(row.get("Subtipo Instrumento", "")),
            str(row.get("Classe Ativo", "")),
            str(row.get("Subclasse Ativo", "")),
            str(row.get("Tipo Emissor", "")),
            str(row.get("Público Alvo", "")),
            str(row.get("Publico Alvo", "")),
        ])
    )

    if ativo_eh_provisao(row):
        return "PROVISAO_CAIXA"

    if "fidc" in texto:
        return "FIDC"

    if "debenture" in texto or "debênture" in texto:
        return "DEBENTURE"

    if any(x in texto for x in ["tesouro", "lft", "ltn", "ntn", "selic", "titulo publico", "título público"]):
        return "TITULO_PUBLICO"

    if "fii" in texto or "fundo imobiliario" in texto or "fundo imobiliário" in texto:
        return "FII"

    if "fip" in texto or "participacoes" in texto or "participações" in texto:
        return "FIP"

    if any(x in texto for x in ["equity", "stock", "acao", "acoes", "ações", "renda variavel"]):
        return "RENDA_VARIAVEL"

    if "fund" in texto or "fundo" in texto:
        return "FUNDO"

    if "private fixed income" in texto or "credito privado" in texto or "crédito privado" in texto:
        return "CREDITO_PRIVADO"

    return "NAO_CLASSIFICADO"


def tratar_ativos(ativos: pd.DataFrame) -> pd.DataFrame:
    base = ativos.copy()

    if base.empty:
        return base

    for col in ["Data_Base", "Fundo", "CNPJ_Fundo", "Ativo", "Emissor"]:
        if col in base.columns:
            base[col] = base[col].astype(str).str.strip()

    if "CNPJ_Fundo" in base.columns:
        base["CNPJ_Fundo_Limpo"] = base["CNPJ_Fundo"].map(limpar_cnpj)

    col_valor = encontrar_coluna(base, ["Valor $", "Valor"])
    col_valor_pct = encontrar_coluna(base, ["Valor %"])
    col_exposicao = encontrar_coluna(base, ["Exposição", "Exposicao"])

    base["valor_financeiro_num"] = base[col_valor].map(parse_numero) if col_valor else None
    base["valor_pct_num"] = base[col_valor_pct].map(parse_numero) if col_valor_pct else None
    base["exposicao_pct_num"] = base[col_exposicao].map(parse_numero) if col_exposicao else None

    base["CNPJ_Ativo_Extraido"] = base["Ativo"].map(extrair_cnpj_ativo_everysk) if "Ativo" in base.columns else ""
    base["Codigo_Emissor_Normalizado"] = base["Emissor"].map(normalizar_codigo) if "Emissor" in base.columns else ""
    base["Tipo_Ativo_Tratado"] = base.apply(classificar_tipo_ativo, axis=1)
    base["Eh_Provisao_Caixa"] = base.apply(ativo_eh_provisao, axis=1)
    base["Eh_FIDC"] = base["Tipo_Ativo_Tratado"].eq("FIDC")
    base["Eh_Debenture"] = base["Tipo_Ativo_Tratado"].eq("DEBENTURE")
    base["Eh_Titulo_Publico"] = base["Tipo_Ativo_Tratado"].eq("TITULO_PUBLICO")

    texto_linha = base.apply(lambda r: normalizar_texto(" ".join(map(str, r.values))), axis=1)
    base["Eh_FIDC_NP"] = texto_linha.str.contains("nao padronizado|não padronizado|fidc-np|fidc np", regex=True, na=False)
    base["Eh_Inv_Profissional"] = texto_linha.str.contains("profissional|professional", regex=True, na=False)
    base["Eh_Inv_Qualificado"] = texto_linha.str.contains("qualificado|qualified", regex=True, na=False)

    base["Consultoria"] = base.apply(
        lambda r: buscar_consultoria(
            r.get("Ativo", ""),
            r.get("Emissor", ""),
            r.get("Tipo Instrumento", ""),
            r.get("Subtipo Instrumento", ""),
            r.get("Classe Ativo", ""),
            r.get("Subclasse Ativo", ""),
        ),
        axis=1,
    )

    # Dedupe seguro: remove duplicidade exata, preserva séries/valores distintos.
    base["_valor_dedupe"] = pd.to_numeric(base["valor_financeiro_num"], errors="coerce").round(2)
    base["_valor_pct_dedupe"] = pd.to_numeric(base["valor_pct_num"], errors="coerce").round(4)
    base["_expo_pct_dedupe"] = pd.to_numeric(base["exposicao_pct_num"], errors="coerce").round(4)

    colunas_dedupe = [
        c for c in [
            "Data_Base",
            "Fundo",
            "CNPJ_Fundo_Limpo",
            "Ativo",
            "Emissor",
            "Tipo Instrumento",
            "Subtipo Instrumento",
            "Classe Ativo",
            "Subclasse Ativo",
            "Tipo Emissor",
            "Público Alvo",
            "Publico Alvo",
            "_valor_dedupe",
            "_valor_pct_dedupe",
            "_expo_pct_dedupe",
        ]
        if c in base.columns
    ]

    base["Qtd_Linhas_Duplicidade_Exata"] = base.groupby(colunas_dedupe, dropna=False)["valor_financeiro_num"].transform("size")

    base = (
        base
        .sort_values(colunas_dedupe, kind="stable")
        .drop_duplicates(subset=colunas_dedupe, keep="first")
        .copy()
    )

    grupo = [
        c for c in [
            "Data_Base",
            "Fundo",
            "CNPJ_Fundo_Limpo",
            "Ativo",
            "Emissor",
        ]
        if c in base.columns
    ]

    if grupo:
        base["Qtd_Linhas_Mesmo_Ativo_Emissor"] = base.groupby(grupo, dropna=False)["valor_financeiro_num"].transform("size")
        base["Qtd_Valores_Distintos_Ativo_Emissor"] = base.groupby(grupo, dropna=False)["_valor_dedupe"].transform("nunique")
    else:
        base["Qtd_Linhas_Mesmo_Ativo_Emissor"] = 1
        base["Qtd_Valores_Distintos_Ativo_Emissor"] = 1

    def status_consolidacao(row):
        if row.get("Qtd_Valores_Distintos_Ativo_Emissor", 1) > 1:
            return "Múltiplas séries/valores preservados"

        if row.get("Qtd_Linhas_Duplicidade_Exata", 1) > 1:
            return "Duplicidade exata removida"

        return "Único"

    base["Status_Tratamento_Ativo"] = base.apply(status_consolidacao, axis=1)

    base = base.drop(columns=["_valor_dedupe", "_valor_pct_dedupe", "_expo_pct_dedupe"], errors="ignore")

    colunas_frente = [
        "Data_Base",
        "Fundo",
        "CNPJ_Fundo",
        "CNPJ_Fundo_Limpo",
        "Ativo",
        "Emissor",
        "CNPJ_Ativo_Extraido",
        "Codigo_Emissor_Normalizado",
        "Tipo_Ativo_Tratado",
        "Consultoria",
        "valor_financeiro_num",
        "valor_pct_num",
        "exposicao_pct_num",
        "Status_Tratamento_Ativo",
        "Qtd_Linhas_Mesmo_Ativo_Emissor",
        "Qtd_Valores_Distintos_Ativo_Emissor",
        "Qtd_Linhas_Duplicidade_Exata",
        "Eh_Provisao_Caixa",
        "Eh_FIDC",
        "Eh_FIDC_NP",
        "Eh_Inv_Profissional",
        "Eh_Inv_Qualificado",
        "Eh_Debenture",
        "Eh_Titulo_Publico",
    ]

    colunas_frente = [c for c in colunas_frente if c in base.columns]
    outras = [c for c in base.columns if c not in colunas_frente]

    return base[colunas_frente + outras].copy()


# =============================================================================
# DIAGNÓSTICOS / EXPORT
# =============================================================================

def montar_resumo_fundo(data_base: str, fundo: str, cnpj: str, regras: pd.DataFrame, ativos: pd.DataFrame) -> pd.DataFrame:
    linhas = [
        ("Data_Base", data_base),
        ("Fundo", fundo),
        ("CNPJ_Fundo", cnpj),
        ("Qtd_Regras", len(regras)),
        ("Qtd_Ativos_Tratados", len(ativos)),
        ("Qtd_Regras_Backtest_Automatico", int(regras["Pode_Backtest_Automatico"].eq("SIM").sum()) if "Pode_Backtest_Automatico" in regras.columns else 0),
        ("Qtd_Regras_Sem_Backtest_Automatico", int(regras["Pode_Backtest_Automatico"].eq("NAO").sum()) if "Pode_Backtest_Automatico" in regras.columns else 0),
        ("Qtd_Regras_Desenquadradas_Atual", int(regras["Status_Atual_Regra"].eq("DESENQUADRADO").sum()) if "Status_Atual_Regra" in regras.columns else 0),
        ("Qtd_Regras_Alerta_Atual", int(regras["Status_Atual_Regra"].astype(str).str.contains("ALERTA|ATENCAO", na=False).sum()) if "Status_Atual_Regra" in regras.columns else 0),
        ("Qtd_Ativos_FIDC", int(ativos["Eh_FIDC"].sum()) if "Eh_FIDC" in ativos.columns else 0),
        ("Qtd_Ativos_Multiplas_Series", int((ativos["Qtd_Valores_Distintos_Ativo_Emissor"] > 1).sum()) if "Qtd_Valores_Distintos_Ativo_Emissor" in ativos.columns else 0),
        ("Qtd_Ativos_Provisao_Caixa", int(ativos["Eh_Provisao_Caixa"].sum()) if "Eh_Provisao_Caixa" in ativos.columns else 0),
    ]

    return pd.DataFrame(linhas, columns=["Item", "Valor"])


def contar_valores_diagnostico(df: pd.DataFrame, col: str) -> pd.DataFrame:
    """
    value_counts compatível com versões diferentes do pandas.

    Em algumas versões, reset_index() volta com colunas:
        index / <col>
    Em outras, volta com:
        <col> / count

    Esta função padroniza sempre para:
        Campo | Valor | Quantidade
    """
    if df.empty or col not in df.columns:
        return pd.DataFrame(columns=["Campo", "Valor", "Quantidade"])

    serie = df[col].fillna("").astype(str)

    vc = (
        serie
        .value_counts(dropna=False)
        .rename_axis("Valor")
        .reset_index(name="Quantidade")
    )

    vc["Campo"] = col

    return vc[["Campo", "Valor", "Quantidade"]]



def montar_diagnostico_regras(regras: pd.DataFrame) -> pd.DataFrame:
    if regras.empty:
        return pd.DataFrame()

    partes = []

    for col in [
        "Categoria_Regra_Tratada",
        "Tipo_Criterio_Tratado",
        "Status_Atual_Regra",
        "Pode_Backtest_Automatico",
        "Motivo_Tratamento_Regra",
        "Grupo_Regra_Enquadramento",
        "Tipo_Regra_Enquadramento",
    ]:
        if col in regras.columns:
            partes.append(contar_valores_diagnostico(regras, col))

    if not partes:
        return pd.DataFrame()

    return pd.concat(partes, ignore_index=True)


def montar_diagnostico_ativos(ativos: pd.DataFrame) -> pd.DataFrame:
    if ativos.empty:
        return pd.DataFrame()

    partes = []

    for col in [
        "Tipo_Ativo_Tratado",
        "Status_Tratamento_Ativo",
        "Consultoria",
        "Eh_FIDC",
        "Eh_FIDC_NP",
        "Eh_Inv_Profissional",
        "Eh_Inv_Qualificado",
        "Eh_Debenture",
        "Eh_Titulo_Publico",
    ]:
        if col in ativos.columns:
            partes.append(contar_valores_diagnostico(ativos, col))

    if not partes:
        return pd.DataFrame()

    return pd.concat(partes, ignore_index=True)


def ajustar_excel(writer, abas: dict[str, pd.DataFrame]):
    for nome, df in abas.items():
        ws = writer.sheets[nome]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for idx, col in enumerate(df.columns, start=1):
            serie = df[col].astype(str).fillna("")
            max_len = max([len(str(col))] + serie.map(len).head(1000).tolist())
            largura = min(max(max_len + 2, 10), 55)
            ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = largura

        for cell in ws[1]:
            cell.font = cell.font.copy(bold=True)
            cell.alignment = cell.alignment.copy(horizontal="center", vertical="center", wrap_text=True)


def exportar_excel_fundo(caminho: Path, resumo: pd.DataFrame, regras_tratadas: pd.DataFrame, regras_completas: pd.DataFrame, ativos_tratados: pd.DataFrame):
    diag_regras = montar_diagnostico_regras(regras_tratadas)
    diag_ativos = montar_diagnostico_ativos(ativos_tratados)

    abas = {
        "Resumo": resumo,
        "Regras_Tratadas": regras_tratadas,
        "Regras_Completas": regras_completas,
        "Ativos_Tratados": ativos_tratados,
        "Diagnostico_Regras": diag_regras,
        "Diagnostico_Ativos": diag_ativos,
    }

    with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
        abas_exportadas = {}

        for nome, df in abas.items():
            df_export = df.copy()

            if df_export.empty:
                df_export = pd.DataFrame([{"aviso": "Sem dados."}])

            sheet = nome[:31]
            df_export.to_excel(writer, sheet_name=sheet, index=False)
            abas_exportadas[sheet] = df_export

        ajustar_excel(writer, abas_exportadas)


def carregar_bases() -> tuple[pd.DataFrame, pd.DataFrame]:
    if not BANCO.exists():
        raise FileNotFoundError(f"Banco não encontrado: {BANCO}")

    with sqlite3.connect(BANCO) as conn:
        if not tabela_existe(conn, TABELA_REGRAS):
            raise ValueError(f"Tabela não encontrada: {TABELA_REGRAS}")

        if not tabela_existe(conn, TABELA_ATIVOS):
            raise ValueError(f"Tabela não encontrada: {TABELA_ATIVOS}")

        regras = pd.read_sql_query(f'select * from "{TABELA_REGRAS}"', conn)
        ativos = pd.read_sql_query(f'select * from "{TABELA_ATIVOS}"', conn)

    return regras, ativos


def escolher_data_base(regras: pd.DataFrame) -> str:
    datas = sorted(regras["Data_Base"].dropna().astype(str).unique().tolist())

    if not datas:
        raise ValueError("Nenhuma Data_Base encontrada em regras.")

    print("Datas disponíveis:")
    for d in datas[-20:]:
        print(" -", d)

    data_base = input("Digite a data-base AAAAMMDD, ou ENTER para usar a última: ").strip()

    if not data_base:
        data_base = datas[-1]

    if data_base not in datas:
        print(f"Aviso: data {data_base} não encontrada exatamente. Vou tentar filtrar mesmo assim.")

    return data_base


def main():
    print("=" * 100)
    print("EXPORT REGRAS POR FUNDO | PRÉ-TRADE | v2")
    print("=" * 100)

    regras_raw, ativos_raw = carregar_bases()

    if "Data_Base" not in regras_raw.columns:
        raise ValueError("Coluna Data_Base não encontrada na tabela de regras.")

    data_base = escolher_data_base(regras_raw)

    regras_raw["Data_Base"] = regras_raw["Data_Base"].astype(str).str.strip()
    ativos_raw["Data_Base"] = ativos_raw["Data_Base"].astype(str).str.strip() if "Data_Base" in ativos_raw.columns else ""

    regras_data = regras_raw[regras_raw["Data_Base"].astype(str).eq(str(data_base))].copy()
    ativos_data = ativos_raw[ativos_raw["Data_Base"].astype(str).eq(str(data_base))].copy() if "Data_Base" in ativos_raw.columns else ativos_raw.copy()

    if regras_data.empty:
        raise ValueError(f"Nenhuma regra encontrada para Data_Base={data_base}.")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    pasta_rodada = PASTA_SAIDA / str(data_base) / timestamp
    pasta_rodada.mkdir(parents=True, exist_ok=True)

    print()
    print("Pasta de saída:", pasta_rodada)
    print()

    colunas_fundo = [c for c in ["Fundo", "CNPJ_Fundo"] if c in regras_data.columns]

    fundos = (
        regras_data[colunas_fundo]
        .drop_duplicates()
        .sort_values(colunas_fundo)
        .reset_index(drop=True)
    )

    indice = []

    for i, fundo_row in fundos.iterrows():
        fundo = str(fundo_row.get("Fundo", "") or "")
        cnpj = limpar_cnpj(fundo_row.get("CNPJ_Fundo", ""))

        print(f"[{i + 1}/{len(fundos)}] {fundo} | {cnpj}")

        regras_fundo_raw = regras_data.copy()

        if cnpj and "CNPJ_Fundo" in regras_fundo_raw.columns:
            regras_fundo_raw = regras_fundo_raw[regras_fundo_raw["CNPJ_Fundo"].map(limpar_cnpj).eq(cnpj)].copy()
        elif fundo and "Fundo" in regras_fundo_raw.columns:
            regras_fundo_raw = regras_fundo_raw[regras_fundo_raw["Fundo"].astype(str).eq(fundo)].copy()

        ativos_fundo_raw = ativos_data.copy()

        if not ativos_fundo_raw.empty:
            if cnpj and "CNPJ_Fundo" in ativos_fundo_raw.columns:
                ativos_fundo_raw = ativos_fundo_raw[ativos_fundo_raw["CNPJ_Fundo"].map(limpar_cnpj).eq(cnpj)].copy()
            elif fundo and "Fundo" in ativos_fundo_raw.columns:
                ativos_fundo_raw = ativos_fundo_raw[ativos_fundo_raw["Fundo"].astype(str).eq(fundo)].copy()

        regras_tratadas = tratar_regras(regras_fundo_raw)
        ativos_tratados = tratar_ativos(ativos_fundo_raw)

        resumo = montar_resumo_fundo(data_base, fundo, cnpj, regras_tratadas, ativos_tratados)

        nome_arquivo = f"{formatar_nome_arquivo(fundo)}_{cnpj or 'SEM_CNPJ'}_regras_{data_base}.xlsx"
        caminho_saida = pasta_rodada / nome_arquivo

        exportar_excel_fundo(
            caminho=caminho_saida,
            resumo=resumo,
            regras_tratadas=regras_tratadas,
            regras_completas=regras_fundo_raw,
            ativos_tratados=ativos_tratados,
        )

        indice.append({
            "Data_Base": data_base,
            "Fundo": fundo,
            "CNPJ_Fundo": cnpj,
            "Arquivo": str(caminho_saida),
            "Qtd_Regras": len(regras_tratadas),
            "Qtd_Ativos": len(ativos_tratados),
            "Qtd_Regras_Backtest_Automatico": int(regras_tratadas["Pode_Backtest_Automatico"].eq("SIM").sum()) if "Pode_Backtest_Automatico" in regras_tratadas.columns else 0,
            "Qtd_Ativos_Multiplas_Series": int((ativos_tratados["Qtd_Valores_Distintos_Ativo_Emissor"] > 1).sum()) if "Qtd_Valores_Distintos_Ativo_Emissor" in ativos_tratados.columns else 0,
        })

    df_indice = pd.DataFrame(indice)
    caminho_indice = pasta_rodada / f"INDICE_REGRAS_POR_FUNDO_{data_base}_{timestamp}.xlsx"

    with pd.ExcelWriter(caminho_indice, engine="openpyxl") as writer:
        df_indice.to_excel(writer, sheet_name="Indice", index=False)

        if not df_indice.empty:
            resumo_geral = pd.DataFrame([
                {"Item": "Data_Base", "Valor": data_base},
                {"Item": "Qtd_Fundos", "Valor": len(df_indice)},
                {"Item": "Qtd_Regras_Total", "Valor": int(df_indice["Qtd_Regras"].sum())},
                {"Item": "Qtd_Ativos_Total", "Valor": int(df_indice["Qtd_Ativos"].sum())},
                {"Item": "Qtd_Regras_Backtest_Automatico", "Valor": int(df_indice["Qtd_Regras_Backtest_Automatico"].sum())},
                {"Item": "Pasta_Saida", "Valor": str(pasta_rodada)},
            ])
            resumo_geral.to_excel(writer, sheet_name="Resumo_Geral", index=False)

        abas_ajuste = {}
        for ws in writer.book.worksheets:
            if ws.title == "Indice":
                abas_ajuste[ws.title] = df_indice
            elif ws.title == "Resumo_Geral" and "resumo_geral" in locals():
                abas_ajuste[ws.title] = resumo_geral
            else:
                abas_ajuste[ws.title] = pd.DataFrame([{"aviso": ""}])

        ajustar_excel(writer, abas_ajuste)

    print()
    print("=" * 100)
    print("FINALIZADO")
    print("=" * 100)
    print("Pasta:", pasta_rodada)
    print("Índice:", caminho_indice)
    print("Arquivos por fundo:", len(df_indice))


if __name__ == "__main__":
    main()
