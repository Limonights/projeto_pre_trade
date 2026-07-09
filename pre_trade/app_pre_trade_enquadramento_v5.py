from datetime import datetime
from io import BytesIO
from pathlib import Path
import re
import sqlite3
import unicodedata

import pandas as pd
import streamlit as st


CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO_PADRAO = CORE_DIR / "banco" / "pre_trade.sqlite"
TABELA_REGRAS = "everysk_regras_consolidado"
TABELA_ATIVOS = "everysk_ativos_consolidado"
LIMIAR_ALERTA = 0.90
FOLGA_ALERTA_PP = 2.0


def normalizar(valor) -> str:
    if valor is None:
        return ""
    texto = unicodedata.normalize("NFKD", str(valor))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto.strip().lower())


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
    texto = str(valor).strip()
    if normalizar(texto) in {"", "-", "no result", "no value", "nan", "none"}:
        return None
    texto = re.sub(r"[^\d,.\-+eE]", "", texto.replace("%", ""))
    if not texto:
        return None
    if "," in texto and "." in texto:
        if texto.rfind(",") > texto.rfind("."):
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", "")
    elif "," in texto:
        texto = texto.replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return None


def moeda(valor) -> str:
    if valor is None or pd.isna(valor):
        return "-"
    return f"R$ {float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def percentual(valor) -> str:
    if valor is None or pd.isna(valor):
        return "-"
    return f"{float(valor):,.4f}%".replace(",", "X").replace(".", ",").replace("X", ".")


def achar_coluna(df: pd.DataFrame, nomes: list[str]):
    mapa = {normalizar(c): c for c in df.columns}
    for nome in nomes:
        if normalizar(nome) in mapa:
            return mapa[normalizar(nome)]
    return None


def tabela_existe(conn: sqlite3.Connection, tabela: str) -> bool:
    return conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (tabela,)
    ).fetchone() is not None


@st.cache_data(show_spinner="Carregando base de enquadramento...")
def carregar_banco(caminho: str, assinatura: int):
    del assinatura
    banco = Path(caminho)
    if not banco.exists():
        raise FileNotFoundError(f"Banco nao encontrado: {banco}")
    with sqlite3.connect(f"file:{banco}?mode=ro", uri=True) as conn:
        faltantes = [
            t for t in (TABELA_REGRAS, TABELA_ATIVOS) if not tabela_existe(conn, t)
        ]
        if faltantes:
            raise ValueError("Tabela(s) principal(is) ausente(s): " + ", ".join(faltantes))
        regras = pd.read_sql_query(f'SELECT * FROM "{TABELA_REGRAS}"', conn)
        ativos = pd.read_sql_query(f'SELECT * FROM "{TABELA_ATIVOS}"', conn)
    return regras, ativos


def preparar_ativos(df: pd.DataFrame) -> pd.DataFrame:
    base = df.copy()
    col_valor = achar_coluna(base, ["Valor $", "Valor"])
    col_pct = achar_coluna(base, ["Valor %"])
    col_exp = achar_coluna(base, ["Exposicao"])
    base["valor_financeiro_num"] = base[col_valor].map(parse_numero) if col_valor else None
    base["valor_pct_num"] = base[col_pct].map(parse_numero) if col_pct else None
    base["exposicao_pct_num"] = base[col_exp].map(parse_numero) if col_exp else None
    return base


def preparar_regras(df: pd.DataFrame) -> pd.DataFrame:
    base = df.copy()
    for coluna in ("Limite", "Valor", "Criterio"):
        real = achar_coluna(base, [coluna])
        if real is None:
            base[coluna] = None
    col_limite = achar_coluna(base, ["Limite"])
    col_valor = achar_coluna(base, ["Valor"])
    base["limite_num"] = base[col_limite].map(parse_numero)
    base["valor_atual_num"] = base[col_valor].map(parse_numero)
    return base


def filtrar_fundo(df: pd.DataFrame, data_base: str, fundo: str, cnpj: str):
    base = df.copy()
    if "Data_Base" in base:
        base = base[base["Data_Base"].astype(str) == str(data_base)]
    if cnpj and "CNPJ_Fundo" in base:
        base = base[base["CNPJ_Fundo"].astype(str) == str(cnpj)]
    elif fundo and "Fundo" in base:
        base = base[base["Fundo"].astype(str) == str(fundo)]
    return base.copy()


def menor_positivo(serie):
    numeros = pd.to_numeric(serie, errors="coerce").dropna()
    if numeros.empty:
        return None
    positivos = numeros[numeros > 0]
    if not positivos.empty:
        return float(positivos.min())
    return float(numeros.abs().min())


def consolidar_carteira_oficial(ativos_filtrados: pd.DataFrame) -> pd.DataFrame:
    """Consolida somente depois do filtro e nunca soma linhas duplicadas."""
    if ativos_filtrados.empty:
        return ativos_filtrados.copy()
    base = ativos_filtrados.copy()
    col_ativo = achar_coluna(base, ["Ativo"])
    col_emissor = achar_coluna(base, ["Emissor"])
    if not col_ativo:
        return base.drop_duplicates().copy()
    base = base[normalizar_series(base[col_ativo]) != "total"].copy()
    chaves = [
        c for c in ["Data_Base", "Fundo", "CNPJ_Fundo", col_ativo, col_emissor] if c
    ]
    if not chaves:
        return base.drop_duplicates().copy()
    valores = (
        base.groupby(chaves, dropna=False)
        .agg(
            valor_financeiro_num=("valor_financeiro_num", menor_positivo),
            valor_pct_num=("valor_pct_num", menor_positivo),
            exposicao_pct_num=("exposicao_pct_num", menor_positivo),
            Qtd_Linhas_Origem=("valor_financeiro_num", "size"),
        )
        .reset_index()
    )
    base["_ordem"] = pd.to_numeric(base["valor_financeiro_num"], errors="coerce")
    base["_ordem"] = base["_ordem"].where(base["_ordem"] > 0, float("inf"))
    cadastro = (
        base.sort_values("_ordem")
        .groupby(chaves, dropna=False)
        .head(1)
        .drop(
            columns=[
                "_ordem",
                "valor_financeiro_num",
                "valor_pct_num",
                "exposicao_pct_num",
                "Qtd_Linhas_Origem",
            ],
            errors="ignore",
        )
    )
    return cadastro.merge(valores, on=chaves, how="left").reset_index(drop=True)


def normalizar_series(serie: pd.Series) -> pd.Series:
    return serie.astype(str).map(normalizar)


def calcular_pl(ativos_brutos: pd.DataFrame) -> float:
    col_ativo = achar_coluna(ativos_brutos, ["Ativo"])
    if col_ativo:
        total = ativos_brutos[normalizar_series(ativos_brutos[col_ativo]) == "total"]
        valores = total["valor_financeiro_num"].dropna()
        if not valores.empty:
            return float(valores.iloc[0])
    return float(ativos_brutos["valor_financeiro_num"].dropna().sum())


def valor_carteira(df: pd.DataFrame, coluna: str, termo: str) -> float:
    if not coluna or not termo or df.empty:
        return 0.0
    base = df[normalizar_series(df[coluna]) == normalizar(termo)]
    if base.empty:
        return 0.0
    col_ativo = achar_coluna(base, ["Ativo"])
    if coluna == col_ativo:
        return float(menor_positivo(base["valor_financeiro_num"]) or 0.0)
    if col_ativo:
        return float(
            base.groupby(col_ativo, dropna=False)["valor_financeiro_num"]
            .apply(menor_positivo)
            .fillna(0)
            .sum()
        )
    return float(menor_positivo(base["valor_financeiro_num"]) or 0.0)


def texto_regra(row) -> str:
    campos = [
        "Resolucao",
        "Descricao",
        "Conjunto",
        "Grupo_Regra_Enquadramento",
        "Agregacao",
    ]
    partes = []
    for campo in campos:
        col = next((c for c in row.index if normalizar(c) == normalizar(campo)), None)
        partes.append(str(row.get(col, "")) if col else "")
    return normalizar(" ".join(partes))


def valor_coluna(row, nome, padrao=""):
    coluna = next((c for c in row.index if normalizar(c) == normalizar(nome)), None)
    return row.get(coluna, padrao) if coluna else padrao


def tokens(texto: str) -> set[str]:
    return {t for t in re.split(r"[^a-z0-9]+", normalizar(texto)) if t}


def termo_exato(termo: str, texto: str) -> bool:
    termo_n = normalizar(termo)
    texto_n = normalizar(texto)
    if not termo_n or termo_n in {"-", "nan", "none", "no result", "no value"}:
        return False
    if termo_n == texto_n:
        return True
    termos = tokens(termo_n)
    return bool(termos) and termos.issubset(tokens(texto_n))


def criterio_mapeado(criterio) -> bool:
    c = normalizar(criterio)
    return any(
        termo in c
        for termo in ("lessorequal", "greaterorequal", "menor", "maior", "<=", ">=", "prohibited", "proibido")
    )


def cadastro_indica_fidc_np(tipo, subtipo, classe, subclasse) -> bool:
    cadastro = normalizar(" ".join((tipo, subtipo, classe, subclasse)))
    return any(
        expressao in cadastro
        for expressao in (
            "fidc np",
            "fidc-np",
            "fic fidc np",
            "fic-fidc-np",
            "nao padronizado",
            "nao padronizados",
            "non standardized",
            "non-standardized",
        )
    )


def regra_menciona_fidc_np(texto) -> bool:
    texto_n = normalizar(texto)
    return any(
        expressao in texto_n
        for expressao in (
            "fidc np",
            "fidc-np",
            "fic fidc np",
            "fic-fidc-np",
            "nao padronizado",
            "nao padronizados",
        )
    )


def cadastro_indica_pessoa_fisica(tipo_emissor) -> bool:
    tipo_n = normalizar(tipo_emissor)
    return any(
        expressao in tipo_n
        for expressao in ("pessoa fisica", "physical person", "natural person", "individual")
    )


def regra_menciona_pessoa_fisica(texto) -> bool:
    texto_n = normalizar(texto)
    return any(
        expressao in texto_n
        for expressao in (
            "pessoa fisica",
            "pessoas fisicas",
            "physical person",
            "natural person",
        )
    )


def cadastro_indica_coe(tipo, subtipo) -> bool:
    cadastro = normalizar(" ".join((tipo, subtipo)))
    return "coe" in tokens(cadastro) or "certificado de operacoes estruturadas" in cadastro


def regra_menciona_coe(texto) -> bool:
    texto_n = normalizar(texto)
    return "coe" in tokens(texto_n) or "certificado de operacoes estruturadas" in texto_n


def regra_impactada(row, ordem):
    texto = texto_regra(row)
    agregacao = valor_coluna(row, "Agregacao", "")
    ativo = normalizar(ordem["Ativo"])
    emissor = normalizar(ordem["Emissor"])
    tipo = normalizar(ordem["Tipo Instrumento"])
    subtipo = normalizar(ordem["Subtipo Instrumento"])
    classe = normalizar(ordem["Classe Ativo"])
    subclasse = normalizar(ordem["Subclasse Ativo"])
    tipo_emissor = normalizar(ordem["Tipo Emissor"])
    publico = normalizar(ordem["Publico Alvo"])
    criterio = valor_coluna(row, "Criterio", "")
    limite = row.get("limite_num")

    if normalizar(agregacao) not in {"", "-", "nan", "none", "no result", "no value"}:
        if termo_exato(ativo, agregacao):
            return True, "Agregacao exata pelo ativo", "Maxima", "ATIVO"
        if termo_exato(emissor, agregacao):
            return True, "Agregacao exata pelo emissor", "Maxima", "EMISSOR"
        return False, "", "", ""

    if len(ativo) >= 4 and termo_exato(ativo, texto):
        return True, "Ativo citado explicitamente na regra", "Alta", "ATIVO"
    if len(emissor) >= 3 and termo_exato(emissor, texto):
        return True, "Emissor citado explicitamente na regra", "Alta", "EMISSOR"

    # Regra genérica só entra com limite comparável e compatibilidade estruturada.
    if regra_menciona_fidc_np(texto) and not cadastro_indica_fidc_np(
        tipo, subtipo, classe, subclasse
    ):
        return False, "", "", ""
    if regra_menciona_pessoa_fisica(texto) and not cadastro_indica_pessoa_fisica(
        tipo_emissor
    ):
        return False, "", "", ""
    if regra_menciona_coe(texto) and not cadastro_indica_coe(tipo, subtipo):
        return False, "", "", ""

    criterio_n = normalizar(criterio)
    if "prohibited" in criterio_n or "proibido" in criterio_n:
        return False, "", "", ""

    if not criterio_mapeado(criterio) or limite is None:
        return False, "", "", ""

    if regra_menciona_fidc_np(texto) and cadastro_indica_fidc_np(
        tipo, subtipo, classe, subclasse
    ):
        return True, "Regra de FIDC-NP comprovada pelo cadastro", "Alta", "REGRA"
    if regra_menciona_pessoa_fisica(texto) and cadastro_indica_pessoa_fisica(
        tipo_emissor
    ):
        return True, "Regra de pessoa fisica comprovada pelo tipo de emissor", "Alta", "REGRA"
    if regra_menciona_coe(texto) and cadastro_indica_coe(tipo, subtipo):
        return True, "Regra de COE comprovada pelo tipo ou subtipo", "Alta", "REGRA"

    if any(t in texto for t in ("concentracao por emissor", "limite por emissor", "por emissor")):
        if cadastro_preenchido(ordem["Emissor"]) and cadastro_preenchido(ordem["Tipo Emissor"]):
            return True, "Regra explicita de concentracao por emissor", "Alta", "EMISSOR"

    ativo_fidc = (
        "fidc" in subtipo
        or "direitos creditorios" in subtipo
        or ("fund" in tipo and "private fixed income" in subclasse)
    )
    regra_fidc_especifica = any(
        frase in texto
        for frase in (
            "fundo de investimento em direitos creditorios",
            "fundos de investimento em direitos creditorios",
            "cota de fidc",
            "cotas de fidc",
            "direitos creditorios",
        )
    )
    if ativo_fidc and regra_fidc_especifica:
        return True, "Regra especifica de FIDC compativel com subtipo e subclasse", "Alta", "REGRA"

    ativo_credito_privado = (
        "private fixed income" in subclasse
        or "credito privado" in subclasse
        or "private fixed income" in classe
    )
    if ativo_credito_privado and any(
        frase in texto for frase in ("credito privado", "renda fixa privada")
    ):
        return True, "Regra de credito privado compativel com a subclasse", "Alta", "REGRA"

    ativo_debenture = "debenture" in subtipo
    if ativo_debenture and any(t in texto for t in ("debenture", "debentures")):
        return True, "Regra de debenture compativel com o subtipo", "Alta", "REGRA"

    ativo_acao = any(t in " ".join((tipo, subtipo, classe, subclasse)) for t in ("equity", "stock", "acao"))
    if ativo_acao and any(t in texto for t in ("renda variavel", "acoes", "bdr")):
        return True, "Regra de renda variavel compativel com o cadastro", "Alta", "REGRA"

    # Público-alvo e tipo de emissor só geram match quando a regra os declara.
    if publico and publico not in {"-", "nan", "none"} and publico in texto:
        return True, "Regra compativel com o publico-alvo do ativo", "Alta", "REGRA"
    tipo_emissor_generico = any(
        termo in tipo_emissor for termo in ("fundo", "fund", "fidc")
    )
    if (
        tipo_emissor
        and tipo_emissor not in {"-", "nan", "none"}
        and not tipo_emissor_generico
        and tipo_emissor in texto
    ):
        return True, "Regra compativel com o tipo de emissor", "Alta", "REGRA"

    return False, "", "", ""


def status_enquadramento(criterio, limite, valor):
    c = normalizar(criterio)
    if valor is None:
        return "INDETERMINADO"
    if "prohibited" in c or "proibido" in c:
        return "DESENQUADRADO" if abs(valor) > 1e-9 else "ENQUADRADO"
    if limite is None:
        return "INDETERMINADO"
    if any(t in c for t in ("lessorequal", "menor", "<=")):
        return "ENQUADRADO" if valor <= limite + 1e-9 else "DESENQUADRADO"
    if any(t in c for t in ("greaterorequal", "maior", ">=")):
        return "ENQUADRADO" if valor >= limite - 1e-9 else "DESENQUADRADO"
    return "INDETERMINADO"


def distancia_limite(criterio, limite, valor):
    if valor is None:
        return None
    c = normalizar(criterio)
    if "prohibited" in c or "proibido" in c:
        return -abs(valor)
    if limite is None:
        return None
    if any(t in c for t in ("lessorequal", "menor", "<=")):
        return limite - valor
    if any(t in c for t in ("greaterorequal", "maior", ">=")):
        return valor - limite
    return None


def efeito_ordem(status_atual, status_pos, distancia_atual, distancia_pos, delta):
    if delta is None or abs(delta) <= 1e-9:
        return "NEUTRO"
    if status_atual == "DESENQUADRADO" and status_pos == "ENQUADRADO":
        return "REENQUADRA"
    if status_atual == "ENQUADRADO" and status_pos == "DESENQUADRADO":
        return "DESENQUADRA"
    if status_atual == "DESENQUADRADO" and status_pos == "DESENQUADRADO":
        if distancia_atual is not None and distancia_pos is not None:
            if distancia_pos > distancia_atual + 1e-9:
                return "MELHORA MAS AINDA DESENQUADRADO"
            if distancia_pos < distancia_atual - 1e-9:
                return "PIORA DESENQUADRAMENTO"
        return "NEUTRO"
    if status_atual == "ENQUADRADO" and status_pos == "ENQUADRADO":
        return "OK"
    return "NEUTRO"


def decisao_regra(efeito, status_atual, status_pos):
    if efeito in {"DESENQUADRA", "PIORA DESENQUADRAMENTO"}:
        return "REPROVADO"
    if efeito == "MELHORA MAS AINDA DESENQUADRADO":
        return "ALERTA / MELHORA"
    if efeito == "REENQUADRA":
        return "OK / REENQUADRA"
    if efeito == "OK":
        return "OK"
    if status_pos == "DESENQUADRADO":
        return "ALERTA / DESENQUADRAMENTO PRE-EXISTENTE"
    if status_atual == "INDETERMINADO" or status_pos == "INDETERMINADO":
        return "ALERTA / REGRA INDETERMINADA"
    return "OK / NEUTRO"


def simular(regras, carteira, ordem, pl):
    linhas = []
    ajuste = ordem["Valor Ordem Ajustado"]
    pl_pos = pl
    col_ativo = achar_coluna(carteira, ["Ativo"])
    col_emissor = achar_coluna(carteira, ["Emissor"])
    for _, row in regras.iterrows():
        impacta, motivo, confianca, tipo = regra_impactada(row, ordem)
        if not impacta:
            continue
        if tipo == "ATIVO":
            base_fin = valor_carteira(carteira, col_ativo, ordem["Ativo"])
        elif tipo == "EMISSOR":
            base_fin = valor_carteira(carteira, col_emissor, ordem["Emissor"])
        else:
            base_fin = None

        atual_calculado = base_fin / pl * 100 if base_fin is not None and pl else None
        atual_oficial = row.get("valor_atual_num")
        atual = atual_oficial if atual_oficial is not None else atual_calculado
        delta_ordem_bruto = ajuste / pl * 100 if pl else None
        pos = (
            max(atual + delta_ordem_bruto, 0.0)
            if atual is not None and delta_ordem_bruto is not None
            else None
        )
        delta = pos - atual if atual is not None and pos is not None else None
        criterio = valor_coluna(row, "Criterio", "")
        limite = row.get("limite_num")
        status_atual = status_enquadramento(criterio, limite, atual)
        status_pos = status_enquadramento(criterio, limite, pos)
        distancia_atual = distancia_limite(criterio, limite, atual)
        distancia_pos = distancia_limite(criterio, limite, pos)
        efeito = efeito_ordem(status_atual, status_pos, distancia_atual, distancia_pos, delta)
        decisao = decisao_regra(efeito, status_atual, status_pos)
        item = row.to_dict()
        item.update(
            {
                "Motivo_Impacto": motivo,
                "Confianca_Match": confianca,
                "Tipo_Calculo": tipo,
                "Valor_Base_Financeiro": base_fin,
                "Exposicao_Atual_Calculada_pct": atual_calculado,
                "Valor_Atual_Regra": atual,
                "Valor_Pos_Trade": pos,
                "Status_Atual": status_atual,
                "Status_Pos_Trade": status_pos,
                "Efeito_Ordem": efeito,
                "Distancia_Limite_Atual": distancia_atual,
                "Distancia_Limite_Pos_Trade": distancia_pos,
                "Delta_pp": delta,
                "Delta_Ordem_Bruto_pp": delta_ordem_bruto,
                "Decisao_Regra": decisao,
                "PL_Atual": pl,
                "PL_Pos_Trade_Estimado": pl_pos,
            }
        )
        linhas.append(item)
    if not linhas:
        return pd.DataFrame()
    resultado = pd.DataFrame(linhas)
    prioridade = {
        "REPROVADO": 1,
        "ALERTA / MELHORA": 2,
        "ALERTA / DESENQUADRAMENTO PRE-EXISTENTE": 3,
        "ALERTA / REGRA INDETERMINADA": 4,
        "OK / REENQUADRA": 5,
        "OK": 6,
        "OK / NEUTRO": 7,
    }
    resultado["_ordem"] = resultado["Decisao_Regra"].map(prioridade).fillna(9)
    return resultado.sort_values("_ordem").drop(columns="_ordem").reset_index(drop=True)


def decisao_final(resultado):
    if resultado.empty:
        return "SEM REGRA IMPACTADA"
    decisoes = set(resultado["Decisao_Regra"].astype(str))
    if "REPROVADO" in decisoes:
        return "REPROVADO"
    if "ALERTA / MELHORA" in decisoes:
        return "ALERTA / MELHORA"
    if any(d.startswith("ALERTA") for d in decisoes):
        return "ALERTA"
    if "OK / REENQUADRA" in decisoes:
        return "OK / REENQUADRA"
    return "OK"


def excel_evidencia(resumo, resultado, ativo, carteira, regras):
    if resultado.empty:
        resultado = pd.DataFrame(
            [
                {
                    "Aviso": "Nenhuma regra impactada.",
                    "Status_Atual": None,
                    "Status_Pos_Trade": None,
                    "Efeito_Ordem": None,
                    "Distancia_Limite_Atual": None,
                    "Distancia_Limite_Pos_Trade": None,
                    "Delta_pp": None,
                    "Decisao_Regra": None,
                }
            ]
        )
    output = BytesIO()
    abas = {
        "Resumo_Final": resumo,
        "Resultado_Simulacao": resultado,
        "Ativo_Selecionado": ativo,
        "Ativos_Fundo": carteira,
        "Regras_Base": regras,
    }
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for nome, df in abas.items():
            df.to_excel(writer, sheet_name=nome, index=False)
            ws = writer.sheets[nome]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for i, coluna in enumerate(df.columns, 1):
                tamanhos = df[coluna].astype(str).map(len).head(1000).tolist()
                ws.column_dimensions[ws.cell(1, i).column_letter].width = min(
                    max([len(str(coluna)) + 2, 12] + [x + 2 for x in tamanhos]), 70
                )
                ws.cell(1, i).font = ws.cell(1, i).font.copy(bold=True)
    return output.getvalue()


def valor_linha(row, nomes, padrao=""):
    for nome in nomes:
        col = next((c for c in row.index if normalizar(c) == normalizar(nome)), None)
        if col:
            valor = row.get(col)
            return padrao if pd.isna(valor) else str(valor)
    return padrao


def cadastro_preenchido(valor) -> bool:
    return normalizar(valor) not in {"", "-", "nan", "none", "no result", "no value"}


def card(titulo, valor, classe=""):
    st.markdown(
        f'<div class="card {classe}"><div class="label">{titulo}</div>'
        f'<div class="value">{valor}</div></div>',
        unsafe_allow_html=True,
    )


st.set_page_config(page_title="Pre-Trade Enquadramento v5", layout="wide")
st.markdown(
    """
    <style>
    .block-container{max-width:1500px;padding-top:1.5rem}
    .card{background:white;border:1px solid #dfe5ec;border-radius:14px;padding:15px;
          min-height:92px;overflow-wrap:anywhere;box-shadow:0 5px 18px rgba(15,23,42,.05)}
    .card .label{color:#667085;font-size:.78rem;font-weight:700;text-transform:uppercase}
    .card .value{color:#101828;font-size:1.35rem;font-weight:800;margin-top:8px;line-height:1.2}
    .ok{border-left:7px solid #16a34a}.alerta{border-left:7px solid #f59e0b}
    .reprovado{border-left:7px solid #dc2626}.sem-regra{border-left:7px solid #64748b}
    div[data-testid="stDataFrame"]{border:1px solid #dfe5ec;border-radius:12px}
    </style>
    """,
    unsafe_allow_html=True,
)
st.title("Pre-Trade | Enquadramento Everysk v5")
st.caption("Simulacao de compliance com analise de reenquadramento e PL constante.")

with st.sidebar:
    st.header("Base")
    caminho_banco = st.text_input("Banco SQLite", str(BANCO_PADRAO))
    if st.button("Atualizar base", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

banco = Path(caminho_banco)
if not banco.exists():
    st.error(f"Banco nao encontrado: {banco}")
    st.stop()

try:
    regras_raw, ativos_raw = carregar_banco(caminho_banco, banco.stat().st_mtime_ns)
except Exception as erro:
    st.error(f"Falha ao carregar a base: {erro}")
    st.stop()

regras = preparar_regras(regras_raw)
ativos = preparar_ativos(ativos_raw)
if "Data_Base" not in regras.columns:
    st.error("A tabela de regras nao possui a coluna Data_Base.")
    st.stop()

datas = sorted(regras["Data_Base"].dropna().astype(str).unique())
if not datas:
    st.error("Nao ha datas-base na tabela de regras.")
    st.stop()

c1, c2, c3 = st.columns([1, 2, 1])
data_base = c1.selectbox("Data-base", datas, index=len(datas) - 1)
cols_fundo = [c for c in ("Fundo", "CNPJ_Fundo") if c in regras.columns]
fundos = (
    regras[regras["Data_Base"].astype(str) == data_base][cols_fundo]
    .drop_duplicates()
    .sort_values(cols_fundo)
)
if fundos.empty:
    st.error("Nao ha fundos para a data-base selecionada.")
    st.stop()
fundos["label"] = fundos.apply(
    lambda r: f"{r.get('Fundo', '')} | {r.get('CNPJ_Fundo', '')}", axis=1
)
label_fundo = c2.selectbox("Fundo", fundos["label"].tolist())
linha_fundo = fundos[fundos["label"] == label_fundo].iloc[0]
fundo = str(linha_fundo.get("Fundo", ""))
cnpj = str(linha_fundo.get("CNPJ_Fundo", ""))

regras_fundo = filtrar_fundo(regras, data_base, fundo, cnpj)
ativos_fundo_raw = filtrar_fundo(ativos, data_base, fundo, cnpj)
if regras_fundo.empty:
    st.warning("Nao ha regras para a data/fundo selecionados.")
if ativos_fundo_raw.empty:
    st.error("Nao ha ativos para a data/fundo selecionados.")
    st.stop()

pl = calcular_pl(ativos_fundo_raw)
carteira = consolidar_carteira_oficial(ativos_fundo_raw)
if carteira.empty:
    st.error("A base do fundo nao possui ativos selecionaveis.")
    st.stop()
c3.metric("PL estimado", moeda(pl))

col_ativo = achar_coluna(carteira, ["Ativo"])
col_emissor = achar_coluna(carteira, ["Emissor"])
carteira["label"] = carteira.apply(
    lambda r: f"{r.get(col_ativo, '')} | {r.get(col_emissor, '')} | {moeda(r.get('valor_financeiro_num'))}",
    axis=1,
)
filtro = st.text_input("Filtrar ativo")
opcoes = carteira[
    carteira["label"].map(normalizar).str.contains(normalizar(filtro), na=False)
] if filtro else carteira
if opcoes.empty:
    st.warning("Nenhum ativo encontrado para o filtro informado.")
    st.stop()
label_ativo = st.selectbox("Ativo da carteira oficial", opcoes["label"].tolist())
ativo_row = opcoes[opcoes["label"] == label_ativo].iloc[0]

ordem = {
    "Ativo": str(ativo_row.get(col_ativo, "")),
    "Emissor": valor_linha(ativo_row, ["Emissor"]),
    "Tipo Instrumento": valor_linha(ativo_row, ["Tipo Instrumento"]),
    "Subtipo Instrumento": valor_linha(ativo_row, ["Subtipo Instrumento"]),
    "Classe Ativo": valor_linha(ativo_row, ["Classe Ativo"]),
    "Subclasse Ativo": valor_linha(ativo_row, ["Subclasse Ativo"]),
    "Tipo Emissor": valor_linha(ativo_row, ["Tipo Emissor"]),
    "Publico Alvo": valor_linha(ativo_row, ["Publico Alvo"]),
}
cadastro_minimo = all(
    cadastro_preenchido(ordem[campo])
    for campo in ("Ativo", "Emissor", "Tipo Instrumento")
)
if not cadastro_minimo:
    st.warning("O ativo selecionado nao possui cadastro suficiente: Ativo, Emissor e Tipo Instrumento sao obrigatorios.")

o1, o2 = st.columns(2)
operacao = o1.selectbox("Operacao", ["Compra", "Venda"])
valor_ordem = o2.number_input("Valor financeiro da ordem", min_value=0.0, value=1_000_000.0, step=100_000.0)
ajuste = valor_ordem if operacao == "Compra" else -valor_ordem
valor_atual = float(ativo_row.get("valor_financeiro_num") or 0.0)
valor_pos = valor_atual + ajuste
impacto = ajuste / pl * 100 if pl else None

if "resultado_v5" not in st.session_state:
    st.session_state.resultado_v5 = None
if st.button("Simular enquadramento", type="primary", use_container_width=True, disabled=not cadastro_minimo):
    ordem.update(
        {
            "Operacao": operacao,
            "Valor Ordem": valor_ordem,
            "Valor Ordem Ajustado": ajuste,
        }
    )
    st.session_state.resultado_v5 = simular(regras_fundo, carteira, ordem, pl)

resultado = st.session_state.resultado_v5
decisao = decisao_final(resultado) if resultado is not None else "AGUARDANDO SIMULACAO"

aba_resumo, aba_regras, aba_ativo, aba_base, aba_diag = st.tabs(
    ["Resumo", "Regras impactadas", "Ativo selecionado", "Base do fundo", "Diagnostico"]
)

with aba_resumo:
    cards = st.columns(4)
    itens = [
        ("Data-base", data_base),
        ("Fundo", fundo),
        ("CNPJ", cnpj),
        ("PL estimado", moeda(pl)),
        ("PL pos-trade", moeda(pl)),
        ("Ativo", ordem["Ativo"]),
        ("Emissor", ordem["Emissor"]),
        ("Tipo instrumento", ordem["Tipo Instrumento"]),
        ("Valor atual", moeda(valor_atual)),
        ("Valor da ordem", moeda(valor_ordem)),
        ("Valor pos-trade", moeda(valor_pos)),
        ("Impacto no PL", percentual(impacto)),
        ("Decisao final", decisao),
    ]
    for i, (titulo, valor) in enumerate(itens):
        with cards[i % 4]:
            classe = normalizar(decisao).replace(" ", "-") if titulo == "Decisao final" else ""
            card(titulo, str(valor), classe)
            st.write("")
    if resultado is not None:
        resumo = pd.DataFrame(
            [
                {
                    "Data_Base": data_base,
                    "Fundo": fundo,
                    "CNPJ_Fundo": cnpj,
                    "PL_Estimado": pl,
                    "PL_Pos_Trade": pl,
                    **ordem,
                    "Valor_Atual_Carteira": valor_atual,
                    "Valor_Pos_Trade": valor_pos,
                    "Impacto_PL_pct": impacto,
                    "Qtd_Regras_Impactadas": len(resultado),
                    "Decisao_Final": decisao,
                }
            ]
        )
        nome = (
            f"simulacao_enquadramento_{data_base}_"
            f"{re.sub(r'[^A-Za-z0-9_]+', '_', fundo)[:35]}_"
            f"{re.sub(r'[^A-Za-z0-9_]+', '_', ordem['Ativo'])[:25]}_"
            f"{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        )
        st.download_button(
            "Baixar Excel de evidencia",
            excel_evidencia(
                resumo,
                resultado,
                pd.DataFrame([ativo_row.drop(labels=["label"], errors="ignore")]),
                carteira.drop(columns="label", errors="ignore"),
                regras_fundo,
            ),
            nome,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

with aba_regras:
    if resultado is None:
        st.info("Execute a simulacao para visualizar as regras impactadas.")
    elif resultado.empty:
        st.info("SEM REGRA IMPACTADA")
    else:
        st.dataframe(resultado, use_container_width=True, hide_index=True, height=520)

with aba_ativo:
    st.dataframe(
        pd.DataFrame([ativo_row.drop(labels=["label"], errors="ignore")]),
        use_container_width=True,
        hide_index=True,
    )

with aba_base:
    st.subheader("Carteira oficial tratada")
    st.dataframe(carteira.drop(columns="label", errors="ignore"), use_container_width=True, hide_index=True)
    st.subheader("Regras da data/fundo")
    st.dataframe(regras_fundo, use_container_width=True, hide_index=True)

with aba_diag:
    antes = len(ativos_fundo_raw[normalizar_series(ativos_fundo_raw[col_ativo]) != "total"])
    depois = len(carteira)
    diagnostico = pd.DataFrame(
        [
            {"Item": "Linhas de regras carregadas no banco", "Valor": len(regras_raw)},
            {"Item": "Linhas de ativos carregadas no banco", "Valor": len(ativos_raw)},
            {"Item": "Regras da data/fundo", "Valor": len(regras_fundo)},
            {"Item": "Ativos brutos da data/fundo", "Valor": len(ativos_fundo_raw)},
            {"Item": "Ativos antes da consolidacao (sem Total)", "Valor": antes},
            {"Item": "Ativos oficiais apos consolidacao", "Valor": depois},
            {"Item": "Linhas removidas por duplicidade", "Valor": max(antes - depois, 0)},
            {"Item": "Cadastro do ativo suficiente", "Valor": "Sim" if cadastro_minimo else "Nao"},
        ]
    )
    st.dataframe(diagnostico, use_container_width=True, hide_index=True)
    st.caption("Regra anti-dobra: filtro Data_Base/Fundo/CNPJ primeiro; depois, menor valor positivo por Ativo/Emissor.")
    if ordem["Ativo"].upper() == "VAMO22" and fundo == "ARTESANAL_PREV_FIM":
        bruto = ativos_fundo_raw[normalizar_series(ativos_fundo_raw[col_ativo]) == "vamo22"]
        oficial = carteira[normalizar_series(carteira[col_ativo]) == "vamo22"]
        st.write(f"VAMO22 bruto: {len(bruto)} linha(s) | oficial: {len(oficial)} linha(s)")
        st.dataframe(oficial.drop(columns="label", errors="ignore"), use_container_width=True, hide_index=True)
