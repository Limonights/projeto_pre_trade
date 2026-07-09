from pathlib import Path
from datetime import datetime
import sqlite3
import re
from typing import Any

import pandas as pd


# =============================================================================
# PROJETO PRÉ-TRADE
# SCRIPT 08 - MOTOR DE RISCO PRÉ-TRADE
# =============================================================================
# Objetivo:
# - Ler a carteira consolidada do Everysk no SQLite;
# - Montar a carteira oficial sem dobrar posições repetidas do Compliance;
# - Simular uma ordem de compra/venda;
# - Calcular indicadores de risco pré e pós-trade;
# - Usar dados reais do Everysk se existirem em tabelas de risco;
# - Caso ainda não existam tabelas de risco, usar proxies conservadores por classe/tipo;
# - Gerar um Excel de evidência para validação.
#
# Caminho sugerido:
# X:\Projeto_Pre_Trade\pre_trade\08_motor_risco_pre_trade.py
#
# Rodar:
# python X:\Projeto_Pre_Trade\pre_trade\08_motor_risco_pre_trade.py
# =============================================================================


CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"
PASTA_SAIDA = CORE_DIR / "saida" / "validacoes"

TABELA_ATIVOS = "everysk_ativos_consolidado"
TABELA_RISCO_RESUMO = "everysk_risco_resumo"
TABELA_RISCO_COMPONENTES = "everysk_risco_componentes"

PASTA_SAIDA.mkdir(parents=True, exist_ok=True)


LIMITES_PADRAO = {
    "var_pct_pl_max": 5.00,
    "aumento_var_pp_alerta": 0.25,
    "aumento_var_pp_reprovado": 0.75,
    "concentracao_emissor_max": 20.00,
    "concentracao_ativo_max": 25.00,
    "aumento_concentracao_pp_alerta": 2.00,
    "duration_max": 5.00,
    "aumento_duration_alerta": 0.50,
    "credito_privado_max": 80.00,
    "iliquido_max": 30.00,
}

FATORES_VAR_PROXY = {
    "government_bond": 2.0,
    "public_fixed_income": 2.0,
    "corporate_bond": 8.0,
    "debenture": 8.0,
    "fidc": 10.0,
    "fundo": 12.0,
    "equity": 25.0,
    "stock": 25.0,
    "fii": 18.0,
    "fip": 22.0,
    "caixa": 0.2,
    "repo": 0.5,
    "outros": 10.0,
}

DURATION_PROXY = {
    "government_bond": 2.0,
    "public_fixed_income": 2.0,
    "corporate_bond": 3.5,
    "debenture": 3.5,
    "fidc": 2.5,
    "fundo": 2.0,
    "equity": 0.0,
    "stock": 0.0,
    "fii": 0.0,
    "fip": 0.0,
    "caixa": 0.0,
    "repo": 0.1,
    "outros": 1.0,
}


def normalizar_texto(txt: Any) -> str:
    if txt is None:
        return ""

    txt = str(txt).strip().lower()
    trocas = {"ç": "c", "ã": "a", "á": "a", "à": "a", "â": "a", "é": "e", "ê": "e", "í": "i", "ó": "o", "ô": "o", "õ": "o", "ú": "u"}
    for antigo, novo in trocas.items():
        txt = txt.replace(antigo, novo)
    return re.sub(r"\s+", " ", txt)


def limpar_cnpj(txt: Any) -> str:
    if txt is None:
        return ""
    return re.sub(r"\D", "", str(txt))


def parse_numero(valor: Any):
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
    if not txt or txt.lower() in ["-", "no result", "no value", "nan", "none"]:
        return None

    txt = txt.replace("%", "").replace("R$", "").replace("$", "").strip()
    txt = re.sub(r"[^\d,\.\-\+eE]", "", txt)
    if not txt:
        return None

    if "," in txt and "." in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")

    try:
        return float(txt)
    except Exception:
        return None


def formatar_moeda(valor: Any) -> str:
    if valor is None or pd.isna(valor):
        return "-"
    return f"R$ {float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def formatar_pct(valor: Any) -> str:
    if valor is None or pd.isna(valor):
        return "-"
    return f"{float(valor):,.4f}%".replace(",", "X").replace(".", ",").replace("X", ".")


def encontrar_coluna(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    mapa = {normalizar_texto(c): c for c in df.columns}
    for candidato in candidatos:
        chave = normalizar_texto(candidato)
        if chave in mapa:
            return mapa[chave]
    return None


def tabela_existe(conn: sqlite3.Connection, tabela: str) -> bool:
    cur = conn.execute("SELECT name FROM sqlite_master WHERE type = 'table' AND name = ?", (tabela,))
    return cur.fetchone() is not None


def preparar_colunas_ativos(ativos: pd.DataFrame) -> pd.DataFrame:
    base = ativos.copy()
    col_valor = encontrar_coluna(base, ["Valor $", "Valor", "Valor_$_", "valor $"])
    col_exposicao = encontrar_coluna(base, ["Exposição", "Exposicao"])
    col_valor_pct = encontrar_coluna(base, ["Valor %", "Valor_%"])
    base["valor_financeiro_num"] = base[col_valor].map(parse_numero) if col_valor else None
    base["exposicao_pct_num"] = base[col_exposicao].map(parse_numero) if col_exposicao else None
    base["valor_pct_num"] = base[col_valor_pct].map(parse_numero) if col_valor_pct else None
    return base


def preparar_colunas_risco(df: pd.DataFrame) -> pd.DataFrame:
    base = df.copy()
    for col in base.columns:
        col_n = normalizar_texto(col)
        if any(x in col_n for x in ["var", "duration", "vol", "stress", "liquidez", "pl", "valor", "peso", "pct", "%"]):
            nova = f"{col}_num"
            if nova not in base.columns:
                base[nova] = base[col].map(parse_numero)
    return base


def ler_tabela(conn: sqlite3.Connection, tabela: str) -> pd.DataFrame:
    if not tabela_existe(conn, tabela):
        return pd.DataFrame()
    return pd.read_sql_query(f'SELECT * FROM "{tabela}"', conn)


def carregar_base_ativos(caminho_banco: Path | str = BANCO) -> pd.DataFrame:
    caminho_banco = Path(caminho_banco)
    if not caminho_banco.exists():
        raise FileNotFoundError(f"Banco não encontrado: {caminho_banco}")
    with sqlite3.connect(caminho_banco) as conn:
        if not tabela_existe(conn, TABELA_ATIVOS):
            raise ValueError(f"Tabela não encontrada: {TABELA_ATIVOS}")
        ativos = pd.read_sql_query(f'SELECT * FROM "{TABELA_ATIVOS}"', conn)
    return preparar_colunas_ativos(ativos)


def carregar_tabelas_risco(caminho_banco: Path | str = BANCO) -> tuple[pd.DataFrame, pd.DataFrame]:
    caminho_banco = Path(caminho_banco)
    with sqlite3.connect(caminho_banco) as conn:
        resumo = ler_tabela(conn, TABELA_RISCO_RESUMO)
        componentes = ler_tabela(conn, TABELA_RISCO_COMPONENTES)
    if not resumo.empty:
        resumo = preparar_colunas_risco(resumo)
    if not componentes.empty:
        componentes = preparar_colunas_risco(componentes)
    return resumo, componentes


def menor_positivo_serie(serie: pd.Series):
    nums = pd.to_numeric(serie, errors="coerce").dropna()
    if nums.empty:
        return None
    positivos = nums[nums > 0]
    if not positivos.empty:
        return float(positivos.min())
    return float(nums.abs().min())


def filtrar_por_fundo(df: pd.DataFrame, data_base: str, fundo: str, cnpj_fundo: str = "") -> pd.DataFrame:
    base = df.copy()
    if "Data_Base" in base.columns:
        base = base[base["Data_Base"].astype(str) == str(data_base)]
    if cnpj_fundo and "CNPJ_Fundo" in base.columns:
        base = base[base["CNPJ_Fundo"].astype(str).map(limpar_cnpj) == limpar_cnpj(cnpj_fundo)]
    elif fundo and "Fundo" in base.columns:
        base = base[base["Fundo"].astype(str) == str(fundo)]
    return base.copy()


def montar_carteira_oficial_sem_dobrar(ativos_fundo_raw: pd.DataFrame) -> pd.DataFrame:
    if ativos_fundo_raw.empty:
        return ativos_fundo_raw.copy()
    base = preparar_colunas_ativos(ativos_fundo_raw)
    col_ativo = encontrar_coluna(base, ["Ativo"])
    col_emissor = encontrar_coluna(base, ["Emissor"])
    if not col_ativo:
        return base
    base = base[base[col_ativo].astype(str).str.strip().str.lower() != "total"].copy()
    if base.empty:
        return base
    if not col_emissor:
        col_emissor = "__emissor_dummy__"
        base[col_emissor] = ""
    grupo = [col_ativo, col_emissor]
    valores = (
        base.groupby(grupo, dropna=False)
        .agg(
            valor_financeiro_num=("valor_financeiro_num", menor_positivo_serie),
            valor_pct_num=("valor_pct_num", menor_positivo_serie),
            exposicao_pct_num=("exposicao_pct_num", menor_positivo_serie),
            Qtd_Linhas_Origem=("valor_financeiro_num", "size"),
        )
        .reset_index()
    )
    base["_ordem_valor"] = pd.to_numeric(base["valor_financeiro_num"], errors="coerce")
    base["_ordem_valor"] = base["_ordem_valor"].where(base["_ordem_valor"] > 0, float("inf"))
    idx = base.sort_values("_ordem_valor", ascending=True, na_position="last").groupby(grupo, dropna=False).head(1).index
    cadastro = base.loc[idx].copy()
    cadastro = cadastro.drop(columns=["valor_financeiro_num", "valor_pct_num", "exposicao_pct_num", "Qtd_Linhas_Origem", "_ordem_valor"], errors="ignore")
    oficial = cadastro.merge(valores, on=grupo, how="left")
    oficial["Valor_Carteira_Atual"] = oficial["valor_financeiro_num"]
    return oficial.drop(columns=["__emissor_dummy__"], errors="ignore").reset_index(drop=True)


def calcular_pl_estimado(ativos_fundo_raw: pd.DataFrame) -> float:
    base = preparar_colunas_ativos(ativos_fundo_raw)
    if "valor_financeiro_num" not in base.columns:
        return 0.0
    col_ativo = encontrar_coluna(base, ["Ativo"])
    if col_ativo:
        total = base[base[col_ativo].astype(str).str.strip().str.lower() == "total"]
        if not total.empty:
            valores = total["valor_financeiro_num"].dropna()
            if not valores.empty:
                return float(valores.iloc[0])
    return float(base["valor_financeiro_num"].dropna().sum())


def classificar_bucket_risco(row: pd.Series) -> str:
    texto = normalizar_texto(" ".join([
        str(row.get("Tipo Instrumento", row.get("Tipo_Instrumento", ""))),
        str(row.get("Subtipo Instrumento", row.get("Subtipo_Instrumento", ""))),
        str(row.get("Classe Ativo", row.get("Classe_Ativo", ""))),
        str(row.get("Subclasse Ativo", row.get("Subclasse_Ativo", ""))),
        str(row.get("Ativo", "")),
    ]))
    if any(x in texto for x in ["caixa", "cash"]): return "caixa"
    if any(x in texto for x in ["repo", "compromissada"]): return "repo"
    if any(x in texto for x in ["government bond", "public fixed income", "tesouro", "lft", "ntn", "ltn"]): return "government_bond"
    if any(x in texto for x in ["debenture", "debênture"]): return "debenture"
    if "corporate bond" in texto: return "corporate_bond"
    if "fidc" in texto: return "fidc"
    if any(x in texto for x in ["fii", "real estate fund"]): return "fii"
    if "fip" in texto: return "fip"
    if any(x in texto for x in ["equity", "stock", "acao", "ações", "acoes"]): return "equity"
    if any(x in texto for x in ["fund", "fundo"]): return "fundo"
    if "private fixed income" in texto or "fixed income" in texto: return "corporate_bond"
    return "outros"


def obter_duration_ativo(row: pd.Series) -> float:
    for candidato in ["Duration", "duration", "Duração", "Duracao", "duration_num"]:
        if candidato in row.index:
            valor = parse_numero(row.get(candidato))
            if valor is not None:
                return float(valor)
    return float(DURATION_PROXY.get(classificar_bucket_risco(row), DURATION_PROXY["outros"]))


def obter_fator_var_ativo(row: pd.Series) -> float:
    for candidato in ["VaR_Marginal", "VAR_Marginal", "VaR Marginal", "VAR Marginal", "var_marginal", "var_marginal_num", "VaR_Unitario", "VaR Unitario"]:
        if candidato in row.index:
            valor = parse_numero(row.get(candidato))
            if valor is not None:
                return float(valor)
    return float(FATORES_VAR_PROXY.get(classificar_bucket_risco(row), FATORES_VAR_PROXY["outros"]))


def ativo_eh_credito_privado(row: pd.Series) -> bool:
    texto = normalizar_texto(" ".join([
        str(row.get("Tipo Instrumento", row.get("Tipo_Instrumento", ""))),
        str(row.get("Subtipo Instrumento", row.get("Subtipo_Instrumento", ""))),
        str(row.get("Classe Ativo", row.get("Classe_Ativo", ""))),
        str(row.get("Subclasse Ativo", row.get("Subclasse_Ativo", ""))),
    ]))
    return any(x in texto for x in ["private fixed income", "corporate bond", "debenture", "debênture", "fidc"])


def ativo_eh_iliquido(row: pd.Series) -> bool:
    texto = normalizar_texto(" ".join([
        str(row.get("Liquidez", "")), str(row.get("Prazo Liquidez", "")),
        str(row.get("Tipo Instrumento", row.get("Tipo_Instrumento", ""))),
        str(row.get("Subtipo Instrumento", row.get("Subtipo_Instrumento", ""))),
        str(row.get("Ativo", "")),
    ]))
    if any(x in texto for x in ["d0", "d+0", "d1", "d+1", "liquido", "líquido"]): return False
    if any(x in texto for x in ["d30", "d+30", "d60", "d+60", "d90", "d+90", "sem liquidez", "illiquid"]): return True
    return classificar_bucket_risco(row) in ["fidc", "fip", "fii"]


def calcular_indicadores_carteira(carteira: pd.DataFrame, pl: float, risco_resumo_fundo: pd.DataFrame | None = None) -> dict:
    if carteira.empty or not pl:
        return {"PL": pl, "VaR_pct_PL": 0.0, "Fonte_VaR": "sem_dados", "Duration": 0.0, "Concentracao_Maior_Ativo_pct": 0.0, "Concentracao_Maior_Emissor_pct": 0.0, "Credito_Privado_pct": 0.0, "Iliquido_pct": 0.0, "Qtd_Ativos": 0}
    base = carteira.copy()
    base["valor_financeiro_num"] = pd.to_numeric(base["valor_financeiro_num"], errors="coerce").fillna(0.0)
    base["peso_pl_pct"] = base["valor_financeiro_num"] / pl * 100
    base["bucket_risco"] = base.apply(classificar_bucket_risco, axis=1)
    base["duration_ativo"] = base.apply(obter_duration_ativo, axis=1)
    base["fator_var_proxy"] = base.apply(obter_fator_var_ativo, axis=1)
    base["var_proxy_pct_pl"] = base["peso_pl_pct"].abs() * base["fator_var_proxy"] / 100
    base["credito_privado"] = base.apply(ativo_eh_credito_privado, axis=1)
    base["iliquido"] = base.apply(ativo_eh_iliquido, axis=1)
    var_pct_pl = float(base["var_proxy_pct_pl"].sum())
    fonte_var = "proxy_classe_ativo"
    if risco_resumo_fundo is not None and not risco_resumo_fundo.empty:
        col_var = encontrar_coluna(risco_resumo_fundo, ["VaR % PL", "VaR_pct_PL", "VAR % PL", "VaR", "VAR"])
        if col_var:
            valor_var = risco_resumo_fundo[col_var].map(parse_numero).dropna()
            if not valor_var.empty:
                var_pct_pl = float(valor_var.iloc[0])
                fonte_var = "everysk_risco_resumo"
    soma_abs = base["valor_financeiro_num"].abs().sum()
    duration = float((base["duration_ativo"] * base["valor_financeiro_num"].abs()).sum() / soma_abs) if soma_abs else 0.0
    col_ativo = encontrar_coluna(base, ["Ativo"])
    col_emissor = encontrar_coluna(base, ["Emissor"])
    maior_ativo = float(base.groupby(col_ativo)["valor_financeiro_num"].sum().abs().max() / pl * 100) if col_ativo else 0.0
    maior_emissor = float(base.groupby(col_emissor)["valor_financeiro_num"].sum().abs().max() / pl * 100) if col_emissor else 0.0
    credito_privado = float(base.loc[base["credito_privado"], "valor_financeiro_num"].sum() / pl * 100)
    iliquido = float(base.loc[base["iliquido"], "valor_financeiro_num"].sum() / pl * 100)
    return {"PL": float(pl), "VaR_pct_PL": var_pct_pl, "Fonte_VaR": fonte_var, "Duration": duration, "Concentracao_Maior_Ativo_pct": maior_ativo, "Concentracao_Maior_Emissor_pct": maior_emissor, "Credito_Privado_pct": credito_privado, "Iliquido_pct": iliquido, "Qtd_Ativos": int(len(base))}


def adicionar_ordem_na_carteira(carteira: pd.DataFrame, ativo_sel: pd.Series, valor_ajustado: float) -> pd.DataFrame:
    base = carteira.copy()
    nova = ativo_sel.copy()
    nova["valor_financeiro_num"] = valor_ajustado
    nova["Valor_Carteira_Atual"] = valor_ajustado
    nova["Qtd_Linhas_Origem"] = 1
    return pd.concat([base, pd.DataFrame([nova])], ignore_index=True)


def classificar_status_indicador(indicador: str, valor_atual: float, valor_pos: float, limites: dict) -> tuple[str, str]:
    delta = valor_pos - valor_atual
    if indicador == "VaR_pct_PL":
        if valor_pos > limites["var_pct_pl_max"] or delta > limites["aumento_var_pp_reprovado"]:
            return "REPROVADO", "VaR acima do limite interno ou aumento relevante."
        if delta > limites["aumento_var_pp_alerta"]:
            return "ALERTA", "VaR aumentou acima do limiar de atenção."
        return "OK", "VaR dentro dos parâmetros."
    if indicador == "Duration":
        if valor_pos > limites["duration_max"]: return "ALERTA", "Duration acima do limite operacional definido."
        if delta > limites["aumento_duration_alerta"]: return "ALERTA", "Aumento relevante de duration."
        return "OK", "Duration dentro dos parâmetros."
    if indicador == "Concentracao_Maior_Emissor_pct":
        if valor_pos > limites["concentracao_emissor_max"]: return "REPROVADO", "Concentração por emissor acima do limite."
        if delta > limites["aumento_concentracao_pp_alerta"]: return "ALERTA", "Aumento relevante de concentração por emissor."
        return "OK", "Concentração por emissor dentro dos parâmetros."
    if indicador == "Concentracao_Maior_Ativo_pct":
        if valor_pos > limites["concentracao_ativo_max"]: return "REPROVADO", "Concentração por ativo acima do limite."
        if delta > limites["aumento_concentracao_pp_alerta"]: return "ALERTA", "Aumento relevante de concentração por ativo."
        return "OK", "Concentração por ativo dentro dos parâmetros."
    if indicador == "Credito_Privado_pct":
        if valor_pos > limites["credito_privado_max"]: return "ALERTA", "Exposição a crédito privado acima do limite operacional."
        return "OK", "Crédito privado dentro dos parâmetros."
    if indicador == "Iliquido_pct":
        if valor_pos > limites["iliquido_max"]: return "ALERTA", "Exposição ilíquida acima do limite operacional."
        return "OK", "Liquidez dentro dos parâmetros."
    return "OK", "Indicador informativo."


def decidir_risco(resultado: pd.DataFrame) -> str:
    if resultado.empty:
        return "SEM DADOS"
    status = resultado["Status_Risco"].astype(str)
    if status.str.contains("REPROVADO", case=False, na=False).any(): return "REPROVADO"
    if status.str.contains("ALERTA", case=False, na=False).any(): return "ALERTA"
    return "OK"


def simular_risco_pre_trade(carteira: pd.DataFrame, ativo_sel: pd.Series, valor_ordem: float, operacao: str, pl_atual: float, risco_resumo_fundo: pd.DataFrame | None = None, limites: dict | None = None) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    if limites is None:
        limites = LIMITES_PADRAO.copy()
    sinal = 1 if normalizar_texto(operacao) == "compra" else -1
    valor_ajustado = float(valor_ordem) * sinal
    pl_pos = pl_atual + valor_ajustado
    if pl_pos <= 0:
        pl_pos = pl_atual
    carteira_pos = adicionar_ordem_na_carteira(carteira, ativo_sel, valor_ajustado)
    ind_atual = calcular_indicadores_carteira(carteira, pl_atual, risco_resumo_fundo)
    ind_pos = calcular_indicadores_carteira(carteira_pos, pl_pos, risco_resumo_fundo=None)
    indicadores = [
        ("VaR_pct_PL", "VaR % PL", "%"),
        ("Duration", "Duration", "anos"),
        ("Concentracao_Maior_Emissor_pct", "Maior concentração por emissor", "%"),
        ("Concentracao_Maior_Ativo_pct", "Maior concentração por ativo", "%"),
        ("Credito_Privado_pct", "Crédito privado", "%"),
        ("Iliquido_pct", "Ativos ilíquidos", "%"),
    ]
    linhas = []
    for chave, nome, unidade in indicadores:
        valor_atual = float(ind_atual.get(chave, 0.0) or 0.0)
        valor_pos = float(ind_pos.get(chave, 0.0) or 0.0)
        delta = valor_pos - valor_atual
        status, obs = classificar_status_indicador(chave, valor_atual, valor_pos, limites)
        linhas.append({"Indicador": nome, "Chave": chave, "Valor_Atual": valor_atual, "Valor_Pos_Trade": valor_pos, "Delta": delta, "Unidade": unidade, "Status_Risco": status, "Observacao": obs})
    resultado = pd.DataFrame(linhas)
    resumo = pd.DataFrame([{"Data_Simulacao": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "Operacao": operacao, "Valor_Ordem": valor_ordem, "Valor_Ordem_Ajustado": valor_ajustado, "PL_Atual": pl_atual, "PL_Pos_Trade": pl_pos, "Fonte_VaR_Atual": ind_atual.get("Fonte_VaR", "proxy_classe_ativo"), "Decisao_Risco": decidir_risco(resultado)}])
    return resumo, resultado, carteira_pos


def preparar_visao_risco(resultado: pd.DataFrame) -> pd.DataFrame:
    if resultado.empty:
        return resultado
    df = resultado.copy()
    def fmt(row, col):
        if row["Unidade"] == "%": return formatar_pct(row[col])
        if row["Unidade"] == "anos": return f"{float(row[col]):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return str(row[col])
    df["Atual"] = df.apply(lambda r: fmt(r, "Valor_Atual"), axis=1)
    df["Pós-Trade"] = df.apply(lambda r: fmt(r, "Valor_Pos_Trade"), axis=1)
    df["Delta"] = df.apply(lambda r: fmt(r, "Delta"), axis=1)
    return df[["Indicador", "Atual", "Pós-Trade", "Delta", "Status_Risco", "Observacao"]].copy()


def gerar_excel_risco(data_base: str, fundo: str, cnpj_fundo: str, ativo: str, resumo: pd.DataFrame, resultado: pd.DataFrame, carteira_oficial: pd.DataFrame, carteira_pos: pd.DataFrame) -> Path:
    saida = PASTA_SAIDA / f"simulacao_risco_pre_trade_{data_base}_{re.sub(r'[^A-Za-z0-9_]+', '_', fundo)[:40]}_{ativo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        abas = {"Resumo_Risco": resumo, "Indicadores_Risco": resultado, "Carteira_Atual": carteira_oficial, "Carteira_Pos_Trade": carteira_pos}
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
    return saida


def main():
    print("=" * 100)
    print("MOTOR DE RISCO PRÉ-TRADE")
    print("=" * 100)
    ativos = carregar_base_ativos(BANCO)
    risco_resumo, _ = carregar_tabelas_risco(BANCO)
    data_base = input("Data_Base [20260601]: ").strip() or "20260601"
    fundo = input("Fundo [ARTESANAL_PREV_FIM]: ").strip() or "ARTESANAL_PREV_FIM"
    cnpj_fundo = input("CNPJ_Fundo [53497497000161]: ").strip() or "53497497000161"
    ativo = input("Ativo [VAMO22]: ").strip() or "VAMO22"
    valor_ordem_txt = input("Valor ordem [1000000]: ").strip() or "1000000"
    operacao = input("Operação [Compra]: ").strip() or "Compra"
    valor_ordem = parse_numero(valor_ordem_txt) or 0.0
    ativos_fundo_raw = filtrar_por_fundo(ativos, data_base, fundo, cnpj_fundo)
    pl = calcular_pl_estimado(ativos_fundo_raw)
    carteira = montar_carteira_oficial_sem_dobrar(ativos_fundo_raw)
    col_ativo = encontrar_coluna(carteira, ["Ativo"])
    if not col_ativo:
        raise ValueError("Coluna Ativo não encontrada na carteira.")
    ativo_sel_df = carteira[carteira[col_ativo].astype(str).str.upper() == ativo.upper()].copy()
    if ativo_sel_df.empty:
        raise ValueError(f"Ativo não encontrado na carteira oficial: {ativo}")
    ativo_sel = ativo_sel_df.iloc[0]
    risco_resumo_fundo = filtrar_por_fundo(risco_resumo, data_base, fundo, cnpj_fundo) if not risco_resumo.empty else pd.DataFrame()
    resumo, resultado, carteira_pos = simular_risco_pre_trade(carteira=carteira, ativo_sel=ativo_sel, valor_ordem=valor_ordem, operacao=operacao, pl_atual=pl, risco_resumo_fundo=risco_resumo_fundo)
    print()
    print("PL:", formatar_moeda(pl))
    print("Decisão risco:", resumo.loc[0, "Decisao_Risco"])
    print()
    print(preparar_visao_risco(resultado).to_string(index=False))
    saida = gerar_excel_risco(data_base=data_base, fundo=fundo, cnpj_fundo=cnpj_fundo, ativo=ativo, resumo=resumo, resultado=resultado, carteira_oficial=carteira, carteira_pos=carteira_pos)
    print()
    print("Excel gerado:")
    print(saida)


if __name__ == "__main__":
    main()
