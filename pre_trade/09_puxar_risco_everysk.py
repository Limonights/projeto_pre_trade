from pathlib import Path
from datetime import datetime
import os
import re
import json
import string

import requests
import pandas as pd
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


# =============================================================================
# PROJETO PRÉ-TRADE
# SCRIPT 09 - BUSCAR BASE DE RISCO EVERYSK - V4 LIMPEZA FINAL
# =============================================================================
# Objetivo:
# - Usar a mesma lógica do 01_buscar_enquadramento_everysk.py;
# - Trocar o alvo para o módulo/workspace de Risco do Everysk;
# - Buscar todos os reports da data-base;
# - Abrir os reports no portal;
# - Extrair todas as tabelas visíveis do módulo;
# - Classificar tabelas de risco em:
#   VaR resumo, VaR componentes, fatores de risco, correlação e stress;
# - Limpar tabelas de cards/rodapés que vêm do portal;
# - Gerar Excel consolidado para posterior carga no SQLite.
#
# Caminho sugerido:
# X:\Projeto_Pre_Trade\pre_trade\09_puxar_risco_everysk.py
#
# Rodar:
# python X:\Projeto_Pre_Trade\pre_trade\09_puxar_risco_everysk.py
# =============================================================================


# =============================================================================
# CONFIGURAÇÕES
# =============================================================================

CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
CAMINHO_ENV = Path(r"X:\EVERYSK\API\.env")

PASTA_SAIDA = CORE_DIR / "saida" / "everysk"
PASTA_LOGS = CORE_DIR / "saida" / "logs"
PASTA_PERFIL = CORE_DIR / "everysk" / "chrome_profile_everysk"

for pasta in [PASTA_SAIDA, PASTA_LOGS, PASTA_PERFIL]:
    pasta.mkdir(parents=True, exist_ok=True)

API_BASE = "https://api.everysk.com/v2"
APP_BASE = "https://app.everysk.com"

# Workspace/módulo de risco.
# Se no portal o nome do módulo estiver diferente, altere aqui ou digite no terminal.
WORKSPACE_REPORTS_PADRAO = "RISK"

PAGE_SIZE = 100

# Para teste, use um número. Exemplo: 3.
# Para rodar todos, deixe None.
LIMITE_REPORTS = None


# =============================================================================
# CREDENCIAIS / HTTP
# =============================================================================

def carregar_headers() -> dict:
    if not CAMINHO_ENV.exists():
        raise FileNotFoundError(f"Arquivo .env não encontrado em: {CAMINHO_ENV}")

    load_dotenv(CAMINHO_ENV)

    sid = os.getenv("EVERYSK_API_SID")
    token = os.getenv("EVERYSK_API_TOKEN")

    if not sid or not token:
        raise ValueError(
            "Credenciais não encontradas no .env. "
            "Confira EVERYSK_API_SID e EVERYSK_API_TOKEN."
        )

    sid = sid.strip()
    token = token.strip()

    if not sid.startswith("sid_"):
        raise ValueError("EVERYSK_API_SID inválido. Deve começar com 'sid_'.")

    if not token.startswith("tok_"):
        raise ValueError("EVERYSK_API_TOKEN inválido. Deve começar com 'tok_'.")

    print("=" * 100)
    print("CREDENCIAIS EVERYSK")
    print("=" * 100)
    print("Arquivo .env:", CAMINHO_ENV)
    print("SID começo:", sid[:8])
    print("TOKEN começo:", token[:8])
    print("TOKEN fim:", token[-8:])
    print()

    return {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {sid}:{token}",
    }


def get_json(endpoint: str, headers: dict, params: dict | None = None) -> dict:
    url = API_BASE + endpoint

    response = requests.get(
        url,
        headers=headers,
        params=params or {},
        timeout=120,
    )

    print("GET", response.url, "->", response.status_code)

    if response.status_code >= 400:
        print(response.text[:2000])

    response.raise_for_status()
    return response.json()


# =============================================================================
# LIMPEZA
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


def limpar_valor_excel(valor):
    if valor is None:
        return ""

    try:
        if pd.isna(valor):
            return ""
    except Exception:
        pass

    if isinstance(valor, (int, float, bool)):
        return valor

    texto = str(valor)
    texto = ILLEGAL_CHARACTERS_RE.sub("", texto)
    texto = "".join(ch for ch in texto if ch in string.printable or ord(ch) > 127)
    texto = texto.replace("\r", " ").replace("\n", " ").replace("\t", " ")
    texto = " ".join(texto.split())

    if len(texto) > 32000:
        texto = texto[:32000] + " ...[texto cortado]"

    return texto


def preparar_df_para_excel(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df

    df2 = df.copy()

    for col in df2.columns:
        df2[col] = df2[col].map(limpar_valor_excel)

    return df2


def make_unique_columns(cols) -> list[str]:
    novos = []
    contador = {}

    for col in cols:
        col = str(col).strip()

        if not col:
            col = "coluna"

        if col not in contador:
            contador[col] = 0
            novos.append(col)
        else:
            contador[col] += 1
            novos.append(f"{col}_{contador[col]}")

    return novos


def padronizar_coluna(col) -> str:
    original = str(col).strip()
    n = normalizar_texto(original)

    mapa = {
        "fund": "Fundo",
        "fundo": "Fundo",
        "portfolio": "Fundo",
        "date": "Data",
        "data": "Data",
        "asset": "Ativo",
        "ativo": "Ativo",
        "ticker": "Ativo",
        "instrument": "Ativo",
        "issuer": "Emissor",
        "emissor": "Emissor",
        "exposure": "Exposição",
        "exposicao": "Exposição",
        "exposição": "Exposição",
        "value": "Valor",
        "valor": "Valor",
        "market value": "Valor Mercado",
        "valor mercado": "Valor Mercado",
        "weight": "Peso",
        "peso": "Peso",
        "var": "VaR",
        "value at risk": "VaR",
        "marginal var": "VaR Marginal",
        "var marginal": "VaR Marginal",
        "component var": "VaR Componente",
        "contribution var": "VaR Contribuição",
        "var contribution": "VaR Contribuição",
        "var contribuicao": "VaR Contribuição",
        "duration": "Duration",
        "duracao": "Duration",
        "duração": "Duration",
        "stress": "Stress",
        "liquidity": "Liquidez",
        "liquidez": "Liquidez",
        "volatility": "Volatilidade",
        "volatilidade": "Volatilidade",
        "beta": "Beta",
        "rating": "Rating",
        "sector": "Setor",
        "setor": "Setor",
        "factor": "Fator",
        "fator": "Fator",
        "risk factor": "Fator de Risco",
        "fator de risco": "Fator de Risco",
    }

    return mapa.get(n, original)


def padronizar_colunas(df: pd.DataFrame) -> pd.DataFrame:
    df2 = df.copy()
    df2.columns = make_unique_columns([padronizar_coluna(c) for c in df2.columns])
    return df2


# =============================================================================
# REPORTS
# =============================================================================

def extrair_cnpj_tags(tags) -> str:
    if not tags:
        return ""

    for tag in tags:
        tag_str = str(tag)
        if re.fullmatch(r"\d{14}", tag_str):
            return tag_str

    return ""


def montar_url_report(report: dict) -> str:
    for campo in ["absolute_url", "url"]:
        valor = report.get(campo)

        if valor and str(valor).startswith("http"):
            return str(valor)

    relative_url = report.get("relative_url")

    if relative_url:
        if str(relative_url).startswith("http"):
            return str(relative_url)
        return APP_BASE + str(relative_url)

    for campo in ["public_uid", "uid", "slug"]:
        valor = report.get(campo)

        if valor:
            return f"{APP_BASE}/report/{valor}"

    return ""


def listar_reports_data(headers: dict, data_tag: str, workspace_reports: str) -> pd.DataFrame:
    reports = []
    next_page_token = None

    while True:
        params = {
            "workspace": workspace_reports,
            "query": f"#{data_tag}",
            "page_size": PAGE_SIZE,
        }

        if next_page_token:
            params["page_token"] = next_page_token

        data = get_json("/reports", headers, params)

        reports.extend(data.get("reports", []))
        next_page_token = data.get("next_page_token")

        if not next_page_token:
            break

    linhas = []

    for report in reports:
        tags = report.get("tags", []) or []

        linhas.append({
            "workspace": workspace_reports,
            "report_id": report.get("id", ""),
            "nome_fundo": report.get("name", ""),
            "data_report": report.get("date", ""),
            "cnpj_fundo": extrair_cnpj_tags(tags),
            "tags": str(tags),
            "report_url": montar_url_report(report),
            "json_report": json.dumps(report, ensure_ascii=False, default=str)[:30000],
        })

    df = pd.DataFrame(linhas)

    if not df.empty:
        df = df.drop_duplicates(subset=["report_id"])

    if LIMITE_REPORTS is not None:
        df = df.head(LIMITE_REPORTS)

    return df


# =============================================================================
# SCRAPE DA TELA
# =============================================================================

def score_tabela_risco(texto) -> int:
    texto_n = normalizar_texto(texto)

    palavras = [
        "risk",
        "risco",
        "var",
        "value at risk",
        "duration",
        "stress",
        "liquidez",
        "liquidity",
        "volatilidade",
        "volatility",
        "exposure",
        "exposicao",
        "exposição",
        "marginal",
        "contribution",
        "contribuicao",
        "contribuição",
        "factor",
        "fator",
        "asset",
        "ativo",
    ]

    score = 0

    for palavra in palavras:
        if normalizar_texto(palavra) in texto_n:
            score += 10

    return score


def extrair_tabelas_da_pagina(page) -> list[dict]:
    """
    Extrai todas as tabelas do report de Risco e tenta capturar o contexto anterior.
    """
    tabelas = page.evaluate(
        """
        () => {
            function cleanText(value) {
                return (value || '').replace(/\s+/g, ' ').trim();
            }

            function isVisible(el) {
                const style = window.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                return style && style.display !== 'none' && style.visibility !== 'hidden' && rect.width > 0 && rect.height > 0;
            }

            const tabelas = [];
            const nodes = Array.from(document.body.querySelectorAll('h1,h2,h3,h4,h5,h6,p,span,strong,b,div,table'));

            let ultimoTitulo = '';
            let subtitulo = '';
            let ultimoTextoCurto = '';

            for (const node of nodes) {
                if (!isVisible(node)) {
                    continue;
                }

                const tag = node.tagName.toLowerCase();

                if (tag === 'table') {
                    const rows = Array.from(node.querySelectorAll('tr')).map(tr => {
                        return Array.from(tr.querySelectorAll('th,td')).map(td => cleanText(td.innerText));
                    });

                    tabelas.push({
                        indice: tabelas.length + 1,
                        texto: cleanText(node.innerText),
                        rows: rows,
                        secao_bloco: ultimoTitulo,
                        secao_tabela: subtitulo,
                        contexto_anterior: cleanText([ultimoTitulo, subtitulo, ultimoTextoCurto].filter(Boolean).join(' | '))
                    });
                    continue;
                }

                if (node.querySelector('table')) {
                    continue;
                }

                const txt = cleanText(node.innerText);
                if (!txt || txt.length > 220) {
                    continue;
                }

                if (['h1','h2','h3','h4','h5','h6'].includes(tag)) {
                    ultimoTitulo = txt;
                    ultimoTextoCurto = txt;
                    continue;
                }

                const n = txt.toLowerCase();

                if (
                    n.includes('var') ||
                    n.includes('risk') ||
                    n.includes('risco') ||
                    n.includes('duration') ||
                    n.includes('stress') ||
                    n.includes('liquidity') ||
                    n.includes('liquidez') ||
                    n.includes('exposure') ||
                    n.includes('exposição') ||
                    n.includes('exposicao')
                ) {
                    subtitulo = txt;
                    ultimoTextoCurto = txt;
                    continue;
                }

                ultimoTextoCurto = txt;
            }

            return tabelas;
        }
        """
    )

    saida = []

    for tab in tabelas:
        rows = tab.get("rows", [])

        if not rows:
            continue

        header = rows[0]
        body = rows[1:]

        if not header or not body:
            continue

        try:
            df = pd.DataFrame(body, columns=make_unique_columns(header))
        except Exception:
            df = pd.DataFrame(rows)

        df = padronizar_colunas(df)

        saida.append({
            "tabela_indice": tab.get("indice"),
            "score_texto": score_tabela_risco(tab.get("texto", "")),
            "texto_tabela": tab.get("texto", ""),
            "secao_bloco": tab.get("secao_bloco", ""),
            "secao_tabela": tab.get("secao_tabela", ""),
            "contexto_anterior": tab.get("contexto_anterior", ""),
            "df": df,
        })

    return saida


def contar_hits_colunas(colunas, grupos) -> int:
    colunas_norm = [normalizar_texto(c) for c in colunas]
    hits = 0

    for grupo in grupos:
        if any(any(normalizar_texto(alvo) in coluna for alvo in grupo) for coluna in colunas_norm):
            hits += 1

    return hits


def detectar_tipo_report_risco(meta_report: dict) -> str:
    """
    Identifica se o report é de VaR, Stress ou outro pelo nome/tags.
    """
    texto = normalizar_texto(
        " ".join([
            str(meta_report.get("nome_fundo", "")),
            str(meta_report.get("tags", "")),
            str(meta_report.get("json_report", ""))[:2000],
        ])
    )

    if "stress" in texto:
        return "STRESS"

    if "var" in texto or "value at risk" in texto:
        return "VAR"

    return "OUTRO"


def texto_contexto_tabela(item: dict) -> str:
    return normalizar_texto(
        " ".join([
            str(item.get("secao_bloco", "")),
            str(item.get("secao_tabela", "")),
            str(item.get("contexto_anterior", "")),
            str(item.get("texto_tabela", ""))[:2000],
        ])
    )


def tabela_parece_card_ou_lixo(item: dict) -> bool:
    """
    Remove cards, rodapés e blocos visuais que o portal transforma em tabela.

    Exemplos:
    - Portfolio NLV em cards;
    - VaR 95% em card individual;
    - Copyright / rodapé;
    - tabelas com 1 ou 2 colunas genéricas e poucas linhas.
    """
    df = item["df"]
    contexto = texto_contexto_tabela(item)
    cols_norm = [normalizar_texto(c) for c in df.columns]

    if df.empty:
        return True

    if "everysk technologies" in contexto or "copyright" in contexto:
        # Só mantém se também houver colunas claramente úteis.
        uteis = ["ativo", "asset", "var", "stress", "cenario", "cenarios", "exposure", "exposicao", "duration"]
        if not any(any(u in c for u in uteis) for c in cols_norm):
            return True

    colunas_genericas = all(
        c in ["0", "1", "2", "3", "coluna", ""] or c.startswith("coluna")
        for c in cols_norm
    )

    if colunas_genericas and len(df) <= 5:
        return True

    # Cards de métricas geralmente aparecem com uma ou duas colunas e poucas linhas.
    if len(df.columns) <= 3 and len(df) <= 5:
        texto_df = normalizar_texto(df.astype(str).to_string())
        termos_card = ["portfolio nlv", "var 95", "var 21d", "cvar", "np var"]
        termos_tabela_util = ["cenarios", "cenario", "ativo", "asset", "fator", "factor"]

        if any(t in texto_df for t in termos_card) and not any(t in texto_df for t in termos_tabela_util):
            return True

    return False


def tabela_tem_coluna(df: pd.DataFrame, termos: list[str]) -> bool:
    cols = [normalizar_texto(c) for c in df.columns]

    for termo in termos:
        termo_n = normalizar_texto(termo)
        if any(termo_n in c for c in cols):
            return True

    return False


def tabela_tem_contexto(item: dict, termos: list[str]) -> bool:
    contexto = texto_contexto_tabela(item)

    return any(normalizar_texto(t) in contexto for t in termos)


def tabela_tem_valor_util(df: pd.DataFrame) -> bool:
    """
    Evita salvar tabelas completamente vazias ou só com '-'.
    """
    if df.empty:
        return False

    dados = df.replace("-", pd.NA).dropna(how="all")

    if dados.empty:
        return False

    return True



def coluna_com_nome(df: pd.DataFrame, termos: list[str]) -> str | None:
    for col in df.columns:
        col_n = normalizar_texto(col)
        for termo in termos:
            if normalizar_texto(termo) in col_n:
                return col
    return None


def linha_tem_valor_real(row: pd.Series) -> bool:
    valores = []

    for valor in row.tolist():
        if valor is None:
            continue

        try:
            if pd.isna(valor):
                continue
        except Exception:
            pass

        txt = str(valor).strip()

        if not txt or txt in ["-", "—", "nan", "None", "null"]:
            continue

        valores.append(txt)

    return len(valores) > 0


def limpar_dataframe_classificado(df: pd.DataFrame, tipo: str) -> pd.DataFrame:
    """
    Limpeza final por tipo de tabela.

    Principal ajuste:
    StressTest estava trazendo cards soltos como:
    - Stress 1% Pré
    - Stress 1% US$/Real
    - Stress 1% Ibovespa

    Esses cards têm valores, mas não têm Ativo/TOTAL nem estrutura de resultado.
    """
    if df.empty:
        return df.copy()

    base = df.copy()

    # Remove linhas completamente vazias ou só com "-".
    mask_valor = base.apply(linha_tem_valor_real, axis=1)
    base = base[mask_valor].copy()

    if base.empty:
        return base

    if tipo == "stress_resultados":
        col_ativo = coluna_com_nome(base, ["Ativo", "Asset"])
        col_total = coluna_com_nome(base, ["TOTAL", "Total"])

        # Para ser resultado de stress por ativo, precisa ter Ativo.
        if not col_ativo:
            return pd.DataFrame(columns=base.columns)

        base = base[
            base[col_ativo]
            .astype(str)
            .str.strip()
            .replace({"": pd.NA, "-": pd.NA, "nan": pd.NA})
            .notna()
        ].copy()

        # Se tiver TOTAL, remove linhas onde TOTAL é completamente vazio/null.
        # Mantém "-" porque em alguns reports isso representa valor neutro/sem perda.
        if col_total:
            base = base[
                base[col_total]
                .astype(str)
                .str.strip()
                .replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})
                .notna()
            ].copy()

        return base.reset_index(drop=True)

    if tipo == "stress_cenarios":
        col_cenario = coluna_com_nome(base, ["Cenarios", "Cenários", "Cenario", "Cenário"])

        if col_cenario:
            base = base[
                base[col_cenario]
                .astype(str)
                .str.strip()
                .replace({"": pd.NA, "-": pd.NA, "nan": pd.NA})
                .notna()
            ].copy()

        return base.reset_index(drop=True)

    if tipo in ["var_resumo", "var_componentes"]:
        # Remove cards por garantia: precisa haver alguma coluna de exposição/VaR ou ativo/classe.
        col_var = coluna_com_nome(base, ["VaR", "NP VaR", "CTR"])
        col_exposure = coluna_com_nome(base, ["Exposure", "Exposição", "Exposicao"])
        col_ativo = coluna_com_nome(base, ["Ativo", "Asset", "Symbol", "Class", "Classe"])

        if not (col_var or col_exposure or col_ativo):
            return pd.DataFrame(columns=base.columns)

        return base.reset_index(drop=True)

    return base.reset_index(drop=True)


def classificar_tabela_risco(item: dict, meta_report: dict | None = None) -> tuple[str, int]:
    """
    Classifica as tabelas de risco com mais granularidade.

    Saídas:
    - var_resumo
    - var_componentes
    - var_fatores
    - var_correlacao
    - stress_cenarios
    - stress_resultados
    - risco_outros
    - lixo
    - outros
    """
    df = item["df"]

    if not tabela_tem_valor_util(df):
        return "lixo", 0

    if tabela_parece_card_ou_lixo(item):
        return "lixo", 0

    tipo_report = detectar_tipo_report_risco(meta_report or {})
    contexto = texto_contexto_tabela(item)
    cols = list(df.columns)
    cols_norm = [normalizar_texto(c) for c in cols]

    score_base = item.get("score_texto", 0)

    # ------------------------------------------------------------------
    # STRESS
    # ------------------------------------------------------------------
    if tipo_report == "STRESS" or "stress" in contexto:
        # Tabela de choques/cenários B3: colunas de curvas/fatores e linha Baixa/Alta/Pior.
        if tabela_tem_coluna(df, ["Cenarios", "Cenários", "Cenario", "Cenário"]):
            return "stress_cenarios", score_base + 50

        # Resultado do stress por ativo precisa ter Ativo/Asset e TOTAL.
        # Isso evita classificar cards "Stress 1%" como resultado.
        if tabela_tem_coluna(df, ["Ativo", "Asset"]) and tabela_tem_coluna(df, ["TOTAL", "Total"]):
            return "stress_resultados", score_base + 45

        if tabela_tem_contexto(item, ["Cenários B3", "Cenarios B3", "Cenários de Baixa", "Cenários de Alta", "Pior Cenário"]):
            if tabela_tem_coluna(df, ["Ativo", "Asset"]) and tabela_tem_coluna(df, ["TOTAL", "Total"]):
                return "stress_resultados", score_base + 40

            if tabela_tem_coluna(df, ["Cenarios", "Cenários", "Cenario", "Cenário"]):
                return "stress_cenarios", score_base + 35

        # Cards/indicadores soltos de stress ficam fora da base principal.
        return "lixo", 0

    # ------------------------------------------------------------------
    # VAR - FATORES / MATRIZES
    # ------------------------------------------------------------------
    if tabela_tem_contexto(item, ["VaR por Fator de Risco"]):
        return "var_fatores", score_base + 50

    if tabela_tem_contexto(item, ["Volatilidade por Fator de Risco"]):
        return "var_fatores", score_base + 45

    if tabela_tem_contexto(item, ["Sensitividade por Fator de Risco"]):
        return "var_fatores", score_base + 45

    if tabela_tem_contexto(item, ["Exposição por Fator de Risco", "Exposicao por Fator de Risco"]):
        return "var_fatores", score_base + 45

    if tabela_tem_contexto(item, ["Correlação dos Fatores de Risco", "Correlacao dos Fatores de Risco"]):
        return "var_correlacao", score_base + 45

    # ------------------------------------------------------------------
    # VAR - RESUMO / COMPONENTES
    # ------------------------------------------------------------------
    grupos_componentes = [
        ["ativo", "asset", "symbol"],
        ["exposure", "exposicao", "exposição", "valor mercado"],
        ["var", "np var", "ctr", "annual volatility"],
    ]

    grupos_resumo = [
        ["class", "classe"],
        ["exposure", "exposicao", "exposição"],
        ["var", "np var", "ctr", "annual volatility"],
    ]

    hits_componentes = contar_hits_colunas(cols, grupos_componentes)
    hits_resumo = contar_hits_colunas(cols, grupos_resumo)

    if tabela_tem_contexto(item, ["Dashboard por ativo"]) or tabela_tem_coluna(df, ["Symbol", "Ativo"]):
        if hits_componentes >= 3:
            return "var_componentes", hits_componentes + score_base

    if tabela_tem_contexto(item, ["Dashboard por classe de ativo"]) or tabela_tem_coluna(df, ["Class", "Classe"]):
        if hits_resumo >= 3:
            return "var_resumo", hits_resumo + score_base

    if hits_componentes >= 3:
        return "var_componentes", hits_componentes + score_base

    if hits_resumo >= 3:
        return "var_resumo", hits_resumo + score_base

    if score_base >= 30:
        return "risco_outros", score_base

    return "lixo", 0



def preparar_tabela_final(item: dict, meta_report: dict, data_tag: str, workspace_reports: str) -> pd.DataFrame:
    df = item["df"].copy()

    df.insert(0, "Workspace", workspace_reports)
    df.insert(1, "Data_Base", data_tag)
    df.insert(2, "CNPJ_Fundo", meta_report["cnpj_fundo"])
    df.insert(3, "Fundo", meta_report["nome_fundo"])
    df.insert(4, "Report_ID", meta_report["report_id"])
    df.insert(5, "Report_URL", meta_report["report_url"])
    df.insert(6, "Tabela_Indice", item["tabela_indice"])
    df.insert(7, "Score_Texto", item["score_texto"])
    df.insert(8, "Secao_Bloco_Everysk", item.get("secao_bloco", ""))
    df.insert(9, "Secao_Tabela_Everysk", item.get("secao_tabela", ""))
    df.insert(10, "Contexto_Tabela_Everysk", item.get("contexto_anterior", ""))

    return df


def processar_report(page, meta_report: dict, data_tag: str, workspace_reports: str) -> dict:
    report_url = meta_report["report_url"]
    tipo_report = detectar_tipo_report_risco(meta_report)

    print("=" * 100)
    print("PROCESSANDO FUNDO")
    print("=" * 100)
    print("Fundo:", meta_report["nome_fundo"])
    print("CNPJ:", meta_report["cnpj_fundo"])
    print("Tipo report:", tipo_report)
    print("Report:", report_url)

    resultado = {
        "var_resumo": [],
        "var_componentes": [],
        "var_fatores": [],
        "var_correlacao": [],
        "stress_cenarios": [],
        "stress_resultados": [],
        "risco_outros": [],
        "outros": [],
        "logs": [],
    }

    if not report_url:
        resultado["logs"].append({
            **meta_report,
            "tipo_report_risco": tipo_report,
            "status": "ERRO",
            "observacao": "Report sem URL.",
            "qtd_tabelas": 0,
            "qtd_var_resumo": 0,
            "qtd_var_componentes": 0,
            "qtd_var_fatores": 0,
            "qtd_var_correlacao": 0,
            "qtd_stress_cenarios": 0,
            "qtd_stress_resultados": 0,
            "qtd_risco_outros": 0,
            "qtd_outros": 0,
            "qtd_lixo": 0,
        })
        return resultado

    try:
        page.goto(report_url, wait_until="domcontentloaded", timeout=120000)
        page.wait_for_timeout(6000)

        # Espera algum texto típico de risco, mas não trava se não achar.
        for termo in ["VaR", "Risk", "Risco", "Duration", "Stress", "Cenários", "Cenarios"]:
            try:
                page.get_by_text(termo, exact=False).first.wait_for(timeout=5000)
                break
            except Exception:
                pass

        # Força lazy loading.
        for _ in range(10):
            page.mouse.wheel(0, 1400)
            page.wait_for_timeout(500)

        for _ in range(10):
            page.mouse.wheel(0, -1400)
            page.wait_for_timeout(300)

        tabelas = extrair_tabelas_da_pagina(page)

        contadores = {
            "var_resumo": 0,
            "var_componentes": 0,
            "var_fatores": 0,
            "var_correlacao": 0,
            "stress_cenarios": 0,
            "stress_resultados": 0,
            "risco_outros": 0,
            "outros": 0,
            "lixo": 0,
        }

        for item in tabelas:
            tipo, hits = classificar_tabela_risco(item, meta_report)
            df_final = preparar_tabela_final(item, meta_report, data_tag, workspace_reports)
            df_final.insert(11, "Tipo_Report_Risco", tipo_report)
            df_final.insert(12, "Tipo_Classificacao_Risco", tipo)
            df_final.insert(13, "Hits_Classificacao", hits)

            if tipo == "lixo":
                contadores["lixo"] += len(df_final)
                continue

            df_final = limpar_dataframe_classificado(df_final, tipo)

            if df_final.empty:
                contadores["lixo"] += 1
                continue

            if tipo in resultado:
                resultado[tipo].append(df_final)
                contadores[tipo] += len(df_final)
            else:
                resultado["outros"].append(df_final)
                contadores["outros"] += len(df_final)

        resultado["logs"].append({
            **meta_report,
            "tipo_report_risco": tipo_report,
            "status": "OK",
            "observacao": "",
            "qtd_tabelas": len(tabelas),
            "qtd_var_resumo": contadores["var_resumo"],
            "qtd_var_componentes": contadores["var_componentes"],
            "qtd_var_fatores": contadores["var_fatores"],
            "qtd_var_correlacao": contadores["var_correlacao"],
            "qtd_stress_cenarios": contadores["stress_cenarios"],
            "qtd_stress_resultados": contadores["stress_resultados"],
            "qtd_risco_outros": contadores["risco_outros"],
            "qtd_outros": contadores["outros"],
            "qtd_lixo": contadores["lixo"],
        })

        print(
            "Tabelas:", len(tabelas),
            "| VaR resumo:", contadores["var_resumo"],
            "| VaR comp:", contadores["var_componentes"],
            "| Fatores:", contadores["var_fatores"],
            "| Corr:", contadores["var_correlacao"],
            "| Stress cen:", contadores["stress_cenarios"],
            "| Stress result:", contadores["stress_resultados"],
            "| Lixo ignorado:", contadores["lixo"],
        )
        print()

    except Exception as erro:
        resultado["logs"].append({
            **meta_report,
            "tipo_report_risco": tipo_report,
            "status": "ERRO",
            "observacao": f"{type(erro).__name__}: {erro}",
            "qtd_tabelas": 0,
            "qtd_var_resumo": 0,
            "qtd_var_componentes": 0,
            "qtd_var_fatores": 0,
            "qtd_var_correlacao": 0,
            "qtd_stress_cenarios": 0,
            "qtd_stress_resultados": 0,
            "qtd_risco_outros": 0,
            "qtd_outros": 0,
            "qtd_lixo": 0,
        })

        print("ERRO:", type(erro).__name__, erro)
        print()

    return resultado


# =============================================================================
# SAÍDA
# =============================================================================

def concatenar_lista_dfs(lista: list[pd.DataFrame]) -> pd.DataFrame:
    if not lista:
        return pd.DataFrame()

    return pd.concat(lista, ignore_index=True)


def ajustar_excel(writer, abas: dict[str, pd.DataFrame]) -> None:
    for nome_aba, df in abas.items():
        ws = writer.sheets[nome_aba]

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for idx, col in enumerate(df.columns, start=1):
            serie = df[col].astype(str).fillna("")
            max_len = max([len(str(col))] + serie.map(len).head(1000).tolist())
            largura = min(max(max_len + 2, 10), 60)

            col_letter = ws.cell(row=1, column=idx).column_letter
            ws.column_dimensions[col_letter].width = largura

        for cell in ws[1]:
            cell.font = cell.font.copy(bold=True)
            cell.alignment = cell.alignment.copy(horizontal="center", vertical="center", wrap_text=True)


def salvar_saida(
    data_tag: str,
    workspace_reports: str,
    df_reports: pd.DataFrame,
    df_logs: pd.DataFrame,
    df_var_resumo: pd.DataFrame,
    df_var_componentes: pd.DataFrame,
    df_var_fatores: pd.DataFrame,
    df_var_correlacao: pd.DataFrame,
    df_stress_cenarios: pd.DataFrame,
    df_stress_resultados: pd.DataFrame,
    df_risco_outros: pd.DataFrame,
    df_outros: pd.DataFrame,
) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    saida = PASTA_SAIDA / f"risco_todos_fundos_{workspace_reports}_{data_tag}_{timestamp}.xlsx"

    resumo = pd.DataFrame([
        {"Item": "Workspace", "Valor": workspace_reports},
        {"Item": "Data base", "Valor": data_tag},
        {"Item": "Reports encontrados", "Valor": len(df_reports)},
        {"Item": "Fundos processados OK", "Valor": int((df_logs["status"] == "OK").sum()) if not df_logs.empty else 0},
        {"Item": "Fundos com erro", "Valor": int((df_logs["status"] == "ERRO").sum()) if not df_logs.empty else 0},
        {"Item": "Linhas VaR resumo", "Valor": len(df_var_resumo)},
        {"Item": "Linhas VaR componentes", "Valor": len(df_var_componentes)},
        {"Item": "Linhas VaR fatores", "Valor": len(df_var_fatores)},
        {"Item": "Linhas VaR correlação", "Valor": len(df_var_correlacao)},
        {"Item": "Linhas Stress cenários", "Valor": len(df_stress_cenarios)},
        {"Item": "Linhas Stress resultados", "Valor": len(df_stress_resultados)},
        {"Item": "Linhas risco outras", "Valor": len(df_risco_outros)},
        {"Item": "Linhas outras tabelas", "Valor": len(df_outros)},
    ])

    abas = {
        "Resumo": resumo,
        "Logs": df_logs,
        "Reports_Processados": df_reports,
        "Risco_VaR_Resumo": df_var_resumo,
        "Risco_VaR_Componentes": df_var_componentes,
        "Risco_VaR_Fatores": df_var_fatores,
        "Risco_VaR_Correlacao": df_var_correlacao,
        "Risco_Stress_Cenarios": df_stress_cenarios,
        "Risco_Stress_Resultados": df_stress_resultados,
        "Risco_Outras_Tabelas": df_risco_outros,
        "Outras_Tabelas": df_outros,
    }

    abas_excel = {}

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        for nome_aba, df in abas.items():
            df_final = preparar_df_para_excel(df)

            if df_final is None or df_final.empty:
                df_final = pd.DataFrame([{"aviso": "Sem dados."}])

            df_final.to_excel(writer, sheet_name=nome_aba[:31], index=False)
            abas_excel[nome_aba[:31]] = df_final

        ajustar_excel(writer, abas_excel)

    print("=" * 100)
    print("ARQUIVO GERADO")
    print("=" * 100)
    print(saida)
    print()

    return saida


# =============================================================================
# EXECUÇÃO
# =============================================================================

def filtrar_reports_para_teste(df_reports: pd.DataFrame, filtro: str) -> pd.DataFrame:
    filtro = str(filtro or "").strip()

    if not filtro:
        return df_reports

    filtro_n = filtro.lower()

    mask = (
        df_reports["nome_fundo"].astype(str).str.lower().str.contains(filtro_n, na=False) |
        df_reports["cnpj_fundo"].astype(str).str.lower().str.contains(filtro_n, na=False) |
        df_reports["report_id"].astype(str).str.lower().str.contains(filtro_n, na=False)
    )

    return df_reports[mask].copy()


def main():
    print("=" * 100)
    print("PRÉ-TRADE | BUSCAR RISCO EVERYSK - V4 LIMPEZA FINAL")
    print("=" * 100)

    data_tag = input("Digite a data-base/tag do Everysk no formato AAAAMMDD [20260605]: ").strip() or "20260605"

    if not re.fullmatch(r"\d{8}", data_tag):
        raise ValueError("Data inválida. Use o formato AAAAMMDD. Exemplo: 20260605")

    workspace_reports = input(f"Digite o workspace/módulo de risco [{WORKSPACE_REPORTS_PADRAO}]: ").strip() or WORKSPACE_REPORTS_PADRAO

    headers = carregar_headers()

    print("=" * 100)
    print("BUSCANDO REPORTS DE RISCO")
    print("=" * 100)
    print("Workspace:", workspace_reports)

    df_reports = listar_reports_data(headers, data_tag, workspace_reports)

    if df_reports.empty:
        raise ValueError(
            f"Nenhum report encontrado no workspace {workspace_reports} para #{data_tag}. "
            "Confirme no portal o nome exato do módulo/workspace de risco."
        )

    print("Reports encontrados antes do filtro:", len(df_reports))
    print(df_reports[["nome_fundo", "cnpj_fundo", "report_url"]].head(20).to_string(index=False))
    print()

    filtro_teste = input("Digite parte do nome do fundo/CNPJ para testar um fundo, ou ENTER para rodar todos: ").strip()
    df_reports = filtrar_reports_para_teste(df_reports, filtro_teste)

    if df_reports.empty:
        raise ValueError(f"Nenhum report encontrado para o filtro informado: {filtro_teste}")

    print("Reports que serão processados:", len(df_reports))
    print(df_reports[["nome_fundo", "cnpj_fundo", "report_url"]].to_string(index=False))
    print()

    todos_logs = []
    todos_var_resumo = []
    todos_var_componentes = []
    todos_var_fatores = []
    todos_var_correlacao = []
    todos_stress_cenarios = []
    todos_stress_resultados = []
    todos_risco_outros = []
    todas_outras = []

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir=str(PASTA_PERFIL),
            headless=False,
            viewport={"width": 1600, "height": 950},
        )

        page = context.new_page()

        print("=" * 100)
        print("LOGIN EVERYSK")
        print("=" * 100)
        print("Vou abrir o primeiro report de risco.")
        print("Se pedir login, faça login no navegador.")
        print("Depois pressione ENTER no terminal uma única vez.")
        print()

        primeiro_url = df_reports.iloc[0]["report_url"]
        page.goto(primeiro_url, wait_until="domcontentloaded", timeout=120000)

        input("Depois que logar/carregar o primeiro report, pressione ENTER aqui...")

        for _, row in df_reports.iterrows():
            meta = row.to_dict()
            resultado = processar_report(page, meta, data_tag, workspace_reports)

            todos_logs.extend(resultado["logs"])
            todos_var_resumo.extend(resultado["var_resumo"])
            todos_var_componentes.extend(resultado["var_componentes"])
            todos_var_fatores.extend(resultado["var_fatores"])
            todos_var_correlacao.extend(resultado["var_correlacao"])
            todos_stress_cenarios.extend(resultado["stress_cenarios"])
            todos_stress_resultados.extend(resultado["stress_resultados"])
            todos_risco_outros.extend(resultado["risco_outros"])
            todas_outras.extend(resultado["outros"])

        context.close()

    df_logs = pd.DataFrame(todos_logs)
    df_var_resumo = concatenar_lista_dfs(todos_var_resumo)
    df_var_componentes = concatenar_lista_dfs(todos_var_componentes)
    df_var_fatores = concatenar_lista_dfs(todos_var_fatores)
    df_var_correlacao = concatenar_lista_dfs(todos_var_correlacao)
    df_stress_cenarios = concatenar_lista_dfs(todos_stress_cenarios)
    df_stress_resultados = concatenar_lista_dfs(todos_stress_resultados)
    df_risco_outros = concatenar_lista_dfs(todos_risco_outros)
    df_outros = concatenar_lista_dfs(todas_outras)

    # Limpeza final pós-concatenação.
    # Alguns cards de Stress aparecem com colunas diferentes e só viram null
    # depois do concat. Por isso esta limpeza precisa acontecer também aqui.
    df_stress_resultados = limpar_dataframe_classificado(df_stress_resultados, "stress_resultados")
    df_stress_cenarios = limpar_dataframe_classificado(df_stress_cenarios, "stress_cenarios")
    df_var_resumo = limpar_dataframe_classificado(df_var_resumo, "var_resumo")
    df_var_componentes = limpar_dataframe_classificado(df_var_componentes, "var_componentes")

    salvar_saida(
        data_tag=data_tag,
        workspace_reports=workspace_reports,
        df_reports=df_reports,
        df_logs=df_logs,
        df_var_resumo=df_var_resumo,
        df_var_componentes=df_var_componentes,
        df_var_fatores=df_var_fatores,
        df_var_correlacao=df_var_correlacao,
        df_stress_cenarios=df_stress_cenarios,
        df_stress_resultados=df_stress_resultados,
        df_risco_outros=df_risco_outros,
        df_outros=df_outros,
    )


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
