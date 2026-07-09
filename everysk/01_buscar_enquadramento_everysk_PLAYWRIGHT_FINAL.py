from pathlib import Path
from datetime import datetime
import os
import re
import json
import string
import traceback

import requests
import pandas as pd
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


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

WORKSPACE_REPORTS = "COMPLIANCE"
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
        "\xa0": " ",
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
        "resolucao": "Resolução",
        "resolution": "Resolução",
        "descricao": "Descrição",
        "description": "Descrição",
        "conjunto": "Conjunto",
        "group": "Conjunto",
        "set": "Conjunto",
        "criterio": "Critério",
        "criteria": "Critério",
        "criterion": "Critério",
        "limite": "Limite",
        "limit": "Limite",
        "valor": "Valor",
        "value": "Valor",
        "resultado": "Resultado",
        "result": "Resultado",
        "status": "Resultado",
        "agregacao": "Agregação",
        "aggregation": "Agregação",
        "ativo": "Ativo",
        "asset": "Ativo",
        "valor $": "Valor $",
        "valor r$": "Valor $",
        "financial value": "Valor $",
        "valor %": "Valor %",
        "exposicao": "Exposição",
        "exposure": "Exposição",
        "operacao": "Operação",
        "operation": "Operação",
        "tipo instrumento": "Tipo Instrumento",
        "instrument type": "Tipo Instrumento",
        "subtipo instrumento": "Subtipo Instrumento",
        "instrument subtype": "Subtipo Instrumento",
        "classe ativo": "Classe Ativo",
        "asset class": "Classe Ativo",
        "subclasse ativo": "Subclasse Ativo",
        "asset subclass": "Subclasse Ativo",
        "emissor": "Emissor",
        "issuer": "Emissor",
        "tipo emissor": "Tipo Emissor",
        "issuer type": "Tipo Emissor",
        "publico alvo": "Público Alvo",
        "publico-alvo": "Público Alvo",
        "target audience": "Público Alvo",
    }

    return mapa.get(n, original)


def padronizar_colunas(df: pd.DataFrame) -> pd.DataFrame:
    df2 = df.copy()
    df2.columns = make_unique_columns([padronizar_coluna(c) for c in df2.columns])
    return df2


def limpar_nome_aba(nome: str) -> str:
    nome = re.sub(r"[\[\]\:\*\?\/\\]", "_", str(nome))
    return nome[:31]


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


def listar_reports_data(headers: dict, data_tag: str) -> pd.DataFrame:
    reports = []
    next_page_token = None

    while True:
        params = {
            "workspace": WORKSPACE_REPORTS,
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
            "workspace": WORKSPACE_REPORTS,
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

def score_tabela(texto) -> int:
    texto_n = normalizar_texto(texto)

    palavras = [
        "regras gerais",
        "regras agregacao",
        "regras agregação",
        "investimento direto",
        "investimento indireto",
        "resolucao",
        "descricao",
        "criterio",
        "limite",
        "valor",
        "resultado",
        "informacoes dos ativos",
        "informações dos ativos",
        "ativo",
        "exposicao",
        "tipo instrumento",
        "emissor",
    ]

    score = 0

    for palavra in palavras:
        if normalizar_texto(palavra) in texto_n:
            score += 10

    return score


def extrair_tabelas_da_pagina(page) -> list[dict]:
    """
    Extrai tabelas do report renderizado no navegador.

    Mantém a lógica antiga que funcionava abrindo o report no app, mas melhora
    a captura do contexto anterior da tabela:
    - Investimento Direto / Indireto
    - Regras Gerais
    - Regras Agregação
    - Informações dos Ativos
    """
    tabelas = page.evaluate(
        """
        () => {
            function cleanText(value) {
                return (value || '').replace(/\\s+/g, ' ').trim();
            }

            function norm(value) {
                return cleanText(value)
                    .toLowerCase()
                    .normalize('NFD')
                    .replace(/[\\u0300-\\u036f]/g, '');
            }

            function isVisible(el) {
                const style = window.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                return style &&
                       style.display !== 'none' &&
                       style.visibility !== 'hidden' &&
                       rect.width > 0 &&
                       rect.height > 0;
            }

            const tabelas = [];
            const nodes = Array.from(document.body.querySelectorAll(
                'h1,h2,h3,h4,h5,h6,p,span,strong,b,div,table'
            ));

            let blocoInvestimento = '';
            let tituloTabela = '';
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
                        secao_bloco: blocoInvestimento,
                        secao_tabela: tituloTabela,
                        contexto_anterior: cleanText([blocoInvestimento, tituloTabela, ultimoTextoCurto].filter(Boolean).join(' | '))
                    });
                    continue;
                }

                if (node.querySelector('table')) {
                    continue;
                }

                const txt = cleanText(node.innerText);

                if (!txt || txt.length > 180) {
                    continue;
                }

                const n = norm(txt);

                if (n.includes('investimento indireto')) {
                    blocoInvestimento = 'Investimento Indireto';
                    ultimoTextoCurto = txt;
                    continue;
                }

                if (n.includes('investimento direto')) {
                    blocoInvestimento = 'Investimento Direto';
                    ultimoTextoCurto = txt;
                    continue;
                }

                if (
                    n.includes('regras gerais') ||
                    n.includes('regras agregacao') ||
                    n.includes('informacoes dos ativos')
                ) {
                    tituloTabela = txt;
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
            "score_texto": score_tabela(tab.get("texto", "")),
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


def classificar_tabela(df: pd.DataFrame) -> tuple[str, int]:
    cols = list(df.columns)

    grupos_regras = [
        ["resolucao"],
        ["descricao"],
        ["conjunto"],
        ["criterio"],
        ["limite"],
        ["valor"],
        ["resultado"],
        ["agregacao"],
    ]

    grupos_ativos = [
        ["ativo"],
        ["valor $"],
        ["valor %"],
        ["exposicao"],
        ["operacao"],
        ["tipo instrumento"],
        ["classe ativo"],
        ["emissor"],
        ["publico alvo"],
    ]

    hits_regras = contar_hits_colunas(cols, grupos_regras)
    hits_ativos = contar_hits_colunas(cols, grupos_ativos)

    if hits_regras >= 4:
        return "regras", hits_regras

    if hits_ativos >= 4:
        return "ativos", hits_ativos

    return "outros", max(hits_regras, hits_ativos)


def detectar_tipo_regra_enquadramento(item: dict, df: pd.DataFrame) -> str:
    contexto = " ".join([
        str(item.get("secao_bloco", "")),
        str(item.get("secao_tabela", "")),
        str(item.get("contexto_anterior", "")),
    ])

    contexto_n = normalizar_texto(contexto)

    if "indireto" in contexto_n or "indireta" in contexto_n:
        return "Indireta"

    if "direto" in contexto_n or "direta" in contexto_n:
        return "Direta"

    partes = [str(item.get("texto_tabela", ""))]

    for col in ["Resolução", "Descrição", "Conjunto", "Critério", "Resultado", "Agregação"]:
        if col in df.columns:
            try:
                partes.extend(df[col].dropna().astype(str).head(10).tolist())
            except Exception:
                pass

    texto = normalizar_texto(" ".join(partes))

    if "indireto" in texto or "indireta" in texto:
        return "Indireta"

    if "direto" in texto or "direta" in texto:
        return "Direta"

    return "Não identificado"


def detectar_grupo_regra_enquadramento(item: dict) -> str:
    contexto = " ".join([
        str(item.get("secao_tabela", "")),
        str(item.get("contexto_anterior", "")),
    ])
    n = normalizar_texto(contexto)

    if "regras agregacao" in n or "regras agregação" in n:
        return "Regras Agregação"

    if "regras gerais" in n:
        return "Regras Gerais"

    if "informacoes dos ativos" in n or "informações dos ativos" in n:
        return "Informações dos Ativos"

    return "Não identificado"


def preparar_tabela_final(item: dict, meta_report: dict, data_tag: str) -> pd.DataFrame:
    df = item["df"].copy()

    tipo_regra = detectar_tipo_regra_enquadramento(item, df)
    grupo_regra = detectar_grupo_regra_enquadramento(item)

    df.insert(0, "Workspace", meta_report["workspace"])
    df.insert(1, "Data_Base", data_tag)
    df.insert(2, "CNPJ_Fundo", meta_report["cnpj_fundo"])
    df.insert(3, "Fundo", meta_report["nome_fundo"])
    df.insert(4, "Report_ID", meta_report["report_id"])
    df.insert(5, "Report_URL", meta_report["report_url"])
    df.insert(6, "Tabela_Indice", item["tabela_indice"])
    df.insert(7, "Score_Texto", item["score_texto"])
    df.insert(8, "Tipo_Regra_Enquadramento", tipo_regra)
    df.insert(9, "Grupo_Regra_Enquadramento", grupo_regra)
    df.insert(10, "Secao_Bloco_Everysk", item.get("secao_bloco", ""))
    df.insert(11, "Secao_Tabela_Everysk", item.get("secao_tabela", ""))
    df.insert(12, "Contexto_Tabela_Everysk", item.get("contexto_anterior", ""))

    return df


def processar_report(page, meta_report: dict, data_tag: str) -> dict:
    report_url = meta_report["report_url"]

    print("=" * 100)
    print("PROCESSANDO FUNDO")
    print("=" * 100)
    print("Fundo:", meta_report["nome_fundo"])
    print("CNPJ:", meta_report["cnpj_fundo"])
    print("Report:", report_url)

    resultado = {
        "regras": [],
        "ativos": [],
        "outros": [],
        "logs": [],
    }

    if not report_url:
        resultado["logs"].append({
            **meta_report,
            "status": "ERRO",
            "observacao": "Report sem URL.",
            "qtd_tabelas": 0,
            "qtd_regras": 0,
            "qtd_ativos": 0,
            "qtd_outros": 0,
        })
        return resultado

    try:
        page.goto(report_url, wait_until="domcontentloaded", timeout=120000)
        page.wait_for_timeout(7000)

        # Espera algo de enquadramento, mas não trava se a tela demorar/variar.
        try:
            page.get_by_text("Regras Gerais", exact=False).first.wait_for(timeout=15000)
        except Exception:
            pass

        # Força lazy loading dos widgets/tabelas.
        for _ in range(12):
            page.mouse.wheel(0, 1200)
            page.wait_for_timeout(500)

        for _ in range(12):
            page.mouse.wheel(0, -1200)
            page.wait_for_timeout(300)

        # Mais uma ida ao fim porque alguns widgets renderizam depois do primeiro scroll.
        for _ in range(6):
            page.mouse.wheel(0, 1400)
            page.wait_for_timeout(400)

        tabelas = extrair_tabelas_da_pagina(page)

        qtd_regras = 0
        qtd_ativos = 0
        qtd_outros = 0

        for item in tabelas:
            tipo, hits = classificar_tabela(item["df"])
            df_final = preparar_tabela_final(item, meta_report, data_tag)

            if tipo == "regras":
                resultado["regras"].append(df_final)
                qtd_regras += len(df_final)

            elif tipo == "ativos":
                resultado["ativos"].append(df_final)
                qtd_ativos += len(df_final)

            else:
                df_final.insert(13, "Tipo_Classificacao", tipo)
                df_final.insert(14, "Hits_Classificacao", hits)
                resultado["outros"].append(df_final)
                qtd_outros += len(df_final)

        status = "OK" if qtd_regras > 0 or qtd_ativos > 0 else "SEM_TABELA"

        resultado["logs"].append({
            **meta_report,
            "status": status,
            "observacao": "" if status == "OK" else "Report abriu, mas não foram encontradas tabelas de regras/ativos.",
            "qtd_tabelas": len(tabelas),
            "qtd_regras": qtd_regras,
            "qtd_ativos": qtd_ativos,
            "qtd_outros": qtd_outros,
        })

        print("Tabelas:", len(tabelas), "| Regras:", qtd_regras, "| Ativos:", qtd_ativos, "| Outros:", qtd_outros)
        print()

    except Exception as erro:
        resultado["logs"].append({
            **meta_report,
            "status": "ERRO",
            "observacao": f"{type(erro).__name__}: {erro}",
            "traceback": traceback.format_exc()[:5000],
            "qtd_tabelas": 0,
            "qtd_regras": 0,
            "qtd_ativos": 0,
            "qtd_outros": 0,
        })

        print("ERRO:", type(erro).__name__, erro)
        print(traceback.format_exc())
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
    df_reports: pd.DataFrame,
    df_logs: pd.DataFrame,
    df_regras: pd.DataFrame,
    df_ativos: pd.DataFrame,
    df_outros: pd.DataFrame,
) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    saida = PASTA_SAIDA / f"enquadramento_todos_fundos_{WORKSPACE_REPORTS}_{data_tag}_{timestamp}_PLAYWRIGHT.xlsx"

    resumo = pd.DataFrame([
        {"Item": "Workspace", "Valor": WORKSPACE_REPORTS},
        {"Item": "Data base", "Valor": data_tag},
        {"Item": "Modo extração", "Valor": "Playwright / abertura dos reports no app"},
        {"Item": "Reports encontrados", "Valor": len(df_reports)},
        {"Item": "Fundos processados OK", "Valor": int((df_logs["status"] == "OK").sum()) if not df_logs.empty else 0},
        {"Item": "Fundos sem tabela", "Valor": int((df_logs["status"] == "SEM_TABELA").sum()) if not df_logs.empty else 0},
        {"Item": "Fundos com erro", "Valor": int((df_logs["status"] == "ERRO").sum()) if not df_logs.empty else 0},
        {"Item": "Linhas de regras", "Valor": len(df_regras)},
        {"Item": "Linhas de ativos", "Valor": len(df_ativos)},
        {"Item": "Linhas de outras tabelas", "Valor": len(df_outros)},
    ])

    abas = {
        "Resumo": resumo,
        "Logs": df_logs,
        "Reports_Processados": df_reports,
        "Regras_Consolidado": df_regras,
        "Ativos_Consolidado": df_ativos,
        "Outras_Tabelas": df_outros,
    }

    abas_excel = {}

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        for nome_aba, df in abas.items():
            df_final = preparar_df_para_excel(df)

            if df_final is None or df_final.empty:
                df_final = pd.DataFrame([{"aviso": "Sem dados."}])

            sheet_name = limpar_nome_aba(nome_aba)
            df_final.to_excel(writer, sheet_name=sheet_name, index=False)
            abas_excel[sheet_name] = df_final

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
    print("PRÉ-TRADE | BUSCAR ENQUADRAMENTO EVERYSK | PLAYWRIGHT")
    print("=" * 100)

    data_tag = input("Digite a data-base/tag do Everysk no formato AAAAMMDD: ").strip()

    if not re.fullmatch(r"\d{8}", data_tag):
        raise ValueError("Data inválida. Use o formato AAAAMMDD. Exemplo: 20260520")

    headers = carregar_headers()

    print("=" * 100)
    print("BUSCANDO REPORTS")
    print("=" * 100)

    df_reports = listar_reports_data(headers, data_tag)

    if df_reports.empty:
        raise ValueError(f"Nenhum report encontrado no workspace {WORKSPACE_REPORTS} para #{data_tag}.")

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
    todas_regras = []
    todos_ativos = []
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
        print("Vou abrir o primeiro report.")
        print("Se pedir login, faça login no navegador.")
        print("Depois pressione ENTER no terminal uma única vez.")
        print()

        primeiro_url = df_reports.iloc[0]["report_url"]
        page.goto(primeiro_url, wait_until="domcontentloaded", timeout=120000)

        input("Depois que logar/carregar o primeiro report, pressione ENTER aqui...")

        for _, row in df_reports.iterrows():
            meta = row.to_dict()
            resultado = processar_report(page, meta, data_tag)

            todos_logs.extend(resultado["logs"])
            todas_regras.extend(resultado["regras"])
            todos_ativos.extend(resultado["ativos"])
            todas_outras.extend(resultado["outros"])

        context.close()

    df_logs = pd.DataFrame(todos_logs)
    df_regras = concatenar_lista_dfs(todas_regras)
    df_ativos = concatenar_lista_dfs(todos_ativos)
    df_outros = concatenar_lista_dfs(todas_outras)

    salvar_saida(
        data_tag=data_tag,
        df_reports=df_reports,
        df_logs=df_logs,
        df_regras=df_regras,
        df_ativos=df_ativos,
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
