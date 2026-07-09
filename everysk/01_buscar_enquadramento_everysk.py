from pathlib import Path
from datetime import datetime
import os
import re
import json
import string
import traceback
from typing import Any

import requests
import pandas as pd
from dotenv import load_dotenv
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


# =============================================================================
# CONFIGURAÇÕES
# =============================================================================

CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
CAMINHO_ENV = Path(r"X:\EVERYSK\API\.env")

PASTA_SAIDA = CORE_DIR / "saida" / "everysk"
PASTA_LOGS = CORE_DIR / "saida" / "logs"
PASTA_JSON = CORE_DIR / "saida" / "everysk" / "json_reports_api"
PASTA_DIAG = CORE_DIR / "saida" / "everysk" / "diagnostico_api"

for pasta in [PASTA_SAIDA, PASTA_LOGS, PASTA_JSON, PASTA_DIAG]:
    pasta.mkdir(parents=True, exist_ok=True)

API_BASE = "https://api.everysk.com/v2"
APP_BASE = "https://app.everysk.com"

WORKSPACE_REPORTS = "COMPLIANCE"
PAGE_SIZE = 100

LIMITE_REPORTS = None

SALVAR_JSON_BRUTO = True
SALVAR_JSON_SOMENTE_COM_DADOS = False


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


def get_json(
    endpoint: str,
    headers: dict,
    params: dict | None = None,
    raise_error: bool = True,
) -> tuple[dict | list | None, int, str, str]:
    url = API_BASE + endpoint

    response = requests.get(
        url,
        headers=headers,
        params=params or {},
        timeout=180,
    )

    print("GET", response.url, "->", response.status_code)

    texto = response.text or ""

    if response.status_code >= 400:
        print(texto[:1000])

        if raise_error:
            response.raise_for_status()

        return None, response.status_code, texto, response.url

    try:
        return response.json(), response.status_code, texto, response.url
    except Exception:
        if raise_error:
            raise ValueError(f"Resposta não veio em JSON para {response.url}")

        return None, response.status_code, texto, response.url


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

    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = re.sub(r"&nbsp;|&amp;|&lt;|&gt;", " ", txt)
    txt = re.sub(r"\s+", " ", txt)
    return txt.strip()


def limpar_header(valor) -> str:
    txt = str(valor if valor is not None else "")
    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = txt.replace("&nbsp;", " ")
    txt = txt.replace("&amp;", "&")
    txt = re.sub(r"\s+", " ", txt).strip()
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
        col = limpar_header(col)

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
    original = limpar_header(col)
    n = normalizar_texto(original)

    mapa = {
        "resolucao": "Resolução",
        "resolution": "Resolução",
        "rule": "Descrição",
        "rule name": "Descrição",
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
        "threshold": "Limite",
        "constraint": "Critério",
        "valor": "Valor",
        "value": "Valor",
        "current value": "Valor",
        "actual value": "Valor",
        "resultado": "Resultado",
        "result": "Resultado",
        "status": "Resultado",
        "agregacao": "Agregação",
        "aggregation": "Agregação",
        "aggregate": "Agregação",
        "bucket": "Agregação",
        "ativo": "Ativo",
        "asset": "Ativo",
        "asset name": "Ativo",
        "valor $": "Valor $",
        "valor r$": "Valor $",
        "financial value": "Valor $",
        "market value": "Valor $",
        "valor %": "Valor %",
        "exposicao": "Exposição",
        "exposure": "Exposição",
        "operation": "Operação",
        "operacao": "Operação",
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

        data, _, _, _ = get_json("/reports", headers, params, raise_error=True)

        if isinstance(data, dict):
            reports.extend(data.get("reports", []))
            next_page_token = data.get("next_page_token")
        else:
            next_page_token = None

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


def endpoint_tentativas_report(report_id: str) -> list[tuple[str, dict]]:
    """
    Não para no primeiro 200.

    O problema do 01 antigo era que /reports/{id}?with_data=true às vezes retorna
    só metadados. Como era 200, ele parava ali e nunca tentava os endpoints que
    trazem resultado/tabelas.

    Agora o script coleta todos os endpoints 200 e extrai tabelas de todos.
    """
    return [
        (f"/reports/{report_id}", {"workspace": WORKSPACE_REPORTS, "with_data": "true"}),
        (f"/reports/{report_id}", {"workspace": WORKSPACE_REPORTS, "include_data": "true"}),
        (f"/reports/{report_id}", {"workspace": WORKSPACE_REPORTS, "expand": "widgets,data,results,outputs"}),
        (f"/reports/{report_id}", {"workspace": WORKSPACE_REPORTS}),
        (f"/reports/{report_id}/data", {"workspace": WORKSPACE_REPORTS}),
        (f"/reports/{report_id}/results", {"workspace": WORKSPACE_REPORTS}),
        (f"/reports/{report_id}/output", {"workspace": WORKSPACE_REPORTS}),
        (f"/reports/{report_id}/outputs", {"workspace": WORKSPACE_REPORTS}),
        (f"/reports/{report_id}/widgets", {"workspace": WORKSPACE_REPORTS}),
        (f"/reports/{report_id}/blocks", {"workspace": WORKSPACE_REPORTS}),
        (f"/reports/{report_id}/tables", {"workspace": WORKSPACE_REPORTS}),
        (f"/reports/{report_id}", {"with_data": "true"}),
        (f"/reports/{report_id}/data", {}),
        (f"/reports/{report_id}/results", {}),
        (f"/reports/{report_id}/outputs", {}),
        (f"/reports/{report_id}/widgets", {}),
    ]


def buscar_payloads_report_api(headers: dict, report_id: str) -> tuple[list[dict], list[dict]]:
    payloads = []
    logs_endpoint = []

    for endpoint, params in endpoint_tentativas_report(report_id):
        data, status, texto, url = get_json(endpoint, headers, params, raise_error=False)

        log = {
            "endpoint_url": url,
            "status_code": status,
            "tamanho_resposta": len(texto or ""),
            "root_type": type(data).__name__ if data is not None else "",
            "root_keys": " | ".join(list(data.keys())[:50]) if isinstance(data, dict) else "",
            "observacao_endpoint": "",
        }

        if status == 200 and data is not None:
            payloads.append({
                "endpoint_url": url,
                "endpoint": endpoint,
                "params": params,
                "json": data,
            })
            log["observacao_endpoint"] = "OK_JSON"
        elif status == 200:
            log["observacao_endpoint"] = "OK_SEM_JSON"
        else:
            log["observacao_endpoint"] = "ERRO_OU_SEM_ACESSO"

        logs_endpoint.append(log)

    return payloads, logs_endpoint



def coletar_widgets_do_payload(obj: Any, caminho: str = "root") -> list[dict]:
    widgets = []

    if isinstance(obj, dict):
        wid = str(obj.get("id", "") or "").strip()
        relative_url = str(obj.get("relative_url", "") or "").strip()
        absolute_url = str(obj.get("absolute_url", "") or "").strip()
        name = str(obj.get("name", "") or "").strip()

        texto_url = " ".join([relative_url, absolute_url])
        match_url = re.search(r"/widget/([A-Za-z0-9_\-]+)", texto_url)

        if match_url:
            wid_url = match_url.group(1)
            widgets.append({
                "widget_id": wid or wid_url,
                "widget_id_url": wid_url,
                "widget_name": name,
                "widget_relative_url": relative_url,
                "widget_absolute_url": absolute_url,
                "widget_caminho_json": caminho,
            })

        for k, v in obj.items():
            if isinstance(v, (dict, list)):
                widgets.extend(coletar_widgets_do_payload(v, f"{caminho}.{k}"))

    elif isinstance(obj, list):
        for i, item in enumerate(obj):
            if isinstance(item, (dict, list)):
                widgets.extend(coletar_widgets_do_payload(item, f"{caminho}[{i}]"))

    vistos = set()
    saida = []

    for w in widgets:
        chave = w.get("widget_id") or w.get("widget_id_url")
        if not chave or chave in vistos:
            continue
        vistos.add(chave)
        saida.append(w)

    return saida


def endpoint_tentativas_widget(widget_id: str) -> list[tuple[str, dict]]:
    return [
        (f"/widgets/{widget_id}", {"workspace": WORKSPACE_REPORTS, "with_data": "true"}),
        (f"/widgets/{widget_id}", {"workspace": WORKSPACE_REPORTS, "include_data": "true"}),
        (f"/widgets/{widget_id}", {"workspace": WORKSPACE_REPORTS, "expand": "data,results,outputs"}),
        (f"/widgets/{widget_id}", {"workspace": WORKSPACE_REPORTS}),
        (f"/widgets/{widget_id}/data", {"workspace": WORKSPACE_REPORTS}),
        (f"/widgets/{widget_id}/results", {"workspace": WORKSPACE_REPORTS}),
        (f"/widgets/{widget_id}/output", {"workspace": WORKSPACE_REPORTS}),
        (f"/widgets/{widget_id}/outputs", {"workspace": WORKSPACE_REPORTS}),
        (f"/widget/{widget_id}", {"workspace": WORKSPACE_REPORTS, "with_data": "true"}),
        (f"/widget/{widget_id}", {"workspace": WORKSPACE_REPORTS}),
        (f"/widget/{widget_id}/data", {"workspace": WORKSPACE_REPORTS}),
        (f"/widget/{widget_id}/results", {"workspace": WORKSPACE_REPORTS}),
        (f"/widget/{widget_id}/output", {"workspace": WORKSPACE_REPORTS}),
        (f"/widgets/{widget_id}", {"with_data": "true"}),
        (f"/widgets/{widget_id}", {}),
        (f"/widgets/{widget_id}/data", {}),
        (f"/widgets/{widget_id}/results", {}),
        (f"/widgets/{widget_id}/outputs", {}),
    ]


def buscar_payloads_widget_api(headers: dict, widget: dict) -> tuple[list[dict], list[dict]]:
    widget_id = str(widget.get("widget_id") or widget.get("widget_id_url") or "").strip()
    widget_name = str(widget.get("widget_name", "") or "").strip()

    payloads = []
    logs_endpoint = []

    if not widget_id:
        return payloads, logs_endpoint

    for endpoint, params in endpoint_tentativas_widget(widget_id):
        data, status, texto, url = get_json(endpoint, headers, params, raise_error=False)

        log = {
            "endpoint_url": url,
            "status_code": status,
            "tamanho_resposta": len(texto or ""),
            "root_type": type(data).__name__ if data is not None else "",
            "root_keys": " | ".join(list(data.keys())[:50]) if isinstance(data, dict) else "",
            "observacao_endpoint": "",
            "widget_id": widget_id,
            "widget_name": widget_name,
            "widget_relative_url": widget.get("widget_relative_url", ""),
            "widget_absolute_url": widget.get("widget_absolute_url", ""),
        }

        if status == 200 and data is not None:
            payloads.append({
                "endpoint_url": url,
                "endpoint": endpoint,
                "params": params,
                "json": data,
                "widget_id": widget_id,
                "widget_name": widget_name,
                "widget_relative_url": widget.get("widget_relative_url", ""),
                "widget_absolute_url": widget.get("widget_absolute_url", ""),
            })
            log["observacao_endpoint"] = "OK_JSON_WIDGET"
        elif status == 200:
            log["observacao_endpoint"] = "OK_SEM_JSON_WIDGET"
        else:
            log["observacao_endpoint"] = "ERRO_OU_SEM_ACESSO_WIDGET"

        logs_endpoint.append(log)

    return payloads, logs_endpoint


def salvar_json_report(data_tag: str, meta_report: dict, payload: dict, idx: int) -> Path:
    nome_fundo = re.sub(r"[^A-Za-z0-9_\-]+", "_", str(meta_report.get("nome_fundo", "")))[:80]
    report_id = str(meta_report.get("report_id", ""))
    endpoint_limpo = re.sub(r"[^A-Za-z0-9_]+", "_", str(payload.get("endpoint", ""))).strip("_")[:80]
    widget_id = str(payload.get("widget_id", "") or "")
    widget_name = re.sub(r"[^A-Za-z0-9_\-]+", "_", str(payload.get("widget_name", "")))[:50]

    sufixo_widget = ""
    if widget_id:
        sufixo_widget = f"_widget_{widget_name}_{widget_id}"

    caminho = PASTA_JSON / f"{data_tag}_{nome_fundo}_{report_id}_{idx:02d}_{endpoint_limpo}{sufixo_widget}.json"

    with caminho.open("w", encoding="utf-8") as f:
        json.dump(payload.get("json"), f, ensure_ascii=False, indent=2, default=str)

    return caminho


# =============================================================================
# EXTRAÇÃO DE TABELAS DO JSON
# =============================================================================

def score_tabela(texto) -> int:
    texto_n = normalizar_texto(texto)

    palavras = [
        "regras gerais",
        "regras agregacao",
        "investimento direto",
        "resolucao",
        "descricao",
        "criterio",
        "limite",
        "valor",
        "resultado",
        "informacoes dos ativos",
        "ativo",
        "exposicao",
        "tipo instrumento",
        "aggregation",
        "asset",
        "issuer",
        "limit",
        "value",
        "rule",
        "criteria",
    ]

    score = 0

    for palavra in palavras:
        if normalizar_texto(palavra) in texto_n:
            score += 10

    return score


def contar_hits_colunas(colunas, grupos) -> int:
    colunas_norm = [normalizar_texto(c) for c in colunas]
    hits = 0

    for grupo in grupos:
        if any(any(normalizar_texto(alvo) in coluna for alvo in grupo) for coluna in colunas_norm):
            hits += 1

    return hits


def classificar_tabela(df: pd.DataFrame, contexto: str = "", caminho: str = "") -> tuple[str, int]:
    cols = list(df.columns)
    texto_contexto = normalizar_texto(" ".join([contexto, caminho, " ".join(map(str, cols))]))

    grupos_regras = [
        ["resolucao", "resolution"],
        ["descricao", "description", "rule"],
        ["conjunto", "group", "set"],
        ["criterio", "criteria", "criterion"],
        ["limite", "limit", "threshold"],
        ["valor", "value"],
        ["resultado", "result", "status"],
        ["agregacao", "aggregation"],
    ]

    grupos_ativos = [
        ["ativo", "asset"],
        ["valor $", "financial value", "market value"],
        ["valor %"],
        ["exposicao", "exposure"],
        ["operacao", "operation"],
        ["tipo instrumento", "instrument type"],
        ["classe ativo", "asset class"],
        ["emissor", "issuer"],
        ["publico alvo", "target audience"],
    ]

    hits_regras = contar_hits_colunas(cols, grupos_regras)
    hits_ativos = contar_hits_colunas(cols, grupos_ativos)

    if hits_regras >= 4:
        return "regras", hits_regras

    if hits_ativos >= 4:
        return "ativos", hits_ativos

    if "regras" in texto_contexto or "rules" in texto_contexto or "limits" in texto_contexto:
        if hits_regras >= 2:
            return "regras", hits_regras + 2

    if "ativos" in texto_contexto or "assets" in texto_contexto or "portfolio" in texto_contexto:
        if hits_ativos >= 2:
            return "ativos", hits_ativos + 2

    return "outros", max(hits_regras, hits_ativos)


def contexto_dict(d: dict) -> str:
    campos = [
        "title", "name", "label", "caption", "description", "heading",
        "widget_title", "display_name", "section", "block", "type",
        "kind", "table_name", "report_name",
    ]

    partes = []

    for campo in campos:
        valor = d.get(campo)
        if isinstance(valor, (str, int, float)):
            valor_str = limpar_header(valor)
            if valor_str and len(valor_str) <= 300:
                partes.append(valor_str)

    return " | ".join(dict.fromkeys(partes))


def objeto_parece_dataframe_lista_dict(lista: list) -> bool:
    if not lista or not isinstance(lista, list):
        return False

    amostra = lista[:20]

    if not all(isinstance(x, dict) for x in amostra):
        return False

    chaves = set()

    for item in amostra:
        chaves.update(item.keys())

    if len(chaves) < 2:
        return False

    return True


def normalizar_columns_obj(columns: list) -> list[str]:
    saida = []

    for col in columns:
        if isinstance(col, dict):
            nome = (
                col.get("name")
                or col.get("label")
                or col.get("title")
                or col.get("field")
                or col.get("key")
                or col.get("id")
                or str(col)
            )
            saida.append(limpar_header(nome))
        else:
            saida.append(limpar_header(col))

    return make_unique_columns(saida)


def tabela_de_columns_rows(obj: dict) -> pd.DataFrame | None:
    chaves_columns = ["columns", "cols", "headers", "header", "fields", "columnDefs"]
    chaves_rows = ["rows", "rowData", "data", "values", "records", "items"]

    col_key = next((k for k in chaves_columns if k in obj and isinstance(obj.get(k), list)), None)
    row_key = next((k for k in chaves_rows if k in obj and isinstance(obj.get(k), list)), None)

    if not col_key or not row_key:
        return None

    columns = obj.get(col_key) or []
    rows = obj.get(row_key) or []

    if not columns or not rows:
        return None

    colunas = normalizar_columns_obj(columns)

    if objeto_parece_dataframe_lista_dict(rows):
        df = pd.DataFrame(rows)

        # columnDefs / rowData geralmente usam field como nome real.
        if col_key == "columnDefs":
            ren = {}
            for col in columns:
                if isinstance(col, dict):
                    field = col.get("field")
                    label = col.get("headerName") or col.get("name") or col.get("label") or col.get("title")
                    if field and label and field in df.columns:
                        ren[field] = label
            if ren:
                df = df.rename(columns=ren)

        return padronizar_colunas(df)

    if all(isinstance(r, list) for r in rows[:20]):
        try:
            largura = max(len(r) for r in rows[:20] if isinstance(r, list))
            colunas_final = colunas[:largura]
            while len(colunas_final) < largura:
                colunas_final.append(f"coluna_{len(colunas_final) + 1}")
            df = pd.DataFrame(rows, columns=colunas_final)
            return padronizar_colunas(df)
        except Exception:
            return None

    return None


def extrair_plotly_valores(value):
    if value is None:
        return []

    if isinstance(value, dict):
        for k in ["values", "value", "text"]:
            if k in value:
                return extrair_plotly_valores(value.get(k))
        return []

    if isinstance(value, list):
        return value

    return [value]


def tabela_de_plotly_table(obj: dict) -> pd.DataFrame | None:
    """
    Everysk costuma devolver report como widget/Plotly.
    Tabela Plotly:
        {
          "type": "table",
          "header": {"values": [...]},
          "cells": {"values": [[col1...], [col2...]]}
        }
    """
    tipo = normalizar_texto(obj.get("type", ""))

    if tipo != "table":
        return None

    header = obj.get("header") or {}
    cells = obj.get("cells") or {}

    header_values = extrair_plotly_valores(header.get("values") if isinstance(header, dict) else header)
    cell_values = extrair_plotly_valores(cells.get("values") if isinstance(cells, dict) else cells)

    if not header_values or not cell_values:
        return None

    colunas = [limpar_header(x) for x in header_values]

    # Plotly cells.values é lista de colunas.
    if all(isinstance(x, list) for x in cell_values):
        max_len = max(len(x) for x in cell_values) if cell_values else 0

        linhas = []
        for i in range(max_len):
            linha = []
            for col_vals in cell_values:
                if isinstance(col_vals, list) and i < len(col_vals):
                    linha.append(col_vals[i])
                else:
                    linha.append("")
            linhas.append(linha)

        colunas = colunas[:len(cell_values)]
        while len(colunas) < len(cell_values):
            colunas.append(f"coluna_{len(colunas) + 1}")

        df = pd.DataFrame(linhas, columns=make_unique_columns(colunas))
        return padronizar_colunas(df)

    return None


def tabela_de_lista_dict(lista: list) -> pd.DataFrame | None:
    if not objeto_parece_dataframe_lista_dict(lista):
        return None

    df = pd.DataFrame(lista)

    if df.empty or len(df.columns) < 2:
        return None

    # Evita transformar listas de widgets/metadados em tabela principal.
    cols_n = " ".join(normalizar_texto(c) for c in df.columns)
    if "layout" in cols_n and "data" in cols_n and len(df) <= 5:
        return None

    return padronizar_colunas(df)


def tabela_de_lista_listas(lista: list) -> pd.DataFrame | None:
    if not lista or not isinstance(lista, list):
        return None

    if not all(isinstance(x, list) for x in lista[:20]):
        return None

    if len(lista) < 2:
        return None

    header = lista[0]
    body = lista[1:]

    if not header or not body:
        return None

    if len(header) < 2:
        return None

    try:
        df = pd.DataFrame(body, columns=make_unique_columns(header))
        return padronizar_colunas(df)
    except Exception:
        return None


def tabelas_de_html(texto_html: str) -> list[pd.DataFrame]:
    if not isinstance(texto_html, str):
        return []

    if "<table" not in texto_html.lower():
        return []

    try:
        dfs = pd.read_html(texto_html)
    except Exception:
        return []

    return [padronizar_colunas(df) for df in dfs if df is not None and not df.empty]


def tentar_json_string(valor: str):
    if not isinstance(valor, str):
        return None

    v = valor.strip()

    if not v:
        return None

    if not ((v.startswith("{") and v.endswith("}")) or (v.startswith("[") and v.endswith("]"))):
        return None

    try:
        return json.loads(v)
    except Exception:
        return None


def extrair_tabelas_json_recursivo(
    obj: Any,
    caminho: str = "root",
    contexto: str = "",
    profundidade: int = 0,
    max_profundidade: int = 15,
) -> list[dict]:
    if profundidade > max_profundidade:
        return []

    saida = []

    if isinstance(obj, dict):
        contexto_atual = " | ".join([x for x in [contexto, contexto_dict(obj)] if x])

        # 1) Plotly table.
        df_plotly = tabela_de_plotly_table(obj)
        if df_plotly is not None and not df_plotly.empty:
            saida.append({
                "caminho_json": caminho,
                "contexto_api": contexto_atual,
                "df": df_plotly,
                "origem_extracao": "plotly_table",
            })

        # 2) columns/rows, columnDefs/rowData, etc.
        df_cols_rows = tabela_de_columns_rows(obj)
        if df_cols_rows is not None and not df_cols_rows.empty:
            saida.append({
                "caminho_json": caminho,
                "contexto_api": contexto_atual,
                "df": df_cols_rows,
                "origem_extracao": "dict_columns_rows",
            })

        for k, v in obj.items():
            novo_caminho = f"{caminho}.{k}"

            if isinstance(v, str):
                for df_html in tabelas_de_html(v):
                    saida.append({
                        "caminho_json": novo_caminho,
                        "contexto_api": contexto_atual,
                        "df": df_html,
                        "origem_extracao": "html_table",
                    })

                parsed = tentar_json_string(v)

                if parsed is not None:
                    saida.extend(
                        extrair_tabelas_json_recursivo(
                            parsed,
                            caminho=novo_caminho + "[json_string]",
                            contexto=contexto_atual,
                            profundidade=profundidade + 1,
                            max_profundidade=max_profundidade,
                        )
                    )

            elif isinstance(v, (dict, list)):
                saida.extend(
                    extrair_tabelas_json_recursivo(
                        v,
                        caminho=novo_caminho,
                        contexto=contexto_atual,
                        profundidade=profundidade + 1,
                        max_profundidade=max_profundidade,
                    )
                )

    elif isinstance(obj, list):
        df_lista_dict = tabela_de_lista_dict(obj)
        if df_lista_dict is not None and not df_lista_dict.empty:
            saida.append({
                "caminho_json": caminho,
                "contexto_api": contexto,
                "df": df_lista_dict,
                "origem_extracao": "list_dict",
            })

        df_lista_listas = tabela_de_lista_listas(obj)
        if df_lista_listas is not None and not df_lista_listas.empty:
            saida.append({
                "caminho_json": caminho,
                "contexto_api": contexto,
                "df": df_lista_listas,
                "origem_extracao": "list_lists",
            })

        for i, item in enumerate(obj[:10000]):
            if isinstance(item, (dict, list)):
                saida.extend(
                    extrair_tabelas_json_recursivo(
                        item,
                        caminho=f"{caminho}[{i}]",
                        contexto=contexto,
                        profundidade=profundidade + 1,
                        max_profundidade=max_profundidade,
                    )
                )

    return saida


def deduplicar_tabelas_extraidas(tabelas: list[dict]) -> list[dict]:
    vistas = set()
    saida = []

    for item in tabelas:
        df = item["df"]

        if df is None or df.empty:
            continue

        if len(df.columns) < 2:
            continue

        amostra = df.head(30).to_json(orient="split", force_ascii=False, default_handler=str)
        chave = (tuple(map(str, df.columns)), len(df), amostra)

        if chave in vistas:
            continue

        vistas.add(chave)
        saida.append(item)

    return saida


def detectar_tipo_regra_enquadramento(contexto: str, df: pd.DataFrame) -> str:
    contexto_n = normalizar_texto(contexto)

    if "indireto" in contexto_n or "indireta" in contexto_n:
        return "Indireta"

    if "direto" in contexto_n or "direta" in contexto_n:
        return "Direta"

    partes = [contexto]

    for col in ["Resolução", "Descrição", "Conjunto", "Critério", "Resultado", "Agregação"]:
        if col in df.columns:
            try:
                partes.extend(df[col].dropna().astype(str).head(30).tolist())
            except Exception:
                pass

    texto = normalizar_texto(" ".join(partes))

    if "indireto" in texto or "indireta" in texto:
        return "Indireta"

    if "direto" in texto or "direta" in texto:
        return "Direta"

    return "Não identificado"


def detectar_grupo_regra_enquadramento(contexto: str, caminho_json: str) -> str:
    n = normalizar_texto(" ".join([contexto, caminho_json]))

    if "regras agregacao" in n or "regras agregação" in n or "aggregation" in n:
        return "Regras Agregação"

    if "regras gerais" in n or "general rules" in n or "rules" in n:
        return "Regras Gerais"

    if "informacoes dos ativos" in n or "informações dos ativos" in n or "assets" in n or "portfolio" in n:
        return "Informações dos Ativos"

    return "Não identificado"


def preparar_tabela_final_api(item: dict, meta_report: dict, data_tag: str, indice: int) -> pd.DataFrame:
    df = item["df"].copy()
    df = padronizar_colunas(df)

    contexto = item.get("contexto_api", "")
    caminho_json = item.get("caminho_json", "")

    tipo_regra = detectar_tipo_regra_enquadramento(contexto, df)
    grupo_regra = detectar_grupo_regra_enquadramento(contexto, caminho_json)

    df.insert(0, "Workspace", meta_report["workspace"])
    df.insert(1, "Data_Base", data_tag)
    df.insert(2, "CNPJ_Fundo", meta_report["cnpj_fundo"])
    df.insert(3, "Fundo", meta_report["nome_fundo"])
    df.insert(4, "Report_ID", meta_report["report_id"])
    df.insert(5, "Report_URL", meta_report["report_url"])
    df.insert(6, "Tabela_Indice", indice)
    df.insert(7, "Score_Texto", score_tabela(" ".join([contexto, caminho_json, " ".join(map(str, df.columns))])))
    df.insert(8, "Tipo_Regra_Enquadramento", tipo_regra)
    df.insert(9, "Grupo_Regra_Enquadramento", grupo_regra)
    df.insert(10, "Secao_Bloco_Everysk", "")
    df.insert(11, "Secao_Tabela_Everysk", contexto)
    df.insert(12, "Contexto_Tabela_Everysk", caminho_json)
    df.insert(13, "Origem_Extracao", "API")
    df.insert(14, "Caminho_JSON_API", caminho_json)
    df.insert(15, "Tipo_Extracao_API", item.get("origem_extracao", ""))

    return df


def processar_report_api(headers: dict, meta_report: dict, data_tag: str) -> dict:
    report_id = meta_report["report_id"]

    print("=" * 100)
    print("PROCESSANDO FUNDO VIA API + WIDGETS")
    print("=" * 100)
    print("Fundo:", meta_report["nome_fundo"])
    print("CNPJ:", meta_report["cnpj_fundo"])
    print("Report ID:", report_id)
    print("Report URL:", meta_report["report_url"])
    print()

    resultado = {
        "regras": [],
        "ativos": [],
        "outros": [],
        "logs": [],
        "diagnostico_api": [],
    }

    try:
        payloads_report, logs_endpoint_report = buscar_payloads_report_api(headers, report_id)

        for log_ep in logs_endpoint_report:
            resultado["diagnostico_api"].append({
                **meta_report,
                **log_ep,
                "tipo_registro_diagnostico": "ENDPOINT_REPORT",
                "widget_id": "",
                "widget_name": "",
                "widget_relative_url": "",
                "widget_absolute_url": "",
                "tabela_indice": "",
                "tipo_classificacao": "",
                "hits_classificacao": "",
                "linhas": "",
                "colunas": "",
                "caminho_json": "",
                "contexto_api": "",
                "origem_extracao": "",
                "colunas_extraidas": "",
            })

        if not payloads_report:
            resultado["logs"].append({
                **meta_report,
                "status": "ERRO_API",
                "observacao": "Nenhum endpoint de report retornou JSON 200.",
                "qtd_payloads_report_200": 0,
                "qtd_widgets_encontrados": 0,
                "qtd_payloads_widget_200": 0,
                "qtd_tabelas": 0,
                "qtd_regras": 0,
                "qtd_ativos": 0,
                "qtd_outros": 0,
            })
            return resultado

        widgets = []

        for payload in payloads_report:
            widgets.extend(coletar_widgets_do_payload(payload.get("json")))

        vistos_widgets = set()
        widgets_unicos = []

        for w in widgets:
            wid = w.get("widget_id") or w.get("widget_id_url")
            if wid and wid not in vistos_widgets:
                vistos_widgets.add(wid)
                widgets_unicos.append(w)

        payloads_widget = []
        logs_widget = []

        for widget in widgets_unicos:
            pls, logs = buscar_payloads_widget_api(headers, widget)
            payloads_widget.extend(pls)
            logs_widget.extend(logs)

        for log_ep in logs_widget:
            resultado["diagnostico_api"].append({
                **meta_report,
                **log_ep,
                "tipo_registro_diagnostico": "ENDPOINT_WIDGET",
                "tabela_indice": "",
                "tipo_classificacao": "",
                "hits_classificacao": "",
                "linhas": "",
                "colunas": "",
                "caminho_json": "",
                "contexto_api": "",
                "origem_extracao": "",
                "colunas_extraidas": "",
            })

        todos_payloads = []
        todos_payloads.extend(payloads_report)
        todos_payloads.extend(payloads_widget)

        todas_tabelas = []
        json_paths = []

        for idx_payload, payload in enumerate(todos_payloads, start=1):
            json_path = ""

            if SALVAR_JSON_BRUTO:
                caminho_json = salvar_json_report(data_tag, meta_report, payload, idx_payload)
                json_path = str(caminho_json)
                json_paths.append(json_path)

            contexto_payload = str(payload.get("endpoint_url", ""))

            if payload.get("widget_name"):
                contexto_payload += f" | {payload.get('widget_name')}"

            if payload.get("widget_id"):
                contexto_payload += f" | widget_id={payload.get('widget_id')}"

            tabelas_payload = extrair_tabelas_json_recursivo(
                payload.get("json"),
                caminho=f"payload[{idx_payload}]",
                contexto=contexto_payload,
            )

            for tab in tabelas_payload:
                tab["endpoint_url"] = payload.get("endpoint_url", "")
                tab["json_path"] = json_path
                tab["widget_id"] = payload.get("widget_id", "")
                tab["widget_name"] = payload.get("widget_name", "")

            todas_tabelas.extend(tabelas_payload)

        tabelas = deduplicar_tabelas_extraidas(todas_tabelas)

        qtd_regras = 0
        qtd_ativos = 0
        qtd_outros = 0

        for i, item in enumerate(tabelas, start=1):
            df_final = preparar_tabela_final_api(item, meta_report, data_tag, i)

            df_final.insert(16, "Widget_ID", item.get("widget_id", ""))
            df_final.insert(17, "Widget_Nome", item.get("widget_name", ""))

            tipo, hits = classificar_tabela(
                df_final,
                contexto=str(item.get("contexto_api", "")),
                caminho=str(item.get("caminho_json", "")),
            )

            resultado["diagnostico_api"].append({
                **meta_report,
                "endpoint_usado": item.get("endpoint_url", ""),
                "json_path": item.get("json_path", ""),
                "tipo_registro_diagnostico": "TABELA",
                "widget_id": item.get("widget_id", ""),
                "widget_name": item.get("widget_name", ""),
                "widget_relative_url": "",
                "widget_absolute_url": "",
                "tabela_indice": i,
                "tipo_classificacao": tipo,
                "hits_classificacao": hits,
                "linhas": len(df_final),
                "colunas": len(df_final.columns),
                "caminho_json": item.get("caminho_json", ""),
                "contexto_api": item.get("contexto_api", ""),
                "origem_extracao": item.get("origem_extracao", ""),
                "colunas_extraidas": " | ".join(map(str, df_final.columns)),
            })

            if tipo == "regras":
                resultado["regras"].append(df_final)
                qtd_regras += len(df_final)

            elif tipo == "ativos":
                resultado["ativos"].append(df_final)
                qtd_ativos += len(df_final)

            else:
                df_final.insert(18, "Tipo_Classificacao", tipo)
                df_final.insert(19, "Hits_Classificacao", hits)
                resultado["outros"].append(df_final)
                qtd_outros += len(df_final)

        status_final = "OK_API" if (qtd_regras > 0 or qtd_ativos > 0) else "SEM_TABELA_API"

        resultado["logs"].append({
            **meta_report,
            "status": status_final,
            "observacao": "" if status_final == "OK_API" else "Reports/widgets retornaram JSON, mas não encontrei tabelas classificáveis.",
            "qtd_payloads_report_200": len(payloads_report),
            "qtd_widgets_encontrados": len(widgets_unicos),
            "qtd_payloads_widget_200": len(payloads_widget),
            "json_paths": " | ".join(json_paths),
            "qtd_tabelas": len(tabelas),
            "qtd_regras": qtd_regras,
            "qtd_ativos": qtd_ativos,
            "qtd_outros": qtd_outros,
        })

        print("Payloads report 200:", len(payloads_report))
        print("Widgets encontrados:", len(widgets_unicos))
        print("Payloads widget 200:", len(payloads_widget))
        print("Tabelas:", len(tabelas), "| Regras:", qtd_regras, "| Ativos:", qtd_ativos, "| Outros:", qtd_outros)
        print()

    except Exception as erro:
        resultado["logs"].append({
            **meta_report,
            "status": "ERRO",
            "observacao": f"{type(erro).__name__}: {erro}",
            "traceback": traceback.format_exc()[:5000],
            "qtd_payloads_report_200": 0,
            "qtd_widgets_encontrados": 0,
            "qtd_payloads_widget_200": 0,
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
    df_diagnostico_api: pd.DataFrame,
) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    saida = PASTA_SAIDA / f"enquadramento_todos_fundos_{WORKSPACE_REPORTS}_{data_tag}_{timestamp}_API_V3.xlsx"

    resumo = pd.DataFrame([
        {"Item": "Workspace", "Valor": WORKSPACE_REPORTS},
        {"Item": "Data base", "Valor": data_tag},
        {"Item": "Modo extração", "Valor": "API report + widgets + parser Plotly/JSON"},
        {"Item": "Reports encontrados", "Valor": len(df_reports)},
        {"Item": "Fundos processados OK API", "Valor": int((df_logs["status"] == "OK_API").sum()) if not df_logs.empty else 0},
        {"Item": "Fundos sem tabela API", "Valor": int((df_logs["status"] == "SEM_TABELA_API").sum()) if not df_logs.empty else 0},
        {"Item": "Fundos com erro", "Valor": int(df_logs["status"].astype(str).str.contains("ERRO", na=False).sum()) if not df_logs.empty else 0},
        {"Item": "Linhas de regras", "Valor": len(df_regras)},
        {"Item": "Linhas de ativos", "Valor": len(df_ativos)},
        {"Item": "Linhas de outras tabelas", "Valor": len(df_outros)},
        {"Item": "Linhas diagnóstico API", "Valor": len(df_diagnostico_api)},
    ])

    abas = {
        "Resumo": resumo,
        "Logs": df_logs,
        "Reports_Processados": df_reports,
        "Regras_Consolidado": df_regras,
        "Ativos_Consolidado": df_ativos,
        "Outras_Tabelas": df_outros,
        "Diagnostico_API": df_diagnostico_api,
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
    print("PRÉ-TRADE | BUSCAR ENQUADRAMENTO EVERYSK VIA API V3")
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
    todos_diagnosticos_api = []

    for _, row in df_reports.iterrows():
        meta = row.to_dict()
        resultado = processar_report_api(headers, meta, data_tag)

        todos_logs.extend(resultado["logs"])
        todas_regras.extend(resultado["regras"])
        todos_ativos.extend(resultado["ativos"])
        todas_outras.extend(resultado["outros"])
        todos_diagnosticos_api.extend(resultado["diagnostico_api"])

    df_logs = pd.DataFrame(todos_logs)
    df_regras = concatenar_lista_dfs(todas_regras)
    df_ativos = concatenar_lista_dfs(todos_ativos)
    df_outros = concatenar_lista_dfs(todas_outras)
    df_diagnostico_api = pd.DataFrame(todos_diagnosticos_api)

    salvar_saida(
        data_tag=data_tag,
        df_reports=df_reports,
        df_logs=df_logs,
        df_regras=df_regras,
        df_ativos=df_ativos,
        df_outros=df_outros,
        df_diagnostico_api=df_diagnostico_api,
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
