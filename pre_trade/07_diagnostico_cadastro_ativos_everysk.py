from pathlib import Path
from datetime import datetime
import sqlite3
import re
import pandas as pd

CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"
PASTA_SAIDA = CORE_DIR / "saida" / "validacoes"
PASTA_SAIDA.mkdir(parents=True, exist_ok=True)

TABELA_ATIVOS = "everysk_ativos_consolidado"
TABELA_REGRAS = "everysk_regras_consolidado"


def normalizar_texto(txt) -> str:
    if txt is None:
        return ""
    txt = str(txt).strip().lower()
    for a, b in {
        "ç": "c", "ã": "a", "á": "a", "à": "a", "â": "a",
        "é": "e", "ê": "e", "í": "i", "ó": "o", "ô": "o",
        "õ": "o", "ú": "u",
    }.items():
        txt = txt.replace(a, b)
    return re.sub(r"\s+", " ", txt)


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


def tabela_existe(conn, tabela):
    cur = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name=?",
        (tabela,),
    )
    return cur.fetchone() is not None


def carregar_banco():
    if not BANCO.exists():
        raise FileNotFoundError(f"Banco não encontrado: {BANCO}")

    with sqlite3.connect(BANCO) as conn:
        if not tabela_existe(conn, TABELA_ATIVOS):
            raise ValueError(f"Tabela não encontrada: {TABELA_ATIVOS}")

        ativos = pd.read_sql_query(f'SELECT * FROM "{TABELA_ATIVOS}"', conn)

        if tabela_existe(conn, TABELA_REGRAS):
            regras = pd.read_sql_query(f'SELECT * FROM "{TABELA_REGRAS}"', conn)
        else:
            regras = pd.DataFrame()

    return ativos, regras


def buscar_ativo(ativos, termo):
    termo_n = normalizar_texto(termo)
    if not termo_n:
        raise ValueError("Termo de busca vazio.")

    colunas_preferidas = [
        "Ativo", "Ticker", "Código", "Codigo", "ISIN",
        "Emissor", "Nome", "Descrição", "Descricao"
    ]
    colunas_busca = [c for c in colunas_preferidas if c in ativos.columns]

    if not colunas_busca:
        colunas_busca = list(ativos.columns)

    mask = pd.Series(False, index=ativos.index)

    for col in colunas_busca:
        mask = mask | ativos[col].astype(str).map(normalizar_texto).str.contains(
            re.escape(termo_n), na=False
        )

    return ativos[mask].copy()


def montar_cadastro_unico(encontrados):
    campos = [
        "Ativo", "ISIN", "Ticker", "Emissor",
        "Tipo Emissor", "Tipo_Emissor",
        "Tipo Instrumento", "Tipo_Instrumento",
        "Subtipo Instrumento", "Subtipo_Instrumento",
        "Classe Ativo", "Classe_Ativo",
        "Subclasse Ativo", "Subclasse_Ativo",
        "Público Alvo", "Publico Alvo", "Publico_Alvo",
        "Operação", "Operacao",
    ]
    cols = [c for c in campos if c in encontrados.columns]

    if not cols:
        return pd.DataFrame()

    return encontrados[cols].drop_duplicates().sort_values(cols).reset_index(drop=True)


def montar_por_fundo_data(encontrados):
    campos = [
        "Data_Base", "Fundo", "CNPJ_Fundo",
        "Ativo", "ISIN", "Emissor",
        "Tipo Instrumento", "Subtipo Instrumento",
        "Classe Ativo", "Subclasse Ativo", "Tipo Emissor",
        "Valor $", "Valor %", "Exposição",
    ]
    cols = [c for c in campos if c in encontrados.columns]

    if not cols:
        base = encontrados.copy()
    else:
        base = encontrados[cols].copy()

    for col in ["Valor $", "Valor %", "Exposição"]:
        if col in base.columns:
            base[f"{col}_num"] = base[col].map(parse_numero)

    ordenacao = [c for c in ["Data_Base", "Fundo", "Ativo"] if c in base.columns]
    if ordenacao:
        base = base.sort_values(ordenacao)

    return base.reset_index(drop=True)


def buscar_regras_candidatas(regras, encontrados, termo):
    if regras.empty or encontrados.empty:
        return pd.DataFrame()

    termos = {normalizar_texto(termo)}
    for col in [
        "Ativo", "ISIN", "Emissor",
        "Tipo Instrumento", "Subtipo Instrumento",
        "Classe Ativo", "Subclasse Ativo",
    ]:
        if col in encontrados.columns:
            for valor in encontrados[col].dropna().astype(str).unique():
                v = normalizar_texto(valor)
                if len(v) >= 4:
                    termos.add(v)

    cols = [
        c for c in [
            "Data_Base", "Fundo", "CNPJ_Fundo",
            "Tipo_Regra_Enquadramento", "Grupo_Regra_Enquadramento",
            "Resolução", "Descrição", "Conjunto",
            "Critério", "Limite", "Valor", "Agregação", "Resultado",
        ]
        if c in regras.columns
    ]

    if not cols:
        return pd.DataFrame()

    texto = regras[cols].astype(str).agg(" ".join, axis=1).map(normalizar_texto)
    mask = pd.Series(False, index=regras.index)
    termos_usados = []

    for t in termos:
        if len(t) >= 4:
            m = texto.str.contains(re.escape(t), na=False)
            if m.any():
                mask = mask | m
                termos_usados.append(t)

    base = regras[mask].copy()

    if base.empty:
        return pd.DataFrame()

    base = base[cols].copy()
    base["Termos_Buscados"] = " | ".join(sorted(termos_usados))
    return base.reset_index(drop=True)


def salvar_excel(termo, encontrados, cadastro_unico, por_fundo_data, regras_candidatas, colunas_disponiveis):
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    termo_limpo = re.sub(r"[^A-Za-z0-9_\-]+", "_", termo)[:40]
    saida = PASTA_SAIDA / f"diagnostico_cadastro_ativos_{termo_limpo}_{ts}.xlsx"

    resumo = pd.DataFrame([
        {"Item": "Termo buscado", "Valor": termo},
        {"Item": "Qtd linhas encontradas", "Valor": len(encontrados)},
        {"Item": "Qtd cadastros unicos", "Valor": len(cadastro_unico)},
        {"Item": "Qtd fundos/datas", "Valor": len(por_fundo_data)},
        {"Item": "Qtd regras candidatas", "Valor": len(regras_candidatas)},
    ])

    abas = {
        "Resumo": resumo,
        "Cadastro_Unico": cadastro_unico if not cadastro_unico.empty else pd.DataFrame([{"aviso": "Sem cadastro unico."}]),
        "Por_Fundo_Data": por_fundo_data if not por_fundo_data.empty else pd.DataFrame([{"aviso": "Sem linhas por fundo/data."}]),
        "Ativos_Encontrados": encontrados if not encontrados.empty else pd.DataFrame([{"aviso": "Nenhum ativo encontrado."}]),
        "Regras_Candidatas": regras_candidatas if not regras_candidatas.empty else pd.DataFrame([{"aviso": "Nenhuma regra candidata encontrada por texto."}]),
        "Colunas_Disponiveis": colunas_disponiveis,
    }

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        for nome, df in abas.items():
            aba = nome[:31]
            df.to_excel(writer, sheet_name=aba, index=False)
            ws = writer.sheets[aba]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            for idx, col in enumerate(df.columns, start=1):
                serie = df[col].astype(str).fillna("")
                max_len = max([len(str(col))] + serie.map(len).head(1000).tolist())
                ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = min(max(max_len + 2, 10), 70)

            for cell in ws[1]:
                cell.font = cell.font.copy(bold=True)
                cell.alignment = cell.alignment.copy(horizontal="center", vertical="center", wrap_text=True)

    return saida


def main():
    print("=" * 100)
    print("DIAGNOSTICO DO CADASTRO DE ATIVOS EVERYSK")
    print("=" * 100)
    print("Banco:", BANCO)
    print()

    termo = input("Digite o ativo/ticker/ISIN/emissor para buscar. Ex: VAMO22: ").strip()
    if not termo:
        termo = "VAMO22"

    ativos, regras = carregar_banco()
    encontrados = buscar_ativo(ativos, termo)

    cadastro_unico = montar_cadastro_unico(encontrados)
    por_fundo_data = montar_por_fundo_data(encontrados)
    regras_candidatas = buscar_regras_candidatas(regras, encontrados, termo)
    colunas_disponiveis = pd.DataFrame({"ordem": range(1, len(ativos.columns) + 1), "coluna": list(ativos.columns)})

    saida = salvar_excel(
        termo,
        encontrados,
        cadastro_unico,
        por_fundo_data,
        regras_candidatas,
        colunas_disponiveis,
    )

    print()
    print("=" * 100)
    print("RESULTADO")
    print("=" * 100)
    print("Termo:", termo)
    print("Linhas encontradas:", len(encontrados))
    print("Cadastros unicos:", len(cadastro_unico))
    print("Regras candidatas:", len(regras_candidatas))
    print()
    print("Arquivo gerado:")
    print(saida)


if __name__ == "__main__":
    try:
        main()
    except Exception as erro:
        print("=" * 100)
        print("ERRO")
        print("=" * 100)
        print(type(erro).__name__)
        print(erro)
        raise
