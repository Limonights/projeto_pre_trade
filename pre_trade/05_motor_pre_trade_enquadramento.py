from pathlib import Path
from datetime import datetime
import sqlite3
import re
import pandas as pd


CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO = CORE_DIR / "banco" / "pre_trade.sqlite"
PASTA_SAIDA = CORE_DIR / "saida" / "validacoes"

PASTA_SAIDA.mkdir(parents=True, exist_ok=True)

TABELA_REGRAS = "everysk_regras_consolidado"

LIMIAR_PROXIMO_LIMITE = 0.90
FOLGA_PP_ATENCAO = 2.0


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


def tabela_existe(conn: sqlite3.Connection, tabela: str) -> bool:
    query = """
        SELECT name
        FROM sqlite_master
        WHERE type = 'table'
          AND name = ?
    """
    cur = conn.execute(query, (tabela,))
    return cur.fetchone() is not None


def encontrar_coluna(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    mapa = {normalizar_texto(c): c for c in df.columns}

    for candidato in candidatos:
        chave = normalizar_texto(candidato)
        if chave in mapa:
            return mapa[chave]

    return None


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


def classificar_status_regra(row: pd.Series) -> str:
    criterio = row.get("Critério", "")
    limite = row.get("limite_num", None)
    valor = row.get("valor_num", None)

    c = normalizar_texto(criterio)

    # Regra proibida normalmente vem com Limite = "-".
    # Para Prohibited, o teste correto é olhar o Valor:
    # valor == 0 -> OK; valor != 0 -> estourado.
    if "prohibited" in c or "proibido" in c:
        if valor is None:
            return "NÃO NUMÉRICO"
        if abs(valor) > 0:
            return "ESTOURADO / PROIBIDO COM VALOR"
        return "OK"

    if not criterio_tem_limite(criterio):
        return "SEM CRITÉRIO"

    if limite is None or valor is None:
        return "NÃO NUMÉRICO"

    if "lessorequal" in c or "menor" in c or "<=" in c:
        if valor > limite:
            return "ESTOURADO / ACIMA DO LIMITE"

        uso = valor / limite if limite else None
        folga_pp = limite - valor

        if uso is not None and uso >= LIMIAR_PROXIMO_LIMITE:
            return "PRÓXIMO DO LIMITE"

        if folga_pp <= FOLGA_PP_ATENCAO:
            return "ATENÇÃO"

        return "OK"

    if "greaterorequal" in c or "maior" in c or ">=" in c:
        if valor < limite:
            return "ESTOURADO / ABAIXO DO MÍNIMO"

        folga_pp = valor - limite

        if folga_pp <= FOLGA_PP_ATENCAO:
            return "ATENÇÃO"

        return "OK"

    return "REGRA COM CRITÉRIO NÃO MAPEADO"


def recomendar_acao(status: str) -> str:
    status_n = normalizar_texto(status)

    if status_n == "ok":
        return "Sem ação"

    if status_n == "sem criterio":
        return "Regra informativa / sem limite numérico"

    if status_n == "atencao":
        return "Revisar antes de operar"

    if status_n == "proximo do limite":
        return "Revisar antes de operar; avaliar impacto de qualquer nova ordem"

    if "estourado" in status_n:
        return "Bloquear pré-trade ou escalar para Compliance/Risco"

    if status_n == "nao numerico":
        return "Revisar parse/regra no Everysk"

    if "nao mapeado" in status_n:
        return "Mapear critério antes de usar no motor"

    return "Revisar"


def classificar_prioridade(status: str) -> int:
    status_n = normalizar_texto(status)

    if "estourado" in status_n:
        return 1

    if status_n == "proximo do limite":
        return 2

    if status_n == "atencao":
        return 3

    if status_n == "nao numerico":
        return 4

    if "nao mapeado" in status_n:
        return 5

    if status_n == "ok":
        return 6

    if status_n == "sem criterio":
        return 7

    return 9


def carregar_regras() -> pd.DataFrame:
    if not BANCO.exists():
        raise FileNotFoundError(f"Banco não encontrado: {BANCO}")

    with sqlite3.connect(BANCO) as conn:
        if not tabela_existe(conn, TABELA_REGRAS):
            raise ValueError(f"Tabela não encontrada no banco: {TABELA_REGRAS}")

        df = pd.read_sql_query(f'SELECT * FROM "{TABELA_REGRAS}"', conn)

    if df.empty:
        raise ValueError(f"Tabela {TABELA_REGRAS} está vazia.")

    return df


def listar_datas(df: pd.DataFrame) -> list[str]:
    if "Data_Base" not in df.columns:
        return []

    return sorted(df["Data_Base"].dropna().astype(str).unique().tolist())


def listar_fundos(df: pd.DataFrame, data_base: str | None = None) -> pd.DataFrame:
    base = df.copy()

    if data_base and "Data_Base" in base.columns:
        base = base[base["Data_Base"].astype(str) == str(data_base)]

    colunas = [c for c in ["Data_Base", "Fundo", "CNPJ_Fundo"] if c in base.columns]

    if not colunas:
        return pd.DataFrame()

    return (
        base[colunas]
        .drop_duplicates()
        .sort_values(colunas)
        .reset_index(drop=True)
    )


def escolher_data_base(df: pd.DataFrame) -> str:
    datas = listar_datas(df)

    if not datas:
        raise ValueError("Nenhuma Data_Base encontrada na tabela de regras.")

    print("=" * 100)
    print("DATAS DISPONÍVEIS")
    print("=" * 100)

    for i, data in enumerate(datas, start=1):
        print(f"{i:02d} - {data}")

    print()
    escolha = input("Digite a data-base desejada ou pressione ENTER para usar a mais recente: ").strip()

    if not escolha:
        return datas[-1]

    if escolha.isdigit() and len(escolha) <= 2:
        idx = int(escolha) - 1
        if 0 <= idx < len(datas):
            return datas[idx]

    if escolha in datas:
        return escolha

    raise ValueError(f"Data-base não encontrada: {escolha}")


def escolher_fundo(df: pd.DataFrame, data_base: str) -> tuple[str, str]:
    fundos = listar_fundos(df, data_base)

    if fundos.empty:
        raise ValueError(f"Nenhum fundo encontrado para Data_Base={data_base}")

    print("=" * 100)
    print("FUNDOS DISPONÍVEIS")
    print("=" * 100)

    for i, row in fundos.head(100).iterrows():
        fundo = row.get("Fundo", "")
        cnpj = row.get("CNPJ_Fundo", "")
        print(f"{i + 1:02d} - {fundo} | {cnpj}")

    if len(fundos) > 100:
        print(f"... exibindo 100 de {len(fundos)} fundos.")

    print()
    busca = input("Digite parte do nome do fundo/CNPJ ou o número da lista: ").strip()

    if not busca:
        raise ValueError("É necessário informar um fundo.")

    if busca.isdigit():
        idx = int(busca) - 1
        if 0 <= idx < len(fundos):
            row = fundos.iloc[idx]
            return str(row.get("Fundo", "")), str(row.get("CNPJ_Fundo", ""))

    b = normalizar_texto(busca)
    busca_cnpj = busca.replace(".", "").replace("/", "").replace("-", "")

    mask_nome = fundos["Fundo"].astype(str).map(normalizar_texto).str.contains(b, na=False) if "Fundo" in fundos.columns else False
    mask_cnpj = fundos["CNPJ_Fundo"].astype(str).str.contains(busca_cnpj, na=False) if "CNPJ_Fundo" in fundos.columns else False

    encontrados = fundos[mask_nome | mask_cnpj].copy()

    if encontrados.empty:
        raise ValueError(f"Nenhum fundo encontrado para busca: {busca}")

    if len(encontrados) == 1:
        row = encontrados.iloc[0]
        return str(row.get("Fundo", "")), str(row.get("CNPJ_Fundo", ""))

    print()
    print("Mais de um fundo encontrado:")
    for i, row in encontrados.head(50).iterrows():
        fundo = row.get("Fundo", "")
        cnpj = row.get("CNPJ_Fundo", "")
        print(f"{i} - {fundo} | {cnpj}")

    escolha = input("Digite o índice exato do fundo desejado: ").strip()

    if not escolha.isdigit():
        raise ValueError("Escolha inválida.")

    idx = int(escolha)

    if idx not in encontrados.index:
        raise ValueError("Índice escolhido não está na lista.")

    row = encontrados.loc[idx]
    return str(row.get("Fundo", "")), str(row.get("CNPJ_Fundo", ""))


def preparar_regras_diagnostico(df: pd.DataFrame, data_base: str, fundo: str, cnpj_fundo: str) -> pd.DataFrame:
    base = df.copy()

    if "Data_Base" in base.columns:
        base = base[base["Data_Base"].astype(str) == str(data_base)]

    if cnpj_fundo and "CNPJ_Fundo" in base.columns:
        base = base[base["CNPJ_Fundo"].astype(str) == str(cnpj_fundo)]
    elif fundo and "Fundo" in base.columns:
        base = base[base["Fundo"].astype(str) == str(fundo)]

    if base.empty:
        raise ValueError("Nenhuma regra encontrada para a seleção.")

    col_limite = encontrar_coluna(base, ["Limite"])
    col_valor = encontrar_coluna(base, ["Valor"])
    col_criterio = encontrar_coluna(base, ["Critério", "Criterio"])

    if col_limite and col_limite != "Limite":
        base["Limite"] = base[col_limite]

    if col_valor and col_valor != "Valor":
        base["Valor"] = base[col_valor]

    if col_criterio and col_criterio != "Critério":
        base["Critério"] = base[col_criterio]

    if "Limite" not in base.columns:
        base["Limite"] = None

    if "Valor" not in base.columns:
        base["Valor"] = None

    if "Critério" not in base.columns:
        base["Critério"] = None

    base["limite_num"] = base["Limite"].map(parse_numero)
    base["valor_num"] = base["Valor"].map(parse_numero)

    base["folga_num"] = base.apply(
        lambda r: None if r["limite_num"] is None or r["valor_num"] is None else r["limite_num"] - r["valor_num"],
        axis=1
    )

    base["uso_limite"] = base.apply(
        lambda r: None if r["limite_num"] in [None, 0] or r["valor_num"] is None else r["valor_num"] / r["limite_num"],
        axis=1
    )

    base["Status_Pre_Trade"] = base.apply(classificar_status_regra, axis=1)
    base["Acao_Recomendada"] = base["Status_Pre_Trade"].map(recomendar_acao)
    base["Prioridade_Status"] = base["Status_Pre_Trade"].map(classificar_prioridade)

    colunas_prioritarias = [
        "Data_Base",
        "Fundo",
        "CNPJ_Fundo",
        "Tipo_Regra_Enquadramento",
        "Grupo_Regra_Enquadramento",
        "Status_Pre_Trade",
        "Acao_Recomendada",
        "Prioridade_Status",
        "Secao_Bloco_Everysk",
        "Secao_Tabela_Everysk",
        "Resolução",
        "Descrição",
        "Conjunto",
        "Critério",
        "Limite",
        "Valor",
        "Agregação",
        "Resultado",
        "limite_num",
        "valor_num",
        "folga_num",
        "uso_limite",
        "Report_URL",
    ]

    colunas_existentes = [c for c in colunas_prioritarias if c in base.columns]
    demais = [c for c in base.columns if c not in colunas_existentes]

    base = base[colunas_existentes + demais]

    ordenacao = [
        c for c in [
            "Prioridade_Status",
            "Tipo_Regra_Enquadramento",
            "Grupo_Regra_Enquadramento",
            "Resolução",
            "Descrição",
        ]
        if c in base.columns
    ]

    if ordenacao:
        base = base.sort_values(ordenacao)

    return base.reset_index(drop=True)


def montar_resumo(df_diag: pd.DataFrame, data_base: str, fundo: str, cnpj_fundo: str) -> pd.DataFrame:
    linhas = [
        {"Item": "Data_Base", "Valor": data_base},
        {"Item": "Fundo", "Valor": fundo},
        {"Item": "CNPJ_Fundo", "Valor": cnpj_fundo},
        {"Item": "Total de regras", "Valor": len(df_diag)},
    ]

    if "Tipo_Regra_Enquadramento" in df_diag.columns:
        for tipo, qtd in df_diag["Tipo_Regra_Enquadramento"].fillna("Não informado").value_counts().items():
            linhas.append({"Item": f"Qtd tipo regra - {tipo}", "Valor": int(qtd)})

    if "Grupo_Regra_Enquadramento" in df_diag.columns:
        for grupo, qtd in df_diag["Grupo_Regra_Enquadramento"].fillna("Não informado").value_counts().items():
            linhas.append({"Item": f"Qtd grupo regra - {grupo}", "Valor": int(qtd)})

    if "Status_Pre_Trade" in df_diag.columns:
        for status, qtd in df_diag["Status_Pre_Trade"].fillna("Não informado").value_counts().items():
            linhas.append({"Item": f"Qtd status - {status}", "Valor": int(qtd)})

    return pd.DataFrame(linhas)


def montar_resumo_por_grupo(df_diag: pd.DataFrame) -> pd.DataFrame:
    colunas = [
        c for c in [
            "Tipo_Regra_Enquadramento",
            "Grupo_Regra_Enquadramento",
            "Status_Pre_Trade",
            "Acao_Recomendada",
        ]
        if c in df_diag.columns
    ]

    if not colunas:
        return pd.DataFrame()

    return (
        df_diag
        .groupby(colunas, dropna=False)
        .size()
        .reset_index(name="qtd_regras")
        .sort_values(colunas)
    )


def filtrar_regras_alerta(df_diag: pd.DataFrame) -> pd.DataFrame:
    if "Status_Pre_Trade" not in df_diag.columns:
        return pd.DataFrame()

    status_alerta = [
        "ATENÇÃO",
        "PRÓXIMO DO LIMITE",
        "ESTOURADO / ACIMA DO LIMITE",
        "ESTOURADO / ABAIXO DO MÍNIMO",
        "ESTOURADO / PROIBIDO COM VALOR",
        "REGRA COM CRITÉRIO NÃO MAPEADO",
        "NÃO NUMÉRICO",
    ]

    return df_diag[df_diag["Status_Pre_Trade"].isin(status_alerta)].copy()


def montar_top_regras_com_limite(df_diag: pd.DataFrame) -> pd.DataFrame:
    base = df_diag.copy()

    if "uso_limite" not in base.columns:
        return pd.DataFrame()

    base = base[base["uso_limite"].notna()].copy()

    if base.empty:
        return pd.DataFrame()

    base = base.sort_values("uso_limite", ascending=False)

    colunas = [
        c for c in [
            "Data_Base",
            "Fundo",
            "Tipo_Regra_Enquadramento",
            "Grupo_Regra_Enquadramento",
            "Status_Pre_Trade",
            "Acao_Recomendada",
            "Resolução",
            "Descrição",
            "Critério",
            "Limite",
            "Valor",
            "folga_num",
            "uso_limite",
        ]
        if c in base.columns
    ]

    return base[colunas].head(50)


def ajustar_excel(writer, abas: dict[str, pd.DataFrame]) -> None:
    for nome_aba, df in abas.items():
        ws = writer.sheets[nome_aba]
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


def salvar_excel(df_diag: pd.DataFrame, data_base: str, fundo: str, cnpj_fundo: str) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    fundo_limpo = re.sub(r"[^A-Za-z0-9_\-]+", "_", fundo)[:50]
    saida = PASTA_SAIDA / f"diagnostico_regras_pre_trade_{data_base}_{fundo_limpo}_{timestamp}.xlsx"

    resumo = montar_resumo(df_diag, data_base, fundo, cnpj_fundo)
    resumo_grupo = montar_resumo_por_grupo(df_diag)
    alertas = filtrar_regras_alerta(df_diag)
    top_limites = montar_top_regras_com_limite(df_diag)

    abas = {
        "Resumo": resumo,
        "Resumo_por_Grupo": resumo_grupo if not resumo_grupo.empty else pd.DataFrame([{"aviso": "Sem dados."}]),
        "Alertas": alertas if not alertas.empty else pd.DataFrame([{"aviso": "Sem alertas."}]),
        "Top_Uso_Limite": top_limites if not top_limites.empty else pd.DataFrame([{"aviso": "Sem regras com limite numérico."}]),
        "Regras_Diagnostico": df_diag,
    }

    if "Tipo_Regra_Enquadramento" in df_diag.columns:
        for tipo in ["Direta", "Indireta"]:
            df_tipo = df_diag[df_diag["Tipo_Regra_Enquadramento"].astype(str).str.lower() == tipo.lower()].copy()
            if not df_tipo.empty:
                abas[f"Regras_{tipo}"] = df_tipo

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        abas_excel = {}

        for nome_aba, df in abas.items():
            nome = nome_aba[:31]
            df.to_excel(writer, sheet_name=nome, index=False)
            abas_excel[nome] = df

        ajustar_excel(writer, abas_excel)

    return saida


def main():
    print("=" * 100)
    print("PRÉ-TRADE | MOTOR DIAGNÓSTICO DE ENQUADRAMENTO")
    print("=" * 100)
    print("Banco:", BANCO)
    print()

    df = carregar_regras()

    data_base = escolher_data_base(df)
    fundo, cnpj_fundo = escolher_fundo(df, data_base)

    print()
    print("=" * 100)
    print("SELEÇÃO")
    print("=" * 100)
    print("Data_Base:", data_base)
    print("Fundo:", fundo)
    print("CNPJ_Fundo:", cnpj_fundo)
    print()

    df_diag = preparar_regras_diagnostico(df, data_base, fundo, cnpj_fundo)

    saida = salvar_excel(df_diag, data_base, fundo, cnpj_fundo)

    print("=" * 100)
    print("DIAGNÓSTICO GERADO")
    print("=" * 100)
    print("Total de regras:", len(df_diag))

    if "Status_Pre_Trade" in df_diag.columns:
        print()
        print("Resumo por status:")
        print(df_diag["Status_Pre_Trade"].value_counts(dropna=False).to_string())

    print()
    print("Arquivo gerado:")
    print(saida)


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
