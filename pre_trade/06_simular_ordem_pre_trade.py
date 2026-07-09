from pathlib import Path
from datetime import datetime
import sqlite3
import re

import pandas as pd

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
# UTILITÁRIOS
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
        return "Sem ação"

    if s == "sem criterio":
        return "Regra informativa / sem limite numérico"

    if "alerta" in s or "atencao" in s:
        return "Revisar antes de operar"

    if "reprovado" in s:
        return "Bloquear pré-trade ou escalar para Compliance/Risco"

    if "nao numerico" in s:
        return "Revisar parse/regra"

    if "nao mapeado" in s:
        return "Mapear critério antes de usar no motor"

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


# =============================================================================
# LEITURA DO BANCO
# =============================================================================

def carregar_tabelas() -> tuple[pd.DataFrame, pd.DataFrame]:
    if not BANCO.exists():
        raise FileNotFoundError(f"Banco não encontrado: {BANCO}")

    with sqlite3.connect(BANCO) as conn:
        if not tabela_existe(conn, TABELA_REGRAS):
            raise ValueError(f"Tabela não encontrada no banco: {TABELA_REGRAS}")

        if not tabela_existe(conn, TABELA_ATIVOS):
            raise ValueError(f"Tabela não encontrada no banco: {TABELA_ATIVOS}")

        regras = pd.read_sql_query(f'SELECT * FROM "{TABELA_REGRAS}"', conn)
        ativos = pd.read_sql_query(f'SELECT * FROM "{TABELA_ATIVOS}"', conn)

    if regras.empty:
        raise ValueError("Tabela de regras está vazia.")

    if ativos.empty:
        raise ValueError("Tabela de ativos está vazia.")

    return regras, ativos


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


# =============================================================================
# INTERAÇÃO
# =============================================================================

def escolher_data_base(regras: pd.DataFrame) -> str:
    datas = listar_datas(regras)

    if not datas:
        raise ValueError("Nenhuma Data_Base encontrada.")

    print("=" * 100)
    print("DATAS DISPONÍVEIS")
    print("=" * 100)

    for i, data in enumerate(datas, start=1):
        print(f"{i:02d} - {data}")

    print()
    escolha = input("Digite a data-base desejada ou ENTER para a mais recente: ").strip()

    if not escolha:
        return datas[-1]

    if escolha.isdigit() and len(escolha) <= 2:
        idx = int(escolha) - 1
        if 0 <= idx < len(datas):
            return datas[idx]

    if escolha in datas:
        return escolha

    raise ValueError(f"Data-base não encontrada: {escolha}")


def escolher_fundo(regras: pd.DataFrame, data_base: str) -> tuple[str, str]:
    fundos = listar_fundos(regras, data_base)

    if fundos.empty:
        raise ValueError(f"Nenhum fundo encontrado para {data_base}")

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
    busca = input("Digite parte do nome do fundo/CNPJ ou número da lista: ").strip()

    if not busca:
        raise ValueError("É necessário informar um fundo.")

    if busca.isdigit():
        idx = int(busca) - 1
        if 0 <= idx < len(fundos):
            row = fundos.iloc[idx]
            return str(row.get("Fundo", "")), str(row.get("CNPJ_Fundo", ""))

    b = normalizar_texto(busca)
    busca_cnpj = limpar_cnpj(busca)

    mask_nome = fundos["Fundo"].astype(str).map(normalizar_texto).str.contains(b, na=False) if "Fundo" in fundos.columns else False
    mask_cnpj = fundos["CNPJ_Fundo"].astype(str).map(limpar_cnpj).str.contains(busca_cnpj, na=False) if "CNPJ_Fundo" in fundos.columns else False

    encontrados = fundos[mask_nome | mask_cnpj].copy()

    if encontrados.empty:
        raise ValueError(f"Nenhum fundo encontrado para busca: {busca}")

    if len(encontrados) == 1:
        row = encontrados.iloc[0]
        return str(row.get("Fundo", "")), str(row.get("CNPJ_Fundo", ""))

    print()
    print("Mais de um fundo encontrado:")
    for i, row in encontrados.head(50).iterrows():
        print(f"{i} - {row.get('Fundo', '')} | {row.get('CNPJ_Fundo', '')}")

    escolha = input("Digite o índice exato do fundo desejado: ").strip()

    if not escolha.isdigit():
        raise ValueError("Escolha inválida.")

    idx = int(escolha)

    if idx not in encontrados.index:
        raise ValueError("Índice escolhido não está na lista.")

    row = encontrados.loc[idx]
    return str(row.get("Fundo", "")), str(row.get("CNPJ_Fundo", ""))


def perguntar_ordem() -> dict:
    print("=" * 100)
    print("DADOS DA ORDEM")
    print("=" * 100)

    ativo = input("Ativo/Ticker/Código da ordem: ").strip()
    emissor = input("Emissor da ordem: ").strip()
    tipo_instrumento = input("Tipo Instrumento. Ex: Corporate Bond, Fund, Stock: ").strip()
    subtipo_instrumento = input("Subtipo Instrumento. Ex: Debenture, FIDC, FII: ").strip()
    classe_ativo = input("Classe Ativo. Ex: Fixed Income, Equity: ").strip()
    subclasse_ativo = input("Subclasse Ativo. Ex: Private Fixed Income: ").strip()
    valor_txt = input("Valor financeiro da ordem. Ex: 1000000: ").strip()

    valor = parse_numero(valor_txt)

    if valor is None:
        raise ValueError("Valor financeiro inválido.")

    return {
        "Ativo_Ordem": ativo,
        "Emissor_Ordem": emissor,
        "Tipo_Instrumento_Ordem": tipo_instrumento,
        "Subtipo_Instrumento_Ordem": subtipo_instrumento,
        "Classe_Ativo_Ordem": classe_ativo,
        "Subclasse_Ativo_Ordem": subclasse_ativo,
        "Valor_Ordem": valor,
    }


# =============================================================================
# PREPARAÇÃO DE BASES
# =============================================================================

def filtrar_base_fundo(df: pd.DataFrame, data_base: str, fundo: str, cnpj_fundo: str) -> pd.DataFrame:
    base = df.copy()

    if "Data_Base" in base.columns:
        base = base[base["Data_Base"].astype(str) == str(data_base)]

    if cnpj_fundo and "CNPJ_Fundo" in base.columns:
        base = base[base["CNPJ_Fundo"].astype(str) == str(cnpj_fundo)]
    elif fundo and "Fundo" in base.columns:
        base = base[base["Fundo"].astype(str) == str(fundo)]

    return base.copy()


def preparar_ativos(ativos: pd.DataFrame, data_base: str, fundo: str, cnpj_fundo: str) -> pd.DataFrame:
    base = filtrar_base_fundo(ativos, data_base, fundo, cnpj_fundo)

    if base.empty:
        raise ValueError("Nenhum ativo encontrado para a seleção.")

    col_valor = encontrar_coluna(base, ["Valor $", "Valor", "valor $"])
    col_exposicao = encontrar_coluna(base, ["Exposição", "Exposicao"])
    col_valor_pct = encontrar_coluna(base, ["Valor %"])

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


def preparar_regras(regras: pd.DataFrame, data_base: str, fundo: str, cnpj_fundo: str) -> pd.DataFrame:
    base = filtrar_base_fundo(regras, data_base, fundo, cnpj_fundo)

    if base.empty:
        raise ValueError("Nenhuma regra encontrada para a seleção.")

    if "Limite" not in base.columns:
        base["Limite"] = None

    if "Valor" not in base.columns:
        base["Valor"] = None

    if "Critério" not in base.columns:
        base["Critério"] = None

    base["limite_num"] = base["Limite"].map(parse_numero)
    base["valor_atual_num"] = base["Valor"].map(parse_numero)

    return base


def calcular_pl_estimado(ativos_fundo: pd.DataFrame) -> float:
    if "valor_financeiro_num" not in ativos_fundo.columns:
        return 0.0

    # Em geral o Everysk traz linha Total. Preferimos essa linha.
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
# MATCH DE REGRAS IMPACTADAS
# =============================================================================

def texto_ordem(ordem: dict) -> str:
    return normalizar_texto(
        " ".join([
            ordem.get("Ativo_Ordem", ""),
            ordem.get("Emissor_Ordem", ""),
            ordem.get("Tipo_Instrumento_Ordem", ""),
            ordem.get("Subtipo_Instrumento_Ordem", ""),
            ordem.get("Classe_Ativo_Ordem", ""),
            ordem.get("Subclasse_Ativo_Ordem", ""),
        ])
    )


def regra_pode_ser_impactada(row: pd.Series, ordem: dict) -> tuple[bool, str]:
    """
    Heurística inicial de mapeamento.
    Retorna: (impacta, motivo)
    """
    resolucao = normalizar_texto(row.get("Resolução", ""))
    descricao = normalizar_texto(row.get("Descrição", ""))
    conjunto = normalizar_texto(row.get("Conjunto", ""))
    grupo = normalizar_texto(row.get("Grupo_Regra_Enquadramento", ""))

    texto_regra = f"{resolucao} {descricao} {conjunto} {grupo}"
    texto_o = texto_ordem(ordem)

    emissor = normalizar_texto(ordem.get("Emissor_Ordem", ""))
    tipo = normalizar_texto(ordem.get("Tipo_Instrumento_Ordem", ""))
    subtipo = normalizar_texto(ordem.get("Subtipo_Instrumento_Ordem", ""))
    classe = normalizar_texto(ordem.get("Classe_Ativo_Ordem", ""))
    subclasse = normalizar_texto(ordem.get("Subclasse_Ativo_Ordem", ""))

    # 1) Regras por emissor.
    if "limites por emissor" in resolucao or "por emissor" in texto_regra:
        if emissor and emissor in texto_regra:
            return True, "Regra por emissor com match direto do emissor"

        # Casos genéricos de tipo de emissor.
        if "companhia aberta" in texto_regra and any(x in texto_o for x in ["debenture", "stock", "acao", "ações", "corporate bond"]):
            return True, "Regra por emissor: companhia aberta / ativo corporativo"

        if "instituicao financeira" in texto_regra or "instituição financeira" in texto_regra:
            if "instituicao financeira" in texto_o or "instituição financeira" in texto_o or "financial" in texto_o:
                return True, "Regra por emissor: instituição financeira"

        if "fundos de investimento" in texto_regra and ("fund" in tipo or "fundo" in texto_o or "fidc" in texto_o or "fii" in texto_o):
            return True, "Regra por emissor: fundos de investimento"

    # 2) FIDC.
    if "fidc" in texto_o:
        if "fidc" in texto_regra or "direitos creditorios" in texto_regra or "direitos creditórios" in texto_regra:
            return True, "Regra de FIDC / direitos creditórios"

    # 3) Crédito privado.
    if any(x in texto_o for x in ["private fixed income", "debenture", "cra", "cri", "corporate bond", "credito privado", "crédito privado"]):
        if "credito privado" in texto_regra or "crédito privado" in texto_regra:
            return True, "Regra de crédito privado"

        if any(x in texto_regra for x in ["debentures", "notas promissorias", "notas comerciais", "dívida", "divida", "certificados de deposito"]):
            return True, "Regra de dívida privada / debêntures"

    # 4) Renda variável / ações.
    if any(x in texto_o for x in ["equity", "stock", "acao", "ações", "ordinary share", "preferred share"]):
        if any(x in texto_regra for x in ["renda variavel", "renda variável", "acoes", "ações", "bdrações", "etf de acoes", "etf de ações"]):
            return True, "Regra de renda variável / ações"

    # 5) Fundos / cotas.
    if "fund" in tipo or "fundo" in texto_o:
        if "cotas de fundos" in texto_regra or "fundos de investimento" in texto_regra:
            return True, "Regra de cotas de fundos"

    # 6) Classe e subclasse.
    termos_ordem = [tipo, subtipo, classe, subclasse]
    for termo in termos_ordem:
        if termo and len(termo) >= 4 and termo in texto_regra:
            return True, f"Match textual com atributo da ordem: {termo}"

    return False, ""


# =============================================================================
# SIMULAÇÃO
# =============================================================================

def simular_regras(regras_fundo: pd.DataFrame, ativos_fundo: pd.DataFrame, ordem: dict, pl_estimado: float) -> pd.DataFrame:
    linhas = []

    impacto_pct = 0.0

    if pl_estimado:
        impacto_pct = ordem["Valor_Ordem"] / pl_estimado * 100

    for _, row in regras_fundo.iterrows():
        impacta, motivo = regra_pode_ser_impactada(row, ordem)

        if not impacta:
            continue

        valor_atual = row.get("valor_atual_num", None)
        limite = row.get("limite_num", None)
        criterio = row.get("Critério", "")

        # Primeiro modelo: assume que a nova ordem soma no valor percentual da regra.
        # Para regras informativas/NoCriteria, mostramos impacto estimado mesmo assim.
        valor_pos = None
        delta_estimado_pp = impacto_pct

        if valor_atual is not None:
            valor_pos = valor_atual + delta_estimado_pp

        status_pos = classificar_status_pos_trade(criterio, limite, valor_pos)
        acao = recomendar_acao(status_pos)

        linha = row.to_dict()
        linha.update({
            "Impacta_Pre_Trade": "Sim",
            "Motivo_Impacto": motivo,
            "Ativo_Ordem": ordem["Ativo_Ordem"],
            "Emissor_Ordem": ordem["Emissor_Ordem"],
            "Tipo_Instrumento_Ordem": ordem["Tipo_Instrumento_Ordem"],
            "Subtipo_Instrumento_Ordem": ordem["Subtipo_Instrumento_Ordem"],
            "Classe_Ativo_Ordem": ordem["Classe_Ativo_Ordem"],
            "Subclasse_Ativo_Ordem": ordem["Subclasse_Ativo_Ordem"],
            "Valor_Ordem": ordem["Valor_Ordem"],
            "PL_Estimado": pl_estimado,
            "Delta_Estimado_pp": delta_estimado_pp,
            "Valor_Atual_Regra": valor_atual,
            "Valor_Pos_Trade_Estimado": valor_pos,
            "Limite_Num": limite,
            "Status_Pos_Trade": status_pos,
            "Acao_Recomendada": acao,
            "Prioridade_Status": prioridade_status(status_pos),
            "Observacao_Calculo": "Modelo inicial: soma Valor_Ordem/PL ao Valor atual da regra. Validar regra a regra.",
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


def montar_resumo_ordem(data_base: str, fundo: str, cnpj_fundo: str, ordem: dict, pl_estimado: float, simulacao: pd.DataFrame) -> pd.DataFrame:
    impacto_pct = ordem["Valor_Ordem"] / pl_estimado * 100 if pl_estimado else None

    linhas = [
        {"Item": "Data_Base", "Valor": data_base},
        {"Item": "Fundo", "Valor": fundo},
        {"Item": "CNPJ_Fundo", "Valor": cnpj_fundo},
        {"Item": "Ativo_Ordem", "Valor": ordem["Ativo_Ordem"]},
        {"Item": "Emissor_Ordem", "Valor": ordem["Emissor_Ordem"]},
        {"Item": "Tipo_Instrumento_Ordem", "Valor": ordem["Tipo_Instrumento_Ordem"]},
        {"Item": "Subtipo_Instrumento_Ordem", "Valor": ordem["Subtipo_Instrumento_Ordem"]},
        {"Item": "Classe_Ativo_Ordem", "Valor": ordem["Classe_Ativo_Ordem"]},
        {"Item": "Subclasse_Ativo_Ordem", "Valor": ordem["Subclasse_Ativo_Ordem"]},
        {"Item": "Valor_Ordem", "Valor": ordem["Valor_Ordem"]},
        {"Item": "PL_Estimado", "Valor": pl_estimado},
        {"Item": "Impacto_Estimado_pp", "Valor": impacto_pct},
        {"Item": "Qtd_Regras_Impactadas", "Valor": len(simulacao)},
    ]

    if not simulacao.empty and "Status_Pos_Trade" in simulacao.columns:
        for status, qtd in simulacao["Status_Pos_Trade"].value_counts(dropna=False).items():
            linhas.append({"Item": f"Qtd_Status_{status}", "Valor": int(qtd)})

    # Decisão agregada.
    if simulacao.empty:
        decisao = "SEM MATCH DE REGRA"
    elif simulacao["Status_Pos_Trade"].astype(str).str.contains("REPROVADO", case=False, na=False).any():
        decisao = "REPROVADO"
    elif simulacao["Status_Pos_Trade"].astype(str).str.contains("ALERTA|ATENÇÃO|NÃO NUMÉRICO|NÃO MAPEADO", case=False, na=False).any():
        decisao = "ALERTA"
    else:
        decisao = "OK"

    linhas.append({"Item": "Decisao_Pre_Trade", "Valor": decisao})

    return pd.DataFrame(linhas)


# =============================================================================
# EXCEL
# =============================================================================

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


def salvar_saida(
    data_base: str,
    fundo: str,
    cnpj_fundo: str,
    ordem: dict,
    pl_estimado: float,
    simulacao: pd.DataFrame,
    regras_fundo: pd.DataFrame,
    ativos_fundo: pd.DataFrame,
) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    fundo_limpo = re.sub(r"[^A-Za-z0-9_\-]+", "_", fundo)[:50]
    ativo_limpo = re.sub(r"[^A-Za-z0-9_\-]+", "_", ordem["Ativo_Ordem"])[:30]

    saida = PASTA_SAIDA / f"simulacao_pre_trade_{data_base}_{fundo_limpo}_{ativo_limpo}_{timestamp}.xlsx"

    resumo_ordem = montar_resumo_ordem(data_base, fundo, cnpj_fundo, ordem, pl_estimado, simulacao)

    if simulacao.empty:
        resultado = pd.DataFrame([{
            "aviso": "Nenhuma regra impactada pela heurística atual.",
            "observacao": "Revise os dados da ordem ou amplie o mapeamento de regras.",
        }])
    else:
        resultado = simulacao.copy()

    abas = {
        "Resumo_Ordem": resumo_ordem,
        "Resultado_Simulacao": resultado,
        "Regras_Impactadas": resultado,
        "Ativos_Fundo": ativos_fundo,
        "Regras_Base": regras_fundo,
    }

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        abas_excel = {}

        for nome_aba, df in abas.items():
            nome = nome_aba[:31]
            df.to_excel(writer, sheet_name=nome, index=False)
            abas_excel[nome] = df

        ajustar_excel(writer, abas_excel)

    return saida


# =============================================================================
# EXECUÇÃO
# =============================================================================

def main():
    print("=" * 100)
    print("PRÉ-TRADE | SIMULAR ORDEM")
    print("=" * 100)
    print("Banco:", BANCO)
    print()

    regras, ativos = carregar_tabelas()

    data_base = escolher_data_base(regras)
    fundo, cnpj_fundo = escolher_fundo(regras, data_base)
    ordem = perguntar_ordem()

    regras_fundo = preparar_regras(regras, data_base, fundo, cnpj_fundo)
    ativos_fundo = preparar_ativos(ativos, data_base, fundo, cnpj_fundo)

    pl_estimado = calcular_pl_estimado(ativos_fundo)

    if not pl_estimado:
        print("ATENÇÃO: PL estimado ficou zerado. A simulação percentual pode ficar prejudicada.")

    simulacao = simular_regras(regras_fundo, ativos_fundo, ordem, pl_estimado)

    saida = salvar_saida(
        data_base=data_base,
        fundo=fundo,
        cnpj_fundo=cnpj_fundo,
        ordem=ordem,
        pl_estimado=pl_estimado,
        simulacao=simulacao,
        regras_fundo=regras_fundo,
        ativos_fundo=ativos_fundo,
    )

    print("=" * 100)
    print("SIMULAÇÃO FINALIZADA")
    print("=" * 100)
    print("Fundo:", fundo)
    print("CNPJ:", cnpj_fundo)
    print("Ativo:", ordem["Ativo_Ordem"])
    print("Valor ordem:", ordem["Valor_Ordem"])
    print("PL estimado:", pl_estimado)

    if pl_estimado:
        print("Impacto estimado:", f"{ordem['Valor_Ordem'] / pl_estimado * 100:.4f}%")

    print("Regras impactadas:", len(simulacao))

    if not simulacao.empty and "Status_Pos_Trade" in simulacao.columns:
        print()
        print("Resumo por status:")
        print(simulacao["Status_Pos_Trade"].value_counts(dropna=False).to_string())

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
