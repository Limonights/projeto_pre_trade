from __future__ import annotations

import argparse
import ast
from copy import copy
from dataclasses import asdict, dataclass
from datetime import datetime
import json
import logging
from pathlib import Path
import random
import re
import sqlite3
import sys
from time import perf_counter
import traceback
from types import SimpleNamespace
from typing import Any

import pandas as pd


CORE_DIR = Path(r"X:\Projeto_Pre_Trade")
BANCO_PADRAO = CORE_DIR / "banco" / "pre_trade.sqlite"
APP_V4_PADRAO = CORE_DIR / "app" / "app_pre_trade_enquadramento_v4.py"
PASTA_SAIDA_PADRAO = CORE_DIR / "saida" / "stress_tests"
TABELA_REGRAS = "everysk_regras_consolidado"
TABELA_ATIVOS = "everysk_ativos_consolidado"
CLASSIFICACOES = {
    "OK",
    "ERRO_CONTROLADO",
    "ERRO_INESPERADO",
    "INCONSISTENCIA_CALCULO",
    "ALERTA_SEM_REGRA",
    "ALERTA_SEM_CLASSIFICACAO",
}


@dataclass
class Cenario:
    id_cenario: str
    origem: str
    data_base: str
    fundo: str
    cnpj_fundo: str
    ativo: str
    operacao: str
    valor_ordem: float
    tipo_teste: str
    pl_forcado: float | None = None
    regra_sintetica: dict[str, Any] | None = None


def configurar_log(verbose: bool) -> logging.Logger:
    nivel = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=nivel,
        format="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%H:%M:%S",
    )
    return logging.getLogger("stress_pre_trade")


def normalizar(valor) -> str:
    import unicodedata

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
    if normalizar(texto) in {"", "-", "nan", "none", "no result", "no value"}:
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


def carregar_motor_v4(caminho_app: Path) -> SimpleNamespace:
    """Carrega apenas imports, constantes e funções da v4, sem executar a UI."""
    if not caminho_app.exists():
        raise FileNotFoundError(f"App v4 nao encontrado: {caminho_app}")

    arvore = ast.parse(caminho_app.read_text(encoding="utf-8"), filename=str(caminho_app))
    corpo = []
    for no in arvore.body:
        if isinstance(no, (ast.Import, ast.ImportFrom)):
            corpo.append(no)
        elif isinstance(no, ast.Assign):
            nomes = [alvo.id for alvo in no.targets if isinstance(alvo, ast.Name)]
            if nomes and all(nome.isupper() for nome in nomes):
                corpo.append(no)
        elif isinstance(no, (ast.FunctionDef, ast.AsyncFunctionDef)):
            no.decorator_list = []
            corpo.append(no)

    namespace: dict[str, Any] = {"__name__": "_motor_pre_trade_v4_"}
    exec(compile(ast.Module(body=corpo, type_ignores=[]), str(caminho_app), "exec"), namespace)

    obrigatorias = (
        "preparar_ativos",
        "preparar_regras",
        "filtrar_fundo",
        "consolidar_carteira_oficial",
        "calcular_pl",
        "achar_coluna",
        "valor_carteira",
        "simular",
        "decisao_final",
        "status_enquadramento",
    )
    faltantes = [nome for nome in obrigatorias if nome not in namespace]
    if faltantes:
        raise RuntimeError("Funcoes ausentes no app v4: " + ", ".join(faltantes))
    return SimpleNamespace(**namespace)


def abrir_banco_somente_leitura(caminho: Path) -> sqlite3.Connection:
    if not caminho.exists():
        raise FileNotFoundError(f"Banco nao encontrado: {caminho}")
    return sqlite3.connect(f"file:{caminho}?mode=ro", uri=True)


def tabela_existe(conn: sqlite3.Connection, tabela: str) -> bool:
    return conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (tabela,)
    ).fetchone() is not None


def carregar_bases(caminho_banco: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    with abrir_banco_somente_leitura(caminho_banco) as conn:
        faltantes = [
            tabela
            for tabela in (TABELA_REGRAS, TABELA_ATIVOS)
            if not tabela_existe(conn, tabela)
        ]
        if faltantes:
            raise RuntimeError("Tabelas ausentes: " + ", ".join(faltantes))
        regras = pd.read_sql_query(f'SELECT * FROM "{TABELA_REGRAS}"', conn)
        ativos = pd.read_sql_query(f'SELECT * FROM "{TABELA_ATIVOS}"', conn)
    return regras, ativos


def resolver_ativo(carteira: pd.DataFrame, coluna_ativo: str, informado: str) -> str | None:
    alvo = normalizar(informado)
    valores = carteira[coluna_ativo].dropna().astype(str).unique().tolist()
    exatos = [valor for valor in valores if normalizar(valor) == alvo]
    if len(exatos) == 1:
        return exatos[0]
    por_sufixo = [
        valor
        for valor in valores
        if normalizar(valor).endswith(alvo) or alvo.endswith(normalizar(valor))
    ]
    return por_sufixo[0] if len(por_sufixo) == 1 else None


def valor_linha(motor, row: pd.Series, nomes: list[str], padrao="") -> str:
    for nome in nomes:
        coluna = next(
            (c for c in row.index if normalizar(c) == normalizar(nome)), None
        )
        if coluna:
            valor = row.get(coluna)
            return padrao if pd.isna(valor) else str(valor)
    return padrao


def cadastro_ordem(motor, ativo_row: pd.Series, col_ativo: str) -> dict[str, Any]:
    return {
        "Ativo": str(ativo_row.get(col_ativo, "")),
        "Emissor": valor_linha(motor, ativo_row, ["Emissor"]),
        "Tipo Instrumento": valor_linha(motor, ativo_row, ["Tipo Instrumento"]),
        "Subtipo Instrumento": valor_linha(motor, ativo_row, ["Subtipo Instrumento"]),
        "Classe Ativo": valor_linha(motor, ativo_row, ["Classe Ativo"]),
        "Subclasse Ativo": valor_linha(motor, ativo_row, ["Subclasse Ativo"]),
        "Tipo Emissor": valor_linha(motor, ativo_row, ["Tipo Emissor"]),
        "Publico Alvo": valor_linha(motor, ativo_row, ["Publico Alvo"]),
    }


def obter_contexto_fundo(
    motor,
    regras: pd.DataFrame,
    ativos: pd.DataFrame,
    data_base: str,
    fundo: str,
    cnpj: str = "",
) -> dict[str, Any]:
    regras_fundo = motor.filtrar_fundo(regras, data_base, fundo, cnpj)
    ativos_raw = motor.filtrar_fundo(ativos, data_base, fundo, cnpj)
    if regras_fundo.empty:
        raise ValueError("SEM_REGRAS_FUNDO")
    if ativos_raw.empty:
        raise ValueError("SEM_ATIVOS_FUNDO")
    carteira = motor.consolidar_carteira_oficial(ativos_raw)
    if carteira.empty:
        raise ValueError("CARTEIRA_OFICIAL_VAZIA")
    pl = float(motor.calcular_pl(ativos_raw))
    return {
        "regras": regras_fundo,
        "ativos_raw": ativos_raw,
        "carteira": carteira,
        "pl": pl,
    }


def criterios_oraculo(criterio: str) -> str | None:
    c = normalizar(criterio)
    if "greaterorequal" in c or ">=" in c or "maior ou igual" in c:
        return "GE"
    if "lessorequal" in c or "<=" in c or "menor ou igual" in c:
        return "LE"
    if c in {"greater", "maior", ">"}:
        return "GT"
    if c in {"less", "menor", "<"}:
        return "LT"
    if c in {"equal", "igual", "="}:
        return "EQ"
    if "prohibited" in c or "proibido" in c:
        return "PROIBIDO"
    return None


def status_oraculo(criterio, limite, valor) -> str:
    if valor is None:
        return "INDETERMINADO"
    tipo = criterios_oraculo(str(criterio))
    if tipo == "PROIBIDO":
        return "ENQUADRADO" if abs(valor) <= 1e-9 else "DESENQUADRADO"
    if limite is None or tipo is None:
        return "INDETERMINADO"
    if tipo == "GE":
        ok = valor >= limite - 1e-9
    elif tipo == "LE":
        ok = valor <= limite + 1e-9
    elif tipo == "GT":
        ok = valor > limite + 1e-9
    elif tipo == "LT":
        ok = valor < limite - 1e-9
    else:
        ok = abs(valor - limite) <= 1e-9
    return "ENQUADRADO" if ok else "DESENQUADRADO"


def criterios_row(row: pd.Series) -> tuple[Any, Any]:
    criterio = next(
        (row.get(c) for c in row.index if normalizar(c) == "criterio"), None
    )
    limite = row.get("limite_num", row.get("Limite_Num"))
    return criterio, parse_numero(limite)


def validar_resultado_regra(row: pd.Series, pl: float) -> list[str]:
    problemas = []
    criterio, limite = criterios_row(row)
    atual = parse_numero(row.get("Valor_Atual_Regra"))
    pos = parse_numero(row.get("Valor_Pos_Trade"))
    status_atual = str(row.get("Status_Atual", ""))
    status_pos = str(row.get("Status_Pos_Trade", ""))
    esperado_atual = status_oraculo(criterio, limite, atual)
    esperado_pos = status_oraculo(criterio, limite, pos)

    pl_pos = parse_numero(row.get("PL_Pos_Trade_Estimado"))
    if pl_pos is None or abs(pl_pos - pl) > 0.01:
        problemas.append("PL_POS_TRADE_DIFERENTE_DO_PL")
    if (
        esperado_atual != "INDETERMINADO"
        and status_atual != "INDETERMINADO"
        and status_atual != esperado_atual
    ):
        problemas.append(f"STATUS_ATUAL_{status_atual}_ESPERADO_{esperado_atual}")
    if (
        esperado_pos != "INDETERMINADO"
        and status_pos != "INDETERMINADO"
        and status_pos != esperado_pos
    ):
        problemas.append(f"STATUS_POS_{status_pos}_ESPERADO_{esperado_pos}")
    delta = parse_numero(row.get("Delta_pp"))
    if atual is not None and pos is not None and delta is not None:
        if abs((pos - atual) - delta) > 1e-6:
            problemas.append("DELTA_PP_INCONSISTENTE")
    return problemas


def regra_sintetica(criterio: str, limite: float, valor: float, ativo: str) -> dict[str, Any]:
    return {
        "Descricao": f"Regra sintetica {criterio}",
        "Criterio": criterio,
        "Limite": limite,
        "Valor": valor,
        "Agregacao": ativo,
        "limite_num": limite,
        "valor_atual_num": valor,
        "_sintetica": True,
    }


def criar_cenarios_manuais(args, regras, ativos) -> list[Cenario]:
    return [
        Cenario(
            id_cenario="MANUAL_0001",
            origem="MANUAL",
            data_base=str(args.data_base),
            fundo=str(args.fundo or ""),
            cnpj_fundo="",
            ativo=str(args.ativo or ""),
            operacao=str(args.operacao or "Compra").title(),
            valor_ordem=float(args.valor),
            tipo_teste="MANUAL",
        )
    ]


def listar_fundos(regras: pd.DataFrame, data_base: str) -> pd.DataFrame:
    base = regras[regras["Data_Base"].astype(str) == str(data_base)].copy()
    colunas = [c for c in ("Fundo", "CNPJ_Fundo") if c in base.columns]
    return base[colunas].drop_duplicates().sort_values(colunas).reset_index(drop=True)


def valores_teste(pl: float, posicao: float) -> list[tuple[str, float]]:
    referencia = pl if pl and pl > 0 else max(posicao, 1_000_000.0)
    return [
        ("VALOR_ZERO", 0.0),
        ("VALOR_NEGATIVO", -max(referencia * 0.001, 1.0)),
        ("PEQUENO", max(referencia * 0.0001, 1_000.0)),
        ("MEDIO", max(referencia * 0.01, 100_000.0)),
        ("GRANDE", max(referencia * 0.10, 1_000_000.0)),
        ("EXTREMO", max(referencia * 2.0, 10_000_000.0)),
        ("VENDA_MAIOR_POSICAO", max(posicao * 1.5, 1_000_000.0)),
    ]


def criar_cenarios_automaticos(
    motor,
    args,
    regras: pd.DataFrame,
    ativos: pd.DataFrame,
    logger: logging.Logger,
) -> list[Cenario]:
    rng = random.Random(args.seed)
    fundos = listar_fundos(regras, str(args.data_base))
    if args.fundo:
        fundos = fundos[fundos["Fundo"].astype(str) == str(args.fundo)]
    cenarios: list[Cenario] = []

    for _, fundo_row in fundos.iterrows():
        fundo = str(fundo_row.get("Fundo", ""))
        cnpj = str(fundo_row.get("CNPJ_Fundo", ""))
        try:
            contexto = obter_contexto_fundo(
                motor, regras, ativos, str(args.data_base), fundo, cnpj
            )
        except Exception as erro:
            logger.warning("Fundo ignorado na geracao: %s | %s", fundo, erro)
            continue
        carteira = contexto["carteira"]
        pl = contexto["pl"]
        col_ativo = motor.achar_coluna(carteira, ["Ativo"])
        if not col_ativo:
            continue
        amostra = carteira.sample(
            n=min(len(carteira), args.ativos_por_fundo),
            random_state=rng.randint(1, 2_000_000_000),
        )
        for _, ativo_row in amostra.iterrows():
            ativo = str(ativo_row.get(col_ativo, ""))
            posicao = parse_numero(ativo_row.get("valor_financeiro_num")) or 0.0
            for operacao in ("Compra", "Venda"):
                for tipo_teste, valor in valores_teste(pl, posicao):
                    if tipo_teste == "VENDA_MAIOR_POSICAO" and operacao != "Venda":
                        continue
                    cenarios.append(
                        Cenario(
                            id_cenario=f"AUTO_{len(cenarios)+1:06d}",
                            origem="AUTOMATICO",
                            data_base=str(args.data_base),
                            fundo=fundo,
                            cnpj_fundo=cnpj,
                            ativo=ativo,
                            operacao=operacao,
                            valor_ordem=float(valor),
                            tipo_teste=tipo_teste,
                        )
                    )

    cenarios_obrigatorios: list[Cenario] = []

    # Casos invalidos controlados.
    cenarios_obrigatorios.extend(
        [
            Cenario(
                id_cenario="BORDA_ATIVO_INEXISTENTE",
                origem="BORDA",
                data_base=str(args.data_base),
                fundo=str(fundos.iloc[0]["Fundo"]) if not fundos.empty else "",
                cnpj_fundo=str(fundos.iloc[0].get("CNPJ_Fundo", "")) if not fundos.empty else "",
                ativo="ATIVO_INEXISTENTE_STRESS",
                operacao="Compra",
                valor_ordem=1_000_000.0,
                tipo_teste="ATIVO_INEXISTENTE",
            ),
            Cenario(
                id_cenario="BORDA_FUNDO_INEXISTENTE",
                origem="BORDA",
                data_base=str(args.data_base),
                fundo="FUNDO_INEXISTENTE_STRESS",
                cnpj_fundo="",
                ativo="ATIVO_INEXISTENTE_STRESS",
                operacao="Compra",
                valor_ordem=1_000_000.0,
                tipo_teste="FUNDO_INEXISTENTE",
            ),
        ]
    )

    # Critérios e limites sintéticos são executados contra um ativo real.
    base_real = next(
        (
            c
            for c in cenarios
            if c.origem == "AUTOMATICO" and c.valor_ordem > 0 and c.operacao == "Compra"
        ),
        None,
    )
    if base_real:
        for criterio in ("GreaterOrEqual", "LessOrEqual", "Greater", "Less", "Equal"):
            cenarios_obrigatorios.append(
                Cenario(
                    **{
                        **asdict(base_real),
                        "id_cenario": f"CRITERIO_{criterio.upper()}",
                        "origem": "SINTETICO",
                        "tipo_teste": f"CRITERIO_{criterio.upper()}",
                        "regra_sintetica": regra_sintetica(
                            criterio, 10.0, 10.0, base_real.ativo
                        ),
                    }
                )
            )
        cenarios_obrigatorios.append(
            Cenario(
                **{
                    **asdict(base_real),
                    "id_cenario": "BORDA_LIMITE_ZERO",
                    "origem": "SINTETICO",
                    "tipo_teste": "LIMITE_ZERO",
                    "regra_sintetica": regra_sintetica(
                        "LessOrEqual", 0.0, 0.0, base_real.ativo
                    ),
                }
            )
        )
        cenarios_obrigatorios.append(
            Cenario(
                **{
                    **asdict(base_real),
                    "id_cenario": "BORDA_PL_ZERO",
                    "origem": "SINTETICO",
                    "tipo_teste": "PL_ZERO",
                    "pl_forcado": 0.0,
                }
            )
        )
        cenarios_obrigatorios.append(
            Cenario(
                **{
                    **asdict(base_real),
                    "id_cenario": "BORDA_PL_NULO",
                    "origem": "SINTETICO",
                    "tipo_teste": "PL_NULO",
                    "pl_forcado": float("nan"),
                }
            )
        )

    rng.shuffle(cenarios)
    obrigatorios = cenarios_obrigatorios[: args.max_cenarios]
    vagas = max(args.max_cenarios - len(obrigatorios), 0)
    return obrigatorios + cenarios[:vagas]


def erro_controlado(cenario: Cenario, posicao: float | None = None) -> str | None:
    if cenario.tipo_teste in {
        "ATIVO_INEXISTENTE",
        "FUNDO_INEXISTENTE",
        "PL_ZERO",
        "PL_NULO",
    }:
        return cenario.tipo_teste
    if cenario.valor_ordem < 0:
        return "VALOR_ORDEM_NEGATIVO"
    if (
        cenario.operacao == "Venda"
        and posicao is not None
        and cenario.valor_ordem > posicao + 0.01
    ):
        return "VENDA_MAIOR_QUE_POSICAO"
    return None


def linha_base_resultado(
    cenario: Cenario,
    classificacao: str,
    erro: str,
    tempo_ms: float,
) -> dict[str, Any]:
    return {
        "ID_Cenario": cenario.id_cenario,
        "Origem": cenario.origem,
        "Tipo_Teste": cenario.tipo_teste,
        "Classificacao": classificacao,
        "Data_Base": cenario.data_base,
        "Fundo": cenario.fundo,
        "CNPJ_Fundo": cenario.cnpj_fundo,
        "Ativo": cenario.ativo,
        "Operacao": cenario.operacao,
        "Valor_Ordem": cenario.valor_ordem,
        "Erro": erro,
        "Tempo_Execucao_ms": round(tempo_ms, 3),
    }


def executar_cenario(
    motor,
    cenario: Cenario,
    regras: pd.DataFrame,
    ativos: pd.DataFrame,
) -> tuple[list[dict], list[dict], list[dict]]:
    inicio = perf_counter()
    linhas: list[dict] = []
    erros: list[dict] = []
    inconsistencias: list[dict] = []
    try:
        contexto = obter_contexto_fundo(
            motor,
            regras,
            ativos,
            cenario.data_base,
            cenario.fundo,
            cenario.cnpj_fundo,
        )
        carteira = contexto["carteira"]
        regras_fundo = contexto["regras"]
        pl_real = contexto["pl"]
        pl = cenario.pl_forcado if cenario.pl_forcado is not None else pl_real
        col_ativo = motor.achar_coluna(carteira, ["Ativo"])
        if not col_ativo:
            raise ValueError("COLUNA_ATIVO_AUSENTE")
        ativo_resolvido = resolver_ativo(carteira, col_ativo, cenario.ativo)
        if not ativo_resolvido:
            raise ValueError("ATIVO_INEXISTENTE")
        ativo_df = carteira[
            carteira[col_ativo].astype(str).map(normalizar) == normalizar(ativo_resolvido)
        ]
        ativo_row = ativo_df.iloc[0]
        posicao_antes = parse_numero(ativo_row.get("valor_financeiro_num")) or 0.0
        problema_entrada = erro_controlado(cenario, posicao_antes)
        if problema_entrada:
            raise ValueError(problema_entrada)
        if pl is None or pd.isna(pl) or pl <= 0:
            raise ValueError("PL_INVALIDO")

        ajuste = cenario.valor_ordem if cenario.operacao == "Compra" else -cenario.valor_ordem
        posicao_depois = posicao_antes + ajuste
        ordem = cadastro_ordem(motor, ativo_row, col_ativo)
        ordem.update(
            {
                "Operacao": cenario.operacao,
                "Valor Ordem": cenario.valor_ordem,
                "Valor Ordem Ajustado": ajuste,
            }
        )
        if cenario.regra_sintetica:
            regra = dict(cenario.regra_sintetica)
            # Usa nomes reais esperados pela v4.
            regra["Descrição"] = regra.pop("Descricao", regra.get("Descrição", ""))
            regra["Critério"] = regra.pop("Criterio", regra.get("Critério", ""))
            regra["Agregação"] = regra.pop("Agregacao", regra.get("Agregação", ""))
            regras_execucao = pd.DataFrame([regra])
        else:
            regras_execucao = regras_fundo

        resultado = motor.simular(regras_execucao, carteira, ordem, float(pl))
        tempo_ms = (perf_counter() - inicio) * 1000
        if resultado.empty:
            classificacao = "ALERTA_SEM_REGRA"
            linha = linha_base_resultado(cenario, classificacao, "", tempo_ms)
            linha.update(
                {
                    "Ativo_Resolvido": ativo_resolvido,
                    "Posicao_Antes": posicao_antes,
                    "Posicao_Depois": posicao_depois,
                    "PL": pl,
                    "Regras_Impactadas": 0,
                    "Decisao_Final": "SEM REGRA IMPACTADA",
                }
            )
            linhas.append(linha)
            return linhas, erros, inconsistencias

        classificacao_cenario = "OK"
        problemas_cenario: list[str] = []
        for _, regra_row in resultado.iterrows():
            problemas = validar_resultado_regra(regra_row, float(pl))
            criterio, limite = criterios_row(regra_row)
            status_atual = str(regra_row.get("Status_Atual", ""))
            status_pos = str(regra_row.get("Status_Pos_Trade", ""))
            sem_classificacao = (
                criterios_oraculo(str(criterio)) is not None
                and (status_atual == "INDETERMINADO" or status_pos == "INDETERMINADO")
            )
            if problemas:
                classificacao_regra = "INCONSISTENCIA_CALCULO"
                problemas_cenario.extend(problemas)
            elif sem_classificacao:
                classificacao_regra = "ALERTA_SEM_CLASSIFICACAO"
            else:
                classificacao_regra = "OK"

            if classificacao_regra == "INCONSISTENCIA_CALCULO":
                classificacao_cenario = "INCONSISTENCIA_CALCULO"
            elif (
                classificacao_regra == "ALERTA_SEM_CLASSIFICACAO"
                and classificacao_cenario == "OK"
            ):
                classificacao_cenario = "ALERTA_SEM_CLASSIFICACAO"

            linha = linha_base_resultado(
                cenario, classificacao_regra, " | ".join(problemas), tempo_ms
            )
            linha.update(
                {
                    "Ativo_Resolvido": ativo_resolvido,
                    "Posicao_Antes": posicao_antes,
                    "Posicao_Depois": posicao_depois,
                    "PL": pl,
                    "Regras_Impactadas": len(resultado),
                    "Limite": limite,
                    "Valor_Antes": regra_row.get("Valor_Atual_Regra"),
                    "Valor_Depois": regra_row.get("Valor_Pos_Trade"),
                    "Status_Antes": status_atual,
                    "Status_Depois": status_pos,
                    "Efeito_Ordem": regra_row.get("Efeito_Ordem"),
                    "Decisao_Regra": regra_row.get("Decisao_Regra"),
                    "Decisao_Final": motor.decisao_final(resultado),
                    "Descricao_Regra": next(
                        (
                            regra_row.get(c)
                            for c in regra_row.index
                            if normalizar(c) == "descricao"
                        ),
                        "",
                    ),
                    "Criterio": criterio,
                    "Motivo_Impacto": regra_row.get("Motivo_Impacto"),
                    "Confianca_Match": regra_row.get("Confianca_Match"),
                }
            )
            linhas.append(linha)
            for problema in problemas:
                inconsistencias.append(
                    {
                        "ID_Cenario": cenario.id_cenario,
                        "Fundo": cenario.fundo,
                        "Ativo": ativo_resolvido,
                        "Problema": problema,
                        "Criterio": criterio,
                        "Limite": limite,
                        "Status_Antes": status_atual,
                        "Status_Depois": status_pos,
                    }
                )
        return linhas, erros, inconsistencias

    except (ValueError, FileNotFoundError) as erro:
        tempo_ms = (perf_counter() - inicio) * 1000
        mensagem = str(erro)
        classificacao = "ERRO_CONTROLADO"
        linha = linha_base_resultado(cenario, classificacao, mensagem, tempo_ms)
        linhas.append(linha)
        erros.append(
            {
                **linha,
                "Tipo_Erro": type(erro).__name__,
                "Traceback": "",
            }
        )
        return linhas, erros, inconsistencias
    except Exception as erro:
        tempo_ms = (perf_counter() - inicio) * 1000
        mensagem = f"{type(erro).__name__}: {erro}"
        linha = linha_base_resultado(
            cenario, "ERRO_INESPERADO", mensagem, tempo_ms
        )
        linhas.append(linha)
        erros.append(
            {
                **linha,
                "Tipo_Erro": type(erro).__name__,
                "Traceback": traceback.format_exc(),
            }
        )
        return linhas, erros, inconsistencias


def consolidar_cenarios(df_linhas: pd.DataFrame) -> pd.DataFrame:
    if df_linhas.empty:
        return df_linhas
    prioridade = {
        "ERRO_INESPERADO": 1,
        "INCONSISTENCIA_CALCULO": 2,
        "ERRO_CONTROLADO": 3,
        "ALERTA_SEM_CLASSIFICACAO": 4,
        "ALERTA_SEM_REGRA": 5,
        "OK": 6,
    }
    base = df_linhas.copy()
    base["_prioridade"] = base["Classificacao"].map(prioridade).fillna(99)
    resumo = (
        base.sort_values("_prioridade")
        .groupby("ID_Cenario", as_index=False)
        .first()
        .drop(columns="_prioridade", errors="ignore")
    )
    contagem_regras = (
        base.groupby("ID_Cenario").size().reset_index(name="Linhas_Resultado")
    )
    return resumo.merge(contagem_regras, on="ID_Cenario", how="left")


def montar_resumo(df_cenarios: pd.DataFrame, inicio: datetime, fim: datetime) -> pd.DataFrame:
    contagens = (
        df_cenarios["Classificacao"].value_counts().to_dict()
        if not df_cenarios.empty
        else {}
    )
    linhas = [
        {"Item": "Inicio", "Valor": inicio.isoformat(sep=" ", timespec="seconds")},
        {"Item": "Fim", "Valor": fim.isoformat(sep=" ", timespec="seconds")},
        {"Item": "Duracao_segundos", "Valor": (fim - inicio).total_seconds()},
        {"Item": "Total_Cenarios", "Valor": len(df_cenarios)},
    ]
    for classificacao in sorted(CLASSIFICACOES):
        linhas.append(
            {"Item": classificacao, "Valor": int(contagens.get(classificacao, 0))}
        )
    return pd.DataFrame(linhas)


def montar_performance(df_linhas: pd.DataFrame) -> pd.DataFrame:
    if df_linhas.empty:
        return pd.DataFrame(
            columns=["Metrica", "Valor"]
        )
    tempos = (
        df_linhas.groupby("ID_Cenario")["Tempo_Execucao_ms"].max().astype(float)
    )
    return pd.DataFrame(
        [
            {"Metrica": "Tempo_Total_ms", "Valor": tempos.sum()},
            {"Metrica": "Tempo_Medio_ms", "Valor": tempos.mean()},
            {"Metrica": "Tempo_Mediano_ms", "Valor": tempos.median()},
            {"Metrica": "Tempo_P95_ms", "Valor": tempos.quantile(0.95)},
            {"Metrica": "Tempo_Maximo_ms", "Valor": tempos.max()},
            {
                "Metrica": "Cenarios_por_segundo",
                "Valor": len(tempos) / (tempos.sum() / 1000) if tempos.sum() else None,
            },
        ]
    )


def parametros_df(args, banco: Path, app: Path, saida: Path) -> pd.DataFrame:
    dados = vars(args).copy()
    dados.update(
        {
            "banco_resolvido": str(banco),
            "app_v4_resolvido": str(app),
            "saida_resolvida": str(saida),
            "python": sys.version,
            "comando": " ".join(sys.argv),
        }
    )
    return pd.DataFrame(
        [{"Parametro": chave, "Valor": json.dumps(valor, ensure_ascii=False, default=str)}
         for chave, valor in dados.items()]
    )


def ajustar_excel(writer, abas: dict[str, pd.DataFrame]) -> None:
    for nome, df in abas.items():
        ws = writer.sheets[nome]
        ws.freeze_panes = "A2"
        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.auto_filter.ref = ws.dimensions
        for indice, coluna in enumerate(df.columns, 1):
            tamanhos = df[coluna].astype(str).map(len).head(1000).tolist()
            largura = min(max([len(str(coluna)) + 2, 12] + [x + 2 for x in tamanhos]), 70)
            ws.column_dimensions[ws.cell(1, indice).column_letter].width = largura
            cell = ws.cell(1, indice)
            fonte = copy(cell.font)
            fonte.bold = True
            cell.font = fonte


def exportar_excel(
    caminho: Path,
    resumo: pd.DataFrame,
    cenarios: pd.DataFrame,
    erros: pd.DataFrame,
    inconsistencias: pd.DataFrame,
    performance: pd.DataFrame,
    parametros: pd.DataFrame,
) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    abas = {
        "Resumo": resumo,
        "Cenarios": cenarios,
        "Erros": erros,
        "Inconsistencias": inconsistencias,
        "Performance": performance,
        "Parametros": parametros,
    }
    with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
        for nome, df in abas.items():
            df.to_excel(writer, sheet_name=nome, index=False)
        ajustar_excel(writer, abas)


def criar_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Bot de stress do Pre-Trade | Enquadramento Everysk v4"
    )
    parser.add_argument("--data-base", required=True)
    parser.add_argument("--fundo")
    parser.add_argument("--ativo")
    parser.add_argument("--operacao", choices=["Compra", "Venda", "compra", "venda"])
    parser.add_argument("--valor", type=float)
    parser.add_argument("--todos-fundos", action="store_true")
    parser.add_argument("--max-cenarios", type=int, default=500)
    parser.add_argument("--ativos-por-fundo", type=int, default=5)
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--banco", default=str(BANCO_PADRAO))
    parser.add_argument("--app-v4", default=str(APP_V4_PADRAO))
    parser.add_argument("--saida-dir", default=str(PASTA_SAIDA_PADRAO))
    parser.add_argument("--verbose", action="store_true")
    return parser


def validar_argumentos(args, parser) -> str:
    manual = bool(args.fundo and args.ativo and args.operacao and args.valor is not None)
    automatico = bool(args.todos_fundos)
    if manual == automatico:
        parser.error(
            "Escolha modo manual completo (--fundo --ativo --operacao --valor) "
            "ou modo automatico (--todos-fundos)."
        )
    if args.max_cenarios <= 0:
        parser.error("--max-cenarios deve ser positivo.")
    return "MANUAL" if manual else "AUTOMATICO"


def main() -> int:
    parser = criar_parser()
    args = parser.parse_args()
    modo = validar_argumentos(args, parser)
    logger = configurar_log(args.verbose)
    inicio = datetime.now()
    timestamp = inicio.strftime("%Y%m%d_%H%M%S")
    banco = Path(args.banco)
    app_v4 = Path(args.app_v4)
    saida = Path(args.saida_dir) / f"stress_pre_trade_{timestamp}.xlsx"

    logger.info("Modo: %s", modo)
    logger.info("Banco somente leitura: %s", banco)
    logger.info("Motor v4: %s", app_v4)

    motor = carregar_motor_v4(app_v4)
    regras_raw, ativos_raw = carregar_bases(banco)
    regras = motor.preparar_regras(regras_raw)
    ativos = motor.preparar_ativos(ativos_raw)

    if modo == "MANUAL":
        cenarios = criar_cenarios_manuais(args, regras, ativos)
    else:
        cenarios = criar_cenarios_automaticos(
            motor, args, regras, ativos, logger
        )
    logger.info("Cenarios gerados: %d", len(cenarios))

    linhas_resultado: list[dict] = []
    erros: list[dict] = []
    inconsistencias: list[dict] = []
    for indice, cenario in enumerate(cenarios, 1):
        if indice == 1 or indice % 25 == 0 or indice == len(cenarios):
            logger.info("Executando %d/%d | %s", indice, len(cenarios), cenario.id_cenario)
        linhas, erros_cenario, inc_cenario = executar_cenario(
            motor, cenario, regras, ativos
        )
        linhas_resultado.extend(linhas)
        erros.extend(erros_cenario)
        inconsistencias.extend(inc_cenario)

    fim = datetime.now()
    df_linhas = pd.DataFrame(linhas_resultado)
    df_cenarios = consolidar_cenarios(df_linhas)
    df_erros = pd.DataFrame(erros)
    df_inconsistencias = pd.DataFrame(inconsistencias)
    df_resumo = montar_resumo(df_cenarios, inicio, fim)
    df_performance = montar_performance(df_linhas)
    df_parametros = parametros_df(args, banco, app_v4, saida)
    exportar_excel(
        saida,
        df_resumo,
        df_linhas,
        df_erros,
        df_inconsistencias,
        df_performance,
        df_parametros,
    )

    contagens = df_cenarios["Classificacao"].value_counts().to_dict()
    print()
    print("=" * 72)
    print("RESUMO STRESS PRE-TRADE")
    print("=" * 72)
    print(f"Total de cenarios:       {len(df_cenarios)}")
    print(f"Sucessos:                {contagens.get('OK', 0)}")
    print(f"Erros controlados:       {contagens.get('ERRO_CONTROLADO', 0)}")
    print(f"Erros inesperados:       {contagens.get('ERRO_INESPERADO', 0)}")
    print(f"Inconsistencias:         {contagens.get('INCONSISTENCIA_CALCULO', 0)}")
    print(f"Alertas sem regra:       {contagens.get('ALERTA_SEM_REGRA', 0)}")
    print(
        "Alertas sem classificacao: "
        f"{contagens.get('ALERTA_SEM_CLASSIFICACAO', 0)}"
    )
    print(f"Excel gerado:            {saida}")
    print("=" * 72)
    return 0 if contagens.get("ERRO_INESPERADO", 0) == 0 else 2


if __name__ == "__main__":
    raise SystemExit(main())
