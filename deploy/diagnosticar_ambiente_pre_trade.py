import importlib.util
import socket
import sqlite3
import subprocess
import sys
from pathlib import Path


PROJETO = Path(r"X:\Projeto_Pre_Trade")
BANCO = PROJETO / "banco" / "pre_trade.sqlite"
APP = PROJETO / "app" / "app_pre_trade_enquadramento_v5.py"
PORTA = 8501
TABELAS_OBRIGATORIAS = (
    "everysk_regras_consolidado",
    "everysk_ativos_consolidado",
)


def registrar(resultados, nome, ok, detalhe=""):
    resultados.append((nome, ok, detalhe))


def python_disponivel():
    return True, sys.executable


def streamlit_instalado():
    spec = importlib.util.find_spec("streamlit")
    if spec is None:
        return False, "Modulo streamlit nao encontrado no Python atual."

    try:
        proc = subprocess.run(
            [sys.executable, "-m", "streamlit", "version"],
            capture_output=True,
            text=True,
            timeout=20,
            check=False,
        )
        saida = (proc.stdout or proc.stderr).strip().splitlines()
        detalhe = saida[0] if saida else "Streamlit encontrado."
        return proc.returncode == 0, detalhe
    except Exception as exc:
        return False, f"Falha ao consultar versao do Streamlit: {exc}"


def porta_livre(porta):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(1)
        resultado = sock.connect_ex(("127.0.0.1", porta))
    if resultado == 0:
        return False, f"Porta {porta} ja esta em uso em 127.0.0.1."
    return True, f"Porta {porta} aparenta estar livre em 127.0.0.1."


def banco_somente_leitura():
    uri = f"file:{BANCO.as_posix()}?mode=ro"
    try:
        with sqlite3.connect(uri, uri=True, timeout=10) as conn:
            conn.execute("SELECT 1").fetchone()
            tabelas = {
                row[0]
                for row in conn.execute(
                    "SELECT name FROM sqlite_master WHERE type = 'table'"
                ).fetchall()
            }
    except Exception as exc:
        return False, f"Nao foi possivel abrir o banco em modo somente leitura: {exc}", set()

    return True, "Banco abriu em modo somente leitura.", tabelas


def main():
    resultados = []

    ok, detalhe = python_disponivel()
    registrar(resultados, "Python disponivel", ok, detalhe)

    ok, detalhe = streamlit_instalado()
    registrar(resultados, "Streamlit instalado", ok, detalhe)

    registrar(
        resultados,
        "Banco SQLite existe",
        BANCO.exists(),
        str(BANCO),
    )

    registrar(
        resultados,
        "App de enquadramento existe",
        APP.exists(),
        str(APP),
    )

    if BANCO.exists():
        ok_banco, detalhe_banco, tabelas = banco_somente_leitura()
        registrar(resultados, "Abrir banco somente leitura", ok_banco, detalhe_banco)
        for tabela in TABELAS_OBRIGATORIAS:
            registrar(
                resultados,
                f"Tabela {tabela}",
                tabela in tabelas,
                "Encontrada." if tabela in tabelas else "Nao encontrada.",
            )
    else:
        registrar(
            resultados,
            "Abrir banco somente leitura",
            False,
            "Banco nao existe no caminho esperado.",
        )
        for tabela in TABELAS_OBRIGATORIAS:
            registrar(resultados, f"Tabela {tabela}", False, "Banco nao verificado.")

    ok, detalhe = porta_livre(PORTA)
    registrar(resultados, f"Porta {PORTA} livre", ok, detalhe)

    print("=" * 72)
    print("Diagnostico de ambiente - Pre-Trade / Enquadramento")
    print("=" * 72)
    for nome, ok, detalhe in resultados:
        status = "OK" if ok else "ERRO"
        print(f"[{status}] {nome}")
        if detalhe:
            print(f"       {detalhe}")

    erros = [nome for nome, ok, _ in resultados if not ok]
    print("=" * 72)
    if erros:
        print(f"Resumo: {len(erros)} ponto(s) com ERRO.")
        sys.exit(1)

    print("Resumo: ambiente pronto para iniciar o app.")
    sys.exit(0)


if __name__ == "__main__":
    main()
