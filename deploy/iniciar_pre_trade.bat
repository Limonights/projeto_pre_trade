@echo off
setlocal

set "PROJETO=X:\Projeto_Pre_Trade"
set "APP=%PROJETO%\app\app_pre_trade_enquadramento_v5.py"
set "PORTA=8501"

cd /d "%PROJETO%"
if errorlevel 1 (
    echo ERRO: Nao foi possivel entrar no diretorio "%PROJETO%".
    echo.
    pause
    exit /b 1
)

echo Iniciando Pre-Trade / Enquadramento na porta %PORTA%...
echo App: %APP%
echo Acesso local: http://localhost:%PORTA%
echo Acesso rede:  http://IP_DA_MAQUINA:%PORTA%
echo.

python -m streamlit run "%APP%" --server.address 0.0.0.0 --server.port %PORTA%

echo.
echo O Streamlit foi encerrado ou ocorreu um erro.
pause
