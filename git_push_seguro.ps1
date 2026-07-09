cd "X:\Projeto_Pre_Trade"

Write-Host "`n===== STATUS =====" -ForegroundColor Cyan
git status

Write-Host "`n===== ADICIONANDO ARQUIVOS =====" -ForegroundColor Cyan
git add .

Write-Host "`n===== CHECAGEM DE SENSÍVEIS NO STAGE =====" -ForegroundColor Cyan
$sensiveis = git diff --cached --name-only | Select-String -Pattern "pre_trade\.sqlite|\.db$|\.env$|saida/|saida\\|chrome_profile|json_reports|diagnostico_api|\.xlsx$|\.xlsm$|\.xls$|\.csv$|isinp\.zip|EMISSOR\.TXT|NUMERACA\.TXT|Leiame\.pdf"

if ($sensiveis) {
    Write-Host "`nERRO: arquivos sensíveis encontrados no stage. Commit bloqueado." -ForegroundColor Red
    $sensiveis
    exit 1
}

Write-Host "`nNenhum sensível encontrado." -ForegroundColor Green

$msg = Read-Host "Mensagem do commit"

if ([string]::IsNullOrWhiteSpace($msg)) {
    $msg = "Atualizacao do projeto pre-trade"
}

Write-Host "`n===== COMMIT =====" -ForegroundColor Cyan
git commit -m "$msg"

Write-Host "`n===== PUSH =====" -ForegroundColor Cyan
git push

Write-Host "`n===== STATUS FINAL =====" -ForegroundColor Cyan
git status