$ErrorActionPreference = 'Continue'
$raiz = Split-Path -Parent $PSScriptRoot
Set-Location $raiz

Write-Host "============================================================"
Write-Host "  ATUALIZACAO DE PROCESSOS - SIS RI e PREF"
Write-Host "============================================================"
Write-Host ""
Write-Host " Antes de continuar:"
Write-Host "   1. Preencha / atualize a planilha `"SIS RI e PREF.xlsx`""
Write-Host "   2. SALVE  (Ctrl+S)"
Write-Host "   3. FECHE o Excel  (o arquivo nao pode estar aberto)"
Write-Host ""
Write-Host "------------------------------------------------------------"
Read-Host "Pressione ENTER para continuar"

$excel = Get-Process -Name EXCEL -ErrorAction SilentlyContinue
if ($excel) {
    Write-Host ""
    Write-Host " O Excel ainda esta aberto." -ForegroundColor Yellow
    Write-Host " Salve (Ctrl+S), feche o Excel e rode este atalho de novo."
    Read-Host "Pressione ENTER para fechar"
    exit
}

$node = Get-Command node -ErrorAction SilentlyContinue
if (-not $node) {
    Write-Host ""
    Write-Host " ERRO: o comando 'node' nao foi encontrado no PATH." -ForegroundColor Red
    Write-Host " Instale o Node.js ou verifique a instalacao."
    Read-Host "Pressione ENTER para fechar"
    exit
}

Write-Host ""
Write-Host " Pasta atual: $raiz"
Write-Host " Iniciando a automacao..."
Write-Host " (tambem sendo gravado em dados\log_atualizacao.txt)"
Write-Host "------------------------------------------------------------"

node src\index.js 2>&1 | Tee-Object -FilePath "dados\log_atualizacao.txt"
$codigoSaida = $LASTEXITCODE

Write-Host "------------------------------------------------------------"
if ($codigoSaida -ne 0) {
    Write-Host " ATENCAO: o node terminou com codigo de erro $codigoSaida." -ForegroundColor Red
} else {
    Write-Host " Processo finalizado. Confira a planilha." -ForegroundColor Green
}
Write-Host ""
Read-Host "Pressione ENTER para fechar"
