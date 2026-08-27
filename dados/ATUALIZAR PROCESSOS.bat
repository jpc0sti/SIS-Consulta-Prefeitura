@echo off
chcp 65001 >nul
title Atualizacao SIS RI e PREF
cd /d "%~dp0.."

echo ============================================================
echo   ATUALIZACAO DE PROCESSOS - SIS RI e PREF
echo ============================================================
echo.
echo  Antes de continuar:
echo    1. Preencha / atualize a planilha "SIS RI e PREF.xlsx"
echo    2. SALVE  (Ctrl+S)
echo    3. FECHE o Excel  (o arquivo nao pode estar aberto)
echo.
echo ------------------------------------------------------------
pause

REM --- Verifica se o Excel ainda esta aberto (nao fecha nada sozinho) ---
tasklist /fi "imagename eq EXCEL.EXE" | find /i "EXCEL.EXE" >nul
if not errorlevel 1 (
    echo.
    echo  O Excel ainda esta aberto.
    echo  Salve (Ctrl+S), feche o Excel e rode este atalho de novo.
    echo.
    pause
    exit /b
)

echo.
echo  Iniciando a automacao...
echo ------------------------------------------------------------
node src\index.js

echo ------------------------------------------------------------
echo  Processo finalizado. Confira a planilha.
echo.
pause
