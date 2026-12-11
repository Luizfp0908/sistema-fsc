@echo off
chcp 65001 >nul
cd /d "%~dp0"
python -m pip install --quiet openpyxl
if "%~1"=="" (
  set /p PASTA=Cole o caminho da pasta com as planilhas Movs e tecle Enter: 
) else (
  set PASTA=%~1
)
python contar_tmvs.py "%PASTA%"
pause
