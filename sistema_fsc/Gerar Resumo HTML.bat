@echo off
chcp 65001 >nul
cd /d "%~dp0"
set ANO=%1
if "%ANO%"=="" set /p ANO=Ano do Resumo (ex.: 2026): 
python fechamento.py tudo --ano %ANO% --abrir
echo.
pause
