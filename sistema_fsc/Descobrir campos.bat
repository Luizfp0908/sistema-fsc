@echo off
cd /d "%~dp0"
set /p TC=Transacao (ex.: ZPP12): 
python extrair_sap.py --descobrir %TC%
echo.
echo Os campos foram gravados em campos_%TC%.txt
pause
