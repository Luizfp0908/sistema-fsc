@echo off
cd /d "%~dp0"
title Sistema FSC
python -c "import openpyxl, xlsxwriter" 2>nul || python -m pip install --quiet openpyxl xlsxwriter
python -c "import win32com, win32gui, win32clipboard" 2>nul || python -m pip install --quiet pywin32
python app_movs.py
if errorlevel 1 pause
