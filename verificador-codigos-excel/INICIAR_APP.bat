@echo off
title Verificador de Codigos Excel
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    echo Primero debes abrir INSTALAR.bat.
    pause
    exit /b 1
)
".venv\Scripts\python.exe" -m streamlit run app.py
pause
