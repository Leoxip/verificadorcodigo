@echo off
title Instalar Verificador de Codigos Excel
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo Creando un entorno privado para esta aplicacion...
    where py >nul 2>nul
    if %errorlevel% equ 0 (
        py -m venv .venv
    ) else (
        python -m venv .venv
    )
)

if not exist ".venv\Scripts\python.exe" (
    echo No se pudo crear el entorno. Comprueba que Python este instalado.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
echo.
echo Instalacion terminada. Ahora puedes abrir INICIAR_APP.bat.
pause
