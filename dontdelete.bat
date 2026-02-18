@echo off
title Sistema de Reportes de Ventas
echo ======================================================
echo VERIFICANDO SISTEMA...
echo ======================================================

:: 1. Verificar si Python esta instalado
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo ERROR: Python no esta instalado.
    echo Por favor, instala Python desde https://www.python.org/downloads/
    echo Asegurate de marcar la casilla "Add Python to PATH" al instalar.
    pause
    exit
)

:: 2. Instalar dependencias si es la primera vez
if not exist "venv" (
    echo Configurando el entorno por primera vez... (Esto demora unos minutos)
    pip install -r requirements.txt
)

:: 3. Ejecutar la App
echo.
echo Iniciando Reporteador...
echo No cierres esta ventana mientras uses el programa.
echo.
streamlit run app.py

pause