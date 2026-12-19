@echo off
chcp 65001 >nul
title LED Finance v2.0 - Automacao Planilha Diaria
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo [ERRO] Python nao encontrado neste computador!
    echo Baixe gratuitamente em: https://www.python.org/downloads/
    echo IMPORTANTE: Na instalacao, marque a opcao "Add Python to PATH".
    pause
    exit /b 1
)

python -c "import openpyxl" >nul 2>nul
if %errorlevel% neq 0 (
    echo Instalando dependencias do projeto...
    python -m pip install -r requirements.txt
)

start "" pythonw "%~dp0app_planilha_diaria.py"
if %errorlevel% neq 0 (
    python "%~dp0app_planilha_diaria.py"
)
exit /b 0
