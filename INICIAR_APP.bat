@echo off
chcp 65001 >nul
title LED Finance v3.0.2 - Multi-Plataforma
cd /d "%~dp0"

set "PYCMD="
where python >nul 2>&1 && set "PYCMD=python"
if not defined PYCMD (
    where py >nul 2>&1 && set "PYCMD=py"
)

if not defined PYCMD (
    echo [ERRO] Python nao encontrado no PATH do Windows.
    echo Instale o Python em https://www.python.org/downloads/ marcando "Add Python to PATH".
    pause
    exit /b 1
)

echo Usando Python:
%PYCMD% --version

%PYCMD% -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo Instalando dependencia openpyxl...
    %PYCMD% -m pip install --upgrade openpyxl
    if errorlevel 1 (
        echo [ERRO] Falha ao instalar openpyxl.
        pause
        exit /b 1
    )
)

%PYCMD% -c "import tkinter" >nul 2>&1
if errorlevel 1 (
    echo [ERRO] O modulo 'tkinter' (interface grafica) nao esta disponivel nesta instalacao do Python.
    echo Reinstale o Python pelo instalador oficial marcando a opcao "tcl/tk and IDLE".
    pause
    exit /b 1
)

echo Iniciando LED Finance v3.0.2...
%PYCMD% app_planilha_diaria.py
if errorlevel 1 (
    echo.
    echo [ERRO] O aplicativo fechou com erro. Confira a mensagem acima ou o arquivo erro_inicializacao.log.
    pause
)
