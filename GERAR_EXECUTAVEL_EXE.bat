@echo off
chcp 65001 >nul
title Compilar LED Finance v3.0.2 (.exe)
cd /d "%~dp0"

set "PYCMD="
where python >nul 2>&1 && set "PYCMD=python"
if not defined PYCMD (
    where py >nul 2>&1 && set "PYCMD=py"
)

if not defined PYCMD (
    echo [ERRO] Python nao encontrado no PATH do Windows.
    pause
    exit /b 1
)

echo Verificando dependencias (openpyxl e PyInstaller)...
%PYCMD% -m pip install --upgrade openpyxl pyinstaller
if errorlevel 1 (
    echo [ERRO] Falha ao instalar openpyxl/pyinstaller.
    pause
    exit /b 1
)

echo.
echo Compilando executavel com "%PYCMD% -m PyInstaller"...
%PYCMD% -m PyInstaller --noconfirm --clean --onefile --windowed --name "LED_Finance_v3_MultiPlataforma" --add-data "config_exclusoes.json;." --hidden-import=perfis_lojas --hidden-import=motor_excel app_planilha_diaria.py
if errorlevel 1 (
    echo.
    echo [ERRO] A compilacao falhou. Verifique a mensagem acima.
    pause
    exit /b 1
)

if exist "dist\LED_Finance_v3_MultiPlataforma.exe" (
    copy /Y "dist\LED_Finance_v3_MultiPlataforma.exe" "LED_Finance_v3_MultiPlataforma.exe" >nul
    echo.
    echo ==============================================================
    echo Executavel gerado com sucesso: LED_Finance_v3_MultiPlataforma.exe
    echo ==============================================================
) else (
    echo [AVISO] Compilacao terminou mas o .exe nao foi encontrado em dist\.
)
pause
