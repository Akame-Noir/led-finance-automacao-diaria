@echo off
chcp 65001 >nul
title Gerar Executavel (.exe) - LED Finance v2.0
cd /d "%~dp0"

echo Compilando LED_Finance_Diario_v2.exe...
python -m pip install openpyxl pyinstaller
python -m PyInstaller --noconfirm --onefile --windowed --name "LED_Finance_Diario_v2" app_planilha_diaria.py

if exist "dist\LED_Finance_Diario_v2.exe" (
    copy /Y "dist\LED_Finance_Diario_v2.exe" "%~dp0LED_Finance_Diario_v2.exe" >nul
    echo.
    echo [SUCESSO!] Executavel v2.0 criado em:
    echo %~dp0LED_Finance_Diario_v2.exe
) else (
    echo [ERRO] Falha ao compilar o executavel.
)
pause
