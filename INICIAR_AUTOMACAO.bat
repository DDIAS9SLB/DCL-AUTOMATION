@echo off
setlocal
title DCL AUTOMATICO - Inicializador
cls

echo ============================================================
echo           DCL AUTOMATICO - SLB Production Chemistry
echo ============================================================
echo.
echo [1/3] Verificando ambiente Python...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERRO] Python nao encontrado! 
    echo Por favor, instale o Python 3.10 ou superior do site python.org
    pause
    exit /b
)

echo [2/3] Verificando e instalando bibliotecas necessarias...
echo Isso pode levar alguns segundos na primeira execucao...
pip install -r requirements.txt --quiet --no-warn-script-location
if %errorlevel% neq 0 (
    echo [AVISO] Houve um problema ao instalar algumas bibliotecas.
    echo Tentando continuar assim mesmo...
)

echo [3/3] Iniciando o Programa...
echo.
python src/gui/gui_app.py

if %errorlevel% neq 0 (
    echo.
    echo [ERRO] O programa fechou inesperadamente.
    pause
)

endlocal
