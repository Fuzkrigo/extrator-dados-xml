@echo off
REM Build do executavel standalone via PyInstaller
REM Usa --console por padrao para facilitar debug. Para producao, troque para --windowed (--noconsole).

cd /d "%~dp0"

if not exist .venv\Scripts\activate.bat (
    echo ERRO: ambiente virtual .venv nao encontrado.
    echo Crie com: python -m venv .venv ^&^& pip install -r requirements.txt
    exit /b 1
)

call .venv\Scripts\activate.bat

echo.
echo === Limpando builds anteriores ===
if exist build rmdir /s /q build
if exist dist  rmdir /s /q dist

echo.
echo === Compilando extrator-xmls.exe ===
pyinstaller ^
    --onefile ^
    --console ^
    --name extrator-xmls ^
    --hidden-import lxml ^
    --hidden-import lxml._elementpath ^
    --hidden-import openpyxl ^
    src\main.py

if errorlevel 1 (
    echo.
    echo ERRO: build falhou.
    exit /b 1
)

echo.
echo === Build concluido ===
echo Executavel: dist\extrator-xmls.exe
dir dist\extrator-xmls.exe
