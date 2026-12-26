@echo off
chcp 65001 >nul
echo ============================================================
echo   AvaliaPro Beta - ABNT NBR 14.653-2 (SisReN / SisDEA)
echo ============================================================
echo.

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo [ERRO] Python nao encontrado neste computador.
    echo Instale o Python 3.11+ em https://www.python.org/downloads/
    echo IMPORTANTE: marque a opcao "Add Python to PATH" na instalacao.
    pause
    exit /b 1
)

if not exist ".venv" (
    echo [1/3] Criando ambiente virtual Python (.venv)...
    python -m venv .venv
)

echo [2/3] Ativando ambiente e verificando bibliotecas...
call .venv\Scripts\activate.bat
pip install --quiet --upgrade pip
pip install --quiet -r requirements.txt

echo [3/3] Iniciando AvaliaPro no navegador...
echo (Mantenha esta janela preta aberta enquanto estiver usando o robo)
echo.
streamlit run app.py
pause
