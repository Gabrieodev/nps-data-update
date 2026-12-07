@echo off
REM Cria o ambiente virtual (.venv) e instala as dependencias.
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    echo Criando ambiente virtual...
    py -3.15 -m venv .venv
    if errorlevel 1 (
        echo Python 3.11 nao encontrado pelo launcher "py"; tentando o python padrao...
        python -m venv .venv
    )
)
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
echo.
echo Pronto. Rode simular.bat para testar.
pause
