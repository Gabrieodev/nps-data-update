@echo off
REM Execucao manual: mostra o resumo e pergunta S/N antes de inserir (como antes).
setlocal
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
".venv\Scripts\python.exe" pipeline_nps.py
echo.
echo Codigo de saida: %ERRORLEVEL%
pause
