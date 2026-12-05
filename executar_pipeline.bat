@echo off
REM ============================================================
REM  Atualizacao automatica das bases NPS - usar no Agendador de Tarefas
REM  Nao pergunta nada. Codigo de saida: 0 ok | 1 falha | 2 ja em execucao | 3 ok com avisos
REM ============================================================
setlocal
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8

if not exist "logs" mkdir "logs"

if not exist ".venv\Scripts\python.exe" (
    echo [%date% %time%] ERRO: ambiente virtual nao encontrado em "%~dp0.venv". Execute instalar_ambiente.bat >> "logs\agendador.log"
    exit /b 9
)

echo [%date% %time%] Iniciando pipeline NPS >> "logs\agendador.log"
".venv\Scripts\python.exe" pipeline_nps.py --auto >> "logs\agendador.log" 2>&1
set CODIGO=%ERRORLEVEL%
echo [%date% %time%] Fim - codigo de saida %CODIGO% >> "logs\agendador.log"

exit /b %CODIGO%
