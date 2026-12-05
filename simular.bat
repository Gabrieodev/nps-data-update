@echo off
REM Apenas analisa e mostra o que seria inserido. Nao altera nenhuma base.
setlocal
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
".venv\Scripts\python.exe" pipeline_nps.py --simular
echo.
pause
