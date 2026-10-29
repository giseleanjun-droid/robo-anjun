@echo off
REM ============================================================
REM  Roda o robo AQUI no notebook (mesmo codigo da nuvem):
REM  busca no SRM pela API e grava DIRETO nas planilhas BD_*.
REM    rodar_no_notebook.bat             -> tudo (SLA + BACKLOG, todos os estados)
REM    rodar_no_notebook.bat GO DF       -> so esses estados (SLA + BACKLOG)
REM  Para so o backlog:  set TIPOS=BACKLOG  antes de rodar.
REM  Nao rode ao mesmo tempo que a nuvem (04h17 / 15h17).
REM ============================================================
setlocal
cd /d "%~dp0robo"
set PYTHON_EXE=C:\Python314\python.exe
if not exist "%PYTHON_EXE%" set PYTHON_EXE=python

set SRM_SESSAO=%~dp0..\..\CONTA\SRM.json
set DRIVE_TOKEN=%~dp0conta_servico.json
if not exist "%DRIVE_TOKEN%" set DRIVE_TOKEN=%~dp0token_drive.json
if not "%~1"=="" set ESTADOS=%*
set PYTHONIOENCODING=utf-8

"%PYTHON_EXE%" -m pip install --quiet pandas openpyxl requests google-api-python-client google-auth
"%PYTHON_EXE%" -u run_cloud.py
set RC=%ERRORLEVEL%
echo.
if %RC%==0 (echo [OK] Planilhas atualizadas.) else if %RC%==2 (echo [ERRO] Sessao do SRM caiu: rode atualizar_sessao.bat) else (echo [ERRO] Algo falhou - veja as mensagens acima.)
pause
exit /b %RC%
