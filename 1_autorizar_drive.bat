@echo off
REM ============================================================
REM  PASSO 1 - autoriza o robo a gravar no SEU Google Drive (so uma vez)
REM  Precisa do client_secret.json nesta pasta (veja o LEIA-ME).
REM ============================================================
cd /d "%~dp0"
set PYTHON_EXE=C:\Python314\python.exe
if not exist "%PYTHON_EXE%" set PYTHON_EXE=python

if not exist client_secret.json (
  echo [ERRO] Falta o client_secret.json nesta pasta. Veja o LEIA-ME, passo 1.
  pause
  exit /b 1
)
echo Instalando bibliotecas do Google (uma vez so)...
"%PYTHON_EXE%" -m pip install --quiet google-auth-oauthlib google-api-python-client
"%PYTHON_EXE%" autorizar_drive.py
