@echo off
REM ============================================================
REM  Troca a autorizacao do Drive (que vence a cada 7 dias) pela
REM  CONTA DE SERVICO do robo (nao vence).
REM  Antes: baixe a chave JSON da conta de servico (vai para Downloads)
REM  e compartilhe as 2 pastas "Bases Consolidadas" com ela como Editor.
REM ============================================================
setlocal
cd /d "%~dp0"

set CHAVE=
for /f "delims=" %%f in ('dir /b /o-d "%USERPROFILE%\Downloads\robo-anjun-*.json" 2^>nul') do if not defined CHAVE set CHAVE=%USERPROFILE%\Downloads\%%f
if defined CHAVE (
  move /y "%CHAVE%" conta_servico.json >nul
  echo [OK] Chave movida para conta_servico.json
)
if not exist conta_servico.json (
  echo [ERRO] Nao achei a chave em Downloads ^(robo-anjun-xxxx.json^).
  pause & exit /b 1
)

echo.
echo === Testando o acesso as pastas do Drive ===
set PYTHON_EXE=C:\Python314\python.exe
if not exist "%PYTHON_EXE%" set PYTHON_EXE=python
"%PYTHON_EXE%" testar_conta_servico.py
if errorlevel 1 (
  echo.
  echo [ERRO] A conta de servico ainda nao ve as pastas. Compartilhe as 2 pastas
  echo "Bases Consolidadas" com robo-anjun@robo-anjun.iam.gserviceaccount.com como EDITOR.
  pause & exit /b 1
)

echo.
echo === Gravando no GitHub ===
gh secret set DRIVE_TOKEN_JSON < conta_servico.json
if errorlevel 1 ( echo [ERRO] segredo DRIVE_TOKEN_JSON & pause & exit /b 1 )
echo.
echo [OK] Pronto! O robo agora usa a conta de servico (nao vence mais).
pause
