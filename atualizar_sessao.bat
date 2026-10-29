@echo off
REM ============================================================
REM  Use quando chegar o aviso "a sessao caiu"
REM  1) abre o SRM para voce logar (resolva o reCAPTCHA e aperte ENTER)
REM  2) manda a sessao nova para o GitHub
REM ============================================================
cd /d "%~dp0"
set PYTHON_EXE=C:\Python314\python.exe
if not exist "%PYTHON_EXE%" set PYTHON_EXE=python

"%PYTHON_EXE%" "..\..\OUTROS\LOGIN.py"
if errorlevel 1 goto erro
gh secret set SRM_JSON < "..\..\CONTA\SRM.json"
if errorlevel 1 goto erro
echo.
echo [OK] Sessao nova enviada. A proxima rodada ja usa ela.
pause
exit /b 0
:erro
echo.
echo [ERRO] Algo deu errado - veja a mensagem acima.
pause
exit /b 1
