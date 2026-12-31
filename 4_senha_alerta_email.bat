@echo off
REM ============================================================
REM  Alerta por e-mail (sessao do SRM caiu / rodada falhou)
REM  1) Gere a SENHA DE APP do Gmail: https://myaccount.google.com/apppasswords
REM     (precisa da verificacao em 2 etapas ligada na conta)
REM  2) Rode este arquivo e cole a senha de 16 letras quando pedir.
REM  Ele manda um e-mail de TESTE e, se chegar, grava a senha no GitHub.
REM ============================================================
setlocal
cd /d "%~dp0"
set PYTHON_EXE=C:\Python314\python.exe
if not exist "%PYTHON_EXE%" set PYTHON_EXE=python

set /p REMET=Digite o seu e-mail do Gmail e aperte ENTER:
set DEST=%REMET%
echo E-mail que ENVIA e RECEBE o alerta: %REMET%
set /p SENHA=Cole a SENHA DE APP do Gmail (16 letras) e aperte ENTER:
set SENHA=%SENHA: =%

"%PYTHON_EXE%" -c "import smtplib,ssl,os;from email.message import EmailMessage;m=EmailMessage();m['From']=os.environ['REMET'];m['To']=os.environ['DEST'];m['Subject']='Robo Anjun: teste do alerta';m.set_content('Se voce recebeu este e-mail, o alerta do robo esta funcionando.');s=smtplib.SMTP_SSL('smtp.gmail.com',465,context=ssl.create_default_context());s.login(os.environ['REMET'],os.environ['SENHA']);s.send_message(m);s.quit();print('[OK] E-mail de teste enviado para',os.environ['DEST'])"
if errorlevel 1 (
  echo.
  echo [ERRO] O Gmail recusou a senha. Confira se e a SENHA DE APP ^(16 letras^), nao a senha normal.
  pause & exit /b 1
)

gh secret set ALERTA_REMETENTE --body "%REMET%"
gh secret set ALERTA_PARA --body "%DEST%"
gh secret set ALERTA_SENHA --body "%SENHA%"
if errorlevel 1 ( echo [ERRO] ao gravar no GitHub & pause & exit /b 1 )
echo.
echo [OK] Alerta configurado. Confira a caixa de entrada: chegou o "Robo Anjun: teste do alerta".
pause
