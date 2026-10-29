@echo off
REM ============================================================
REM  PASSO 2 - cria o repositorio PRIVADO "robo-anjun" no seu GitHub,
REM  envia o robo e guarda os segredos (sessao do SRM + token do Drive).
REM  Pode rodar de novo sempre que quiser atualizar o codigo na nuvem.
REM ============================================================
setlocal
cd /d "%~dp0"

where git >nul 2>nul
if errorlevel 1 (
  echo [ERRO] Falta o Git. No Prompt de Comando rode:  winget install --id Git.Git -e
  echo Depois FECHE e abra de novo o Prompt de Comando.
  pause & exit /b 1
)
where gh >nul 2>nul
if errorlevel 1 (
  echo [ERRO] Falta o GitHub CLI. No Prompt de Comando rode:  winget install --id GitHub.cli -e
  echo Depois FECHE e abra de novo o Prompt de Comando.
  pause & exit /b 1
)
if not exist token_drive.json (
  echo [ERRO] Falta token_drive.json. Rode antes o 1_autorizar_drive.bat
  pause & exit /b 1
)
if not exist "..\..\CONTA\SRM.json" (
  echo [ERRO] Falta CODIGOS\CONTA\SRM.json. Rode antes o OUTROS\LOGIN.py
  pause & exit /b 1
)

echo.
echo === Entrando no GitHub (vai abrir o navegador) ===
gh auth status >nul 2>nul
if errorlevel 1 gh auth login --hostname github.com --git-protocol https --web
if errorlevel 1 ( echo [ERRO] Login no GitHub falhou. & pause & exit /b 1 )
gh auth setup-git

echo.
echo === Preparando os arquivos ===
if not exist .git (
  git init -b main
  git config user.name "Robo Anjun"
  git config user.email "robo-anjun@users.noreply.github.com"
)
if not exist .github\workflows mkdir .github\workflows
copy /y workflow_robo-anjun.yml .github\workflows\robo-anjun.yml >nul
git add -A
git commit -q -m "Robo Anjun SRM - atualizacao" >nul 2>nul

echo.
echo === Enviando para o repositorio privado robo-anjun ===
git remote get-url origin >nul 2>nul
if errorlevel 1 (
  gh repo view robo-anjun >nul 2>nul
  if errorlevel 1 (
    gh repo create robo-anjun --private --source . --remote origin
  ) else (
    for /f %%u in ('gh api user -q .login') do git remote add origin https://github.com/%%u/robo-anjun.git
  )
)
git push -u origin main
if errorlevel 1 ( echo [ERRO] Falha ao enviar os arquivos. & pause & exit /b 1 )

echo.
echo === Guardando os segredos no GitHub (ficam criptografados) ===
gh secret set SRM_JSON < "..\..\CONTA\SRM.json"
if errorlevel 1 ( echo [ERRO] segredo SRM_JSON & pause & exit /b 1 )
gh secret set DRIVE_TOKEN_JSON < token_drive.json
if errorlevel 1 ( echo [ERRO] segredo DRIVE_TOKEN_JSON & pause & exit /b 1 )

echo.
set /p ALERTA=Configurar alerta por e-mail quando a sessao cair? (s/n): 
if /i not "%ALERTA%"=="s" goto fim
set /p REMET=Gmail que ENVIA o alerta: 
set /p DEST=E-mail que RECEBE o alerta: 
gh secret set ALERTA_REMETENTE --body "%REMET%"
gh secret set ALERTA_PARA --body "%DEST%"
echo Agora cole a SENHA DE APP do Gmail (16 letras, sem espacos) e aperte ENTER:
gh secret set ALERTA_SENHA

:fim
echo.
echo [OK] Tudo pronto! O robo roda sozinho as 04h (completo) , 15h e 19h seg-sex (so backlog) (horario de Brasilia).
echo Para testar agora so com GO:   rodar_agora.bat GO
pause
