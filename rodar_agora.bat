@echo off
REM ============================================================
REM  Dispara uma rodada na nuvem agora
REM    rodar_agora.bat          -> todos os estados
REM    rodar_agora.bat GO       -> so GO (bom para testar)
REM    rodar_agora.bat GO DF    -> GO e DF
REM ============================================================
cd /d "%~dp0"
if "%~1"=="" (
  gh workflow run robo-anjun.yml
) else (
  gh workflow run robo-anjun.yml -f estados="%*"
)
if errorlevel 1 ( pause & exit /b 1 )
echo.
echo Rodada disparada. Acompanhe no GitHub: repositorio robo-anjun ^> aba Actions
timeout /t 5 >nul
gh run list --workflow robo-anjun.yml --limit 1
pause
