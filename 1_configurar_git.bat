@echo off
chcp 65001 > nul
echo ========================================
echo   Configuracao inicial - roda UMA VEZ
echo ========================================
echo.

cd /d "%~dp0"

git init
git add .
git commit -m "Primeiro commit: script aniversarios API"

echo.
echo ----------------------------------------
echo Cole o endereco do repositorio GitHub:
echo (ex: https://github.com/seu-usuario/aniversarios-drumattos.git)
echo ----------------------------------------
set /p REPO_URL="URL do repositorio: "

git remote add origin %REPO_URL%
git branch -M main
git push -u origin main

echo.
echo ✅ Repositorio configurado e enviado para o GitHub!
echo.
pause
