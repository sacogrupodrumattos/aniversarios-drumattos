@echo off
echo ========================================
echo   Atualiza planilha no GitHub
echo   (rodar sempre que atualizar o Excel)
echo ========================================
echo.

cd /d "%~dp0"

copy /Y "..\Aniversariantes.xlsm" "Aniversariantes.xlsm"
if errorlevel 1 (
    echo ERRO: nao conseguiu copiar a planilha.
    pause
    exit /b 1
)

git add Aniversariantes.xlsm
git diff --cached --quiet
if errorlevel 1 (
    git commit -m "Atualiza planilha - %DATE% %TIME:~0,5%"
    git push
    echo.
    echo Planilha atualizada no GitHub com sucesso!
) else (
    echo.
    echo Planilha sem alteracoes - nenhum commit necessario.
)

echo.
pause
