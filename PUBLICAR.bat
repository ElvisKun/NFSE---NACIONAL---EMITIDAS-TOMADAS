@echo off
chcp 65001 >nul
setlocal

set "PASTA=%~dp0"
set "GIT=C:\Program Files\Git\bin\git.exe"
set "GH=C:\Program Files\GitHub CLI\gh.exe"

cd /d "%PASTA%"

echo.
echo ========================================
echo  Publicar NFSe Nacional no GitHub
echo ========================================
echo.

if not exist "%GIT%" (
    echo [ERRO] Git nao encontrado. Reinstale com: winget install Git.Git
    pause
    exit /b 1
)

"%GH%" auth status >nul 2>&1
if errorlevel 1 (
    echo Voce ainda nao esta logado no GitHub.
    echo.
    echo Siga as instrucoes na tela ^(escolha GitHub.com, HTTPS, login no navegador^).
    echo.
    "%GH%" auth login
    if errorlevel 1 (
        echo [ERRO] Login cancelado ou falhou.
        pause
        exit /b 1
    )
)

echo.
set /p REPO=nome do repositorio no GitHub [nfse-nacional-adn]: 
if "%REPO%"=="" set REPO=nfse-nacional-adn

echo.
echo Criando repositorio publico "%REPO%" e enviando arquivos...
echo.

"%GH%" repo create "%REPO%" --public --source=. --remote=origin --push --description "Download NFSe Nacional via API ADN - Python"

if errorlevel 1 (
    echo.
    echo Se o repositorio ja existir, tente:
    echo   "%GH%" repo view SEU_USUARIO/%REPO%
    echo   "%GIT%" remote add origin https://github.com/SEU_USUARIO/%REPO%.git
    echo   "%GIT%" push -u origin main
    pause
    exit /b 1
)

echo.
echo Pronto! Abra no navegador:
"%GH%" repo view --web
echo.
pause
