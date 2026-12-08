@echo off
setlocal EnableExtensions EnableDelayedExpansion
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================================
echo   ROBO CNPJ - CONFIGURACAO INICIAL (EXECUTAR UMA VEZ)
echo ============================================================
echo.

set "PYTHON_EXE="
call :find_python

if not defined PYTHON_EXE goto :sem_python

echo [OK] Python encontrado: "%PYTHON_EXE%"
echo.

if not exist ".venv\Scripts\python.exe" (
    echo Criando ambiente virtual .venv...
    "%PYTHON_EXE%" -m venv .venv
    if errorlevel 1 goto :erro_venv
    echo [OK] Ambiente virtual criado com sucesso.
) else (
    echo [OK] Ambiente virtual .venv ja existe. Reutilizando...
)

echo.
echo Atualizando pip e instalando dependencias de requirements.txt...
".venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 (
    echo [AVISO] Nao foi possivel atualizar o pip, continuando com a instalacao...
)

".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto :erro_pip

echo.
echo Instalando navegador Chromium do Playwright (apenas na primeira vez)...
".venv\Scripts\python.exe" -m playwright install chromium
if errorlevel 1 goto :erro_playwright

echo.
echo ============================================================
echo   CONFIGURACAO CONCLUIDA COM SUCESSO!
echo ============================================================
echo.
echo Agora voce ja pode usar o robo no dia a dia dando um duplo
echo clique em: iniciar_robo.bat
echo.
pause
exit /b 0

:sem_python
echo [ERRO] Nao foi possivel encontrar uma instalacao valida do Python.
echo.
echo Como resolver:
echo   1. Baixe e instale o Python em: https://www.python.org/downloads/
echo      IMPORTANTE: marque a opcao "Add python.exe to PATH" na instalacao.
echo   2. Se o Windows estiver abrindo a Microsoft Store ao digitar python:
echo      Abra Configuracoes ^> Aplicativos ^> Configuracoes avancadas de
echo      aplicativos ^> Aliases de execucao de aplicativos
echo      e DESATIVE "python.exe" e "python3.exe".
echo   3. Feche esta janela e execute setup.bat novamente.
echo.
pause
exit /b 1

:erro_venv
echo.
echo [ERRO] Falha ao criar o ambiente virtual .venv.
echo Verifique se o Python foi instalado completo com o modulo venv.
pause
exit /b 1

:erro_pip
echo.
echo [ERRO] Falha ao instalar as dependencias de requirements.txt.
echo Verifique sua conexao com a internet e tente rodar setup.bat novamente.
pause
exit /b 1

:erro_playwright
echo.
echo [ERRO] Falha ao baixar o navegador Chromium do Playwright.
echo Verifique sua conexao com a internet e tente rodar:
echo   .venv\Scripts\python.exe -m playwright install chromium
pause
exit /b 1

:: ------------------------------------------------------------
:: Sub-rotina robusta para localizar um Python real no Windows
:: (ignora o atalho falso da Microsoft Store em \WindowsApps\)
:: ------------------------------------------------------------
:find_python
:: 1) Tenta o Python Launcher oficial (py -3)
where py >nul 2>&1
if not errorlevel 1 (
    for /f "usebackq delims=" %%P in (`py -3 -c "import sys; print(sys.executable)" 2^>nul`) do (
        if exist "%%~P" (
            echo %%~P | findstr /i "\\WindowsApps\\" >nul
            if errorlevel 1 (
                set "PYTHON_EXE=%%~P"
                exit /b 0
            )
        )
    )
)

:: 2) Tenta todos os 'python' no PATH, pulando o stub da Microsoft Store
for /f "usebackq delims=" %%P in (`where python 2^>nul`) do (
    echo %%~P | findstr /i "\\WindowsApps\\" >nul
    if errorlevel 1 (
        "%%~P" -c "import sys" >nul 2>&1
        if not errorlevel 1 (
            set "PYTHON_EXE=%%~P"
            exit /b 0
        )
    )
)

:: 3) Tenta caminhos padrao de instalacao no Windows
if exist "%LocalAppData%\Python\bin\python.exe" (
    "%LocalAppData%\Python\bin\python.exe" -c "import sys" >nul 2>&1
    if not errorlevel 1 (
        set "PYTHON_EXE=%LocalAppData%\Python\bin\python.exe"
        exit /b 0
    )
)

for %%B in ("%LocalAppData%\Programs\Python" "%ProgramFiles%" "C:") do (
    if exist "%%~B" (
        for /f "delims=" %%D in ('dir /b /ad /o-n "%%~B\Python3*" 2^>nul') do (
            if exist "%%~B\%%D\python.exe" (
                "%%~B\%%D\python.exe" -c "import sys" >nul 2>&1
                if not errorlevel 1 (
                    set "PYTHON_EXE=%%~B\%%D\python.exe"
                    exit /b 0
                )
            )
        )
    )
)

exit /b 1
