@echo off
setlocal EnableExtensions EnableDelayedExpansion
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================================
echo   ROBO CNPJ - INICIANDO DISPARADOR WHATSAPP
echo ============================================================
echo.

set "PYTHON_EXE="

:: 1) Prioriza o ambiente virtual criado pelo setup.bat
if exist ".venv\Scripts\python.exe" (
    set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
) else (
    call :find_python
)

if not defined PYTHON_EXE goto :sem_python

:: Verifica rapidamente se as dependencias basicas estao instaladas (sem exigir internet)
"%PYTHON_EXE%" -c "import importlib.util, sys; sys.exit(0 if all(importlib.util.find_spec(m) for m in ('pandas','openpyxl','playwright')) else 1)" >nul 2>&1
if errorlevel 1 goto :sem_deps

echo [OK] Usando Python: "%PYTHON_EXE%"
echo Abrindo o disparador... Feche o Contatos_CRM.xlsx antes de iniciar.
echo.

"%PYTHON_EXE%" Scripts\disparador.py %*
set "EXIT_CODE=%errorlevel%"

if not "%EXIT_CODE%"=="0" (
    echo.
    echo [ERRO] O disparador foi encerrado com codigo %EXIT_CODE%.
    pause
    exit /b %EXIT_CODE%
)

exit /b 0

:sem_python
echo [ERRO] Python nao encontrado ou bloqueado pelo atalho da Microsoft Store.
echo.
echo Como resolver:
echo   1. Baixe e instale o Python oficial em:
echo      https://www.python.org/downloads/
echo      Marque a caixa "Add python.exe to PATH" na tela de instalacao.
echo.
echo   2. Se o Windows abrir a Microsoft Store ao tentar usar o Python:
echo      Va em Configuracoes ^> Aplicativos ^> Configuracoes avancadas de
echo      aplicativos ^> Aliases de execucao de aplicativos
echo      e DESATIVE "python.exe" e "python3.exe".
echo.
echo   3. Depois, execute setup.bat uma unica vez e tente novamente.
echo.
pause
exit /b 1

:sem_deps
echo [AVISO] As bibliotecas necessarias ainda nao estao instaladas neste Python:
echo         "%PYTHON_EXE%"
echo.
echo Execute o arquivo "setup.bat" uma unica vez para preparar o ambiente
echo virtual .venv com as dependencias e depois abra "iniciar_robo.bat" novamente.
echo.
pause
exit /b 1

:: ------------------------------------------------------------
:: Sub-rotina robusta para localizar um Python real no Windows
:: (ignora o atalho falso da Microsoft Store em \WindowsApps\)
:: ------------------------------------------------------------
:find_python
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
