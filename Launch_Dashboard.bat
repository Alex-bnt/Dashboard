@echo off
setlocal EnableExtensions

title Alpha Fixed Income Dashboard
color 0B

echo.
echo  ============================================
echo   Alpha Fixed Income Dashboard - Launching
echo  ============================================
echo.

REM =========================================================================
REM Chemins
REM =========================================================================
set "DASHBOARD_DIR=%~dp0"
set "DASHBOARD=%DASHBOARD_DIR%Dashboard.py"
set "PORT=8501"

REM Utilise le Python disponible dans le PATH de l'utilisateur.
REM Il doit être le même que celui utilisé pour l'installation des packages.
set "PYTHON=python"

if not exist "%DASHBOARD%" (
    echo ERREUR : Dashboard.py est introuvable :
    echo %DASHBOARD%
    pause
    exit /b 1
)

echo Python utilise :
"%PYTHON%" -c "import sys; print(sys.executable)"
echo.

echo Version Streamlit :
"%PYTHON%" -c "import streamlit; print(streamlit.__version__)"
echo.

REM =========================================================================
REM Nettoyage du port
REM =========================================================================
echo Nettoyage du port %PORT%...

for /f "tokens=5" %%a in ('
    netstat -ano ^| findstr :%PORT% ^| findstr LISTENING 2^>nul
') do (
    echo Fermeture du processus utilisant le port %PORT% : %%a
    taskkill /PID %%a /F >nul 2>&1
)

timeout /t 2 /nobreak >nul

REM =========================================================================
REM Eviter l'auto-launch interne de Dashboard.py
REM =========================================================================
set "STREAMLIT_RUN=1"

REM =========================================================================
REM Lancement Streamlit
REM Les options doivent être placées AVANT le séparateur éventuel "--".
REM Ici, aucun "--" n'est nécessaire.
REM =========================================================================
echo Demarrage du dashboard...
echo.

start "" /b "%PYTHON%" -m streamlit run "%DASHBOARD%" ^
    --server.port=%PORT% ^
    --server.headless=true ^
    --browser.gatherUsageStats=false ^
    --server.runOnSave=false ^
    --browser.serverAddress=localhost ^
    --theme.base=dark ^
    --theme.primaryColor=#00A0E3 ^
    --theme.backgroundColor=#0B1220 ^
    --theme.secondaryBackgroundColor=#0E1422 ^
    --theme.textColor=#F4FAFF ^
    --theme.font="sans serif"

REM =========================================================================
REM Attendre que le serveur soit prêt
REM =========================================================================
echo Chargement en cours...

set /a WAIT_COUNT=0

:wait_loop
netstat -ano | findstr :%PORT% | findstr LISTENING >nul 2>&1

if %errorlevel%==0 (
    goto server_ready
)

set /a WAIT_COUNT+=1

if %WAIT_COUNT% GEQ 60 (
    echo.
    echo ERREUR : Streamlit ne semble pas avoir demarre.
    echo Verifie le terminal ou lance manuellement :
    echo "%PYTHON%" -m streamlit run "%DASHBOARD%"
    pause
    exit /b 1
)

timeout /t 1 /nobreak >nul
goto wait_loop

:server_ready

echo.
echo Dashboard pret !
echo.

REM =========================================================================
REM Ouvrir le navigateur
REM =========================================================================
start "" "http://localhost:%PORT%"

echo Dashboard ouvert dans le navigateur.
echo Cette fenetre peut etre fermee.
echo.

timeout /t 3 /nobreak >nul

endlocal
exit /b 0
