@echo off
setlocal EnableExtensions

title Installation des dependances - Alpha FI Dashboard
color 0B

echo.
echo  ============================================
echo   Installation des dependances Python
echo   Alpha Fixed Income Dashboard
echo  ============================================
echo.

REM =========================================================================
REM Chemins
REM =========================================================================
set "PROJECT_DIR=%~dp0"
set "REQUIREMENTS_FILE=%PROJECT_DIR%requirements-dashboard.txt"

if not exist "%REQUIREMENTS_FILE%" (
    echo ERREUR : requirements-dashboard.txt est introuvable :
    echo %REQUIREMENTS_FILE%
    echo.
    pause
    exit /b 1
)

REM =========================================================================
REM Utilisation obligatoire de Python 3.12
REM =========================================================================
echo Verification de Python 3.12...

py -3.12 --version >nul 2>&1

if errorlevel 1 (
    echo.
    echo ERREUR : Python 3.12 n'est pas installe.
    echo.
    echo Installe Python 3.12 64-bit depuis :
    echo https://www.python.org/downloads/release/python-312/
    echo.
    echo Puis relance ce fichier.
    echo.
    pause
    exit /b 1
)

echo Python utilise :
py -3.12 --version
py -3.12 -c "import sys; print(sys.executable)"
echo.

REM =========================================================================
REM Mise a jour de pip
REM =========================================================================
echo Mise a jour de pip...

py -3.12 -m pip install --upgrade pip

if errorlevel 1 (
    echo.
    echo ERREUR : impossible de mettre pip a jour.
    echo.
    pause
    exit /b 1
)

echo.
echo [OK] pip
echo.

REM =========================================================================
REM Installation des dependances
REM =========================================================================
echo Installation des dependances en cours...
echo Cette operation peut prendre quelques minutes.
echo.

REM --only-binary evite la compilation locale de NumPy, pandas, etc.
py -3.12 -m pip install ^
    --upgrade ^
    --only-binary=:all: ^
    -r "%REQUIREMENTS_FILE%"

if errorlevel 1 (
    echo.
    echo ============================================
    echo ERREUR : l'installation des dependances a echoue.
    echo ============================================
    echo.
    echo Verifie que Python 3.12 64-bit est bien installe.
    echo.
    pause
    exit /b 1
)

echo.
echo [OK] Toutes les dependances ont ete installees.
echo.

REM =========================================================================
REM Verification des imports principaux
REM =========================================================================
echo Verification des imports principaux...

py -3.12 -c "import streamlit, altair, google.protobuf, packaging, pandas, numpy, plotly, openpyxl, requests, pyxlsb, xlrd, dateutil, urllib3, pyarrow, lxml, bs4, pptx, PIL, win32com.client; print('Tous les imports sont OK')"

if errorlevel 1 (
    echo.
    echo ============================================
    echo ATTENTION : un ou plusieurs imports ont echoue.
    echo ============================================
    echo.
    echo Consulte le message ci-dessus pour identifier le module concerne.
    echo.
    pause
    exit /b 1
)

echo.
echo ============================================
echo Installation terminee avec succes !
echo ============================================
echo.
echo Python utilise :
py -3.12 -c "import sys; print(sys.executable)"
echo.
echo Tu peux maintenant lancer :
echo Launch_Dashboard.vbs
echo.
echo Ou creer le raccourci avec :
echo Install_Shortcut.ps1
echo.

pause
endlocal
exit /b 0
