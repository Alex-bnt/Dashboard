@echo off
setlocal EnableExtensions

title Installation Alpha Fixed Income Dashboard
color 0B

echo.
echo  ============================================
echo   Installation Alpha Fixed Income Dashboard
echo  ============================================
echo.

REM =========================================================================
REM Chemins du projet
REM =========================================================================
set "PROJECT_DIR=%~dp0"
set "REQUIREMENTS_FILE=%PROJECT_DIR%requirements-dashboard.txt"

if not exist "%REQUIREMENTS_FILE%" (
    echo.
    echo ERREUR : le fichier requirements-dashboard.txt est introuvable.
    echo.
    echo Chemin recherche :
    echo %REQUIREMENTS_FILE%
    echo.
    pause
    exit /b 1
)

REM =========================================================================
REM Recherche de Python 3.12
REM =========================================================================
echo Verification de Python 3.12...

set "PYTHON_CMD="

py -3.12 --version >nul 2>&1

if not errorlevel 1 (
    set "PYTHON_CMD=py -3.12"
    goto python_found
)

REM Fallback : utilise python.exe si Python 3.12 est la version par defaut
python --version >nul 2>&1

if errorlevel 1 (
    echo.
    echo ERREUR : Python est introuvable.
    echo.
    echo Installe Python 3.12 64-bit depuis :
    echo https://www.python.org/downloads/release/python-312/
    echo.
    echo Pendant l'installation, coche :
    echo   Add python.exe to PATH
    echo   Install launcher for all users
    echo.
    pause
    exit /b 1
)

for /f "tokens=2" %%V in ('python --version 2^>^&1') do set "PYTHON_VERSION=%%V"

echo Version Python detectee : %PYTHON_VERSION%

echo %PYTHON_VERSION% | findstr /b "3.12." >nul

if errorlevel 1 (
    echo.
    echo ERREUR : Python 3.12 est necessaire pour ce dashboard.
    echo Version detectee : %PYTHON_VERSION%
    echo.
    echo Installe Python 3.12 64-bit depuis :
    echo https://www.python.org/downloads/release/python-312/
    echo.
    pause
    exit /b 1
)

set "PYTHON_CMD=python"

:python_found

echo.
echo Python utilise :
%PYTHON_CMD% --version

echo Executable Python :
%PYTHON_CMD% -c "import sys; print(sys.executable)"

echo.

REM =========================================================================
REM Verification de pip
REM =========================================================================
echo Verification de pip...

%PYTHON_CMD% -m pip --version >nul 2>&1

if errorlevel 1 (
    echo pip est absent. Installation de pip...

    %PYTHON_CMD% -m ensurepip --upgrade

    if errorlevel 1 (
        echo.
        echo ERREUR : impossible d'installer pip.
        echo.
        pause
        exit /b 1
    )
)

echo [OK] pip disponible
echo.

REM =========================================================================
REM Mise a jour de pip et des outils de compilation
REM =========================================================================
echo Mise a jour des outils Python...

%PYTHON_CMD% -m pip install --upgrade ^
    pip ^
    setuptools ^
    wheel ^
    packaging

if errorlevel 1 (
    echo.
    echo ERREUR : impossible de mettre a jour les outils Python.
    echo.
    pause
    exit /b 1
)

echo [OK] pip, setuptools, wheel et packaging
echo.

REM =========================================================================
REM Installation de toutes les dependances du dashboard
REM =========================================================================
echo.
echo Installation des dependances du dashboard...
echo Cette operation peut prendre plusieurs minutes.
echo.

%PYTHON_CMD% -m pip install ^
    --upgrade ^
    --prefer-binary ^
    -r "%REQUIREMENTS_FILE%"

if errorlevel 1 (
    echo.
    echo ============================================
    echo ERREUR : installation des dependances echouee.
    echo ============================================
    echo.
    echo Consulte les messages affiches ci-dessus.
    echo.
    pause
    exit /b 1
)

echo.
echo [OK] Toutes les dependances sont installees.
echo.

REM =========================================================================
REM Verification des imports principaux
REM =========================================================================
echo Verification des modules principaux...

%PYTHON_CMD% -c "import streamlit, altair, google.protobuf, packaging, pandas, numpy, plotly, openpyxl, requests, pyxlsb, xlrd, dateutil, urllib3, pyarrow, lxml, bs4, pptx, PIL, win32com.client; print('Tous les imports principaux sont OK')"

if errorlevel 1 (
    echo.
    echo ============================================
    echo ATTENTION : un ou plusieurs imports ont echoue.
    echo ============================================
    echo.
    echo Le dashboard risque de ne pas fonctionner correctement.
    echo.
    pause
    exit /b 1
)

echo.
echo ============================================
echo Installation terminee avec succes !
echo ============================================
echo.
echo Le dashboard peut maintenant etre lance avec :
echo.
echo   Launch_Dashboard.vbs
echo.
echo Tu peux ensuite creer le raccourci avec :
echo.
echo   Install_Shortcut.ps1
echo.

pause
endlocal
exit /b 0
