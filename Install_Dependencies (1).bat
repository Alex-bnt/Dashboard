@echo off
setlocal

title Installation des dependances - Alpha FI Dashboard
color 0B

echo.
echo  ============================================
echo   Installation des dependances Python
echo   Alpha Fixed Income Dashboard
echo  ============================================
echo.

REM ── Verifier que Python est installe ────────────────────────
python --version >nul 2>&1

if errorlevel 1 (
    echo  ERREUR : Python n'est pas installe ou pas dans le PATH.
    echo  Telecharge Python sur :
    echo  https://www.python.org/downloads/
    echo.
    echo  Coche bien "Add Python to PATH" lors de l'installation.
    pause
    exit /b 1
)

echo  Python detecte :
python --version
echo.

REM ── Mettre a jour pip ────────────────────────────────────────
echo  Mise a jour de pip...
python -m pip install --upgrade pip --quiet

if errorlevel 1 (
    echo  ERREUR : impossible de mettre pip a jour.
    pause
    exit /b 1
)

echo  [OK] pip
echo.

REM ── Installer les dependances ────────────────────────────────
echo  Installation des dependances en cours...
echo  Cette operation peut prendre quelques minutes.
echo.

python -m pip install ^
    "streamlit==1.35.0" ^
    "altair==5.3.0" ^
    "protobuf==4.25.3" ^
    pandas ^
    numpy ^
    plotly ^
    openpyxl ^
    requests ^
    pyxlsb ^
    xlrd==2.0.1 ^
    python-dateutil ^
    urllib3 ^
    pyarrow ^
    lxml ^
    beautifulsoup4 ^
    python-pptx ^
    Pillow ^
    pywin32 ^
    --quiet

if errorlevel 1 (
    echo.
    echo  ERREUR : l'installation des dependances a echoue.
    echo  Relance le fichier en tant qu'administrateur si necessaire.
    pause
    exit /b 1
)

echo.
echo  [OK] streamlit 1.35.0
echo  [OK] altair 5.3.0
echo  [OK] protobuf 4.25.3
echo  [OK] pandas
echo  [OK] numpy
echo  [OK] plotly
echo  [OK] openpyxl
echo  [OK] requests
echo  [OK] pyxlsb
echo  [OK] xlrd 2.0.1
echo  [OK] python-dateutil
echo  [OK] urllib3
echo  [OK] pyarrow
echo  [OK] lxml
echo  [OK] beautifulsoup4
echo  [OK] python-pptx
echo  [OK] Pillow
echo  [OK] pywin32

echo.
echo  Verification des imports principaux...
python -c "import streamlit, altair, google.protobuf, pandas, numpy, plotly, openpyxl, requests, pyxlsb, xlrd, dateutil, urllib3, pyarrow, lxml, bs4, pptx, PIL, win32com.client; print('Tous les imports sont OK')"

if errorlevel 1 (
    echo.
    echo  ATTENTION : au moins un import n'a pas fonctionne.
    echo  Consulte le message ci-dessus pour identifier le module concerne.
    pause
    exit /b 1
)

echo.
echo  ============================================
echo   Toutes les dependances sont installees !
echo  ============================================
echo.
echo  Tu peux maintenant lancer le dashboard
echo  via Launch_Dashboard.bat ou le raccourci.
echo.

pause
endlocal
