@echo off
title Installation des dependances - Alpha FI Dashboard
color 0B

echo.
echo  ============================================
echo   Installation des dependances Python
echo   Alpha Fixed Income Dashboard
echo  ============================================
echo.

REM ── Vérifier que Python est installé ────────────────────────
python --version >nul 2>&1
if %errorlevel%==1 (
    echo  ERREUR : Python n'est pas installe ou pas dans le PATH.
    echo  Telecharge Python sur https://www.python.org/downloads/
    echo  Coche bien "Add Python to PATH" lors de l'installation.
    pause
    exit
)

echo  Python detecte :
python --version
echo.

REM ── Mettre à jour pip ────────────────────────────────────────
echo  Mise a jour de pip...
python -m pip install --upgrade pip --quiet
echo  pip OK
echo.

REM ── Installer les dependances ────────────────────────────────
echo  Installation des dependances en cours...
echo  (Cette operation peut prendre quelques minutes)
echo.

python -m pip install streamlit --quiet
echo  [OK] streamlit

python -m pip install pandas --quiet
echo  [OK] pandas

python -m pip install numpy --quiet
echo  [OK] numpy

python -m pip install plotly --quiet
echo  [OK] plotly

python -m pip install openpyxl --quiet
echo  [OK] openpyxl

python -m pip install requests --quiet
echo  [OK] requests

python -m pip install pyxlsb --quiet
echo  [OK] pyxlsb

python -m pip install python-dateutil --quiet
echo  [OK] python-dateutil

python -m pip install urllib3 --quiet
echo  [OK] urllib3

python -m pip install python-pptx --quiet
echo  [OK] python-pptx

python -m pip install Pillow --quiet
echo  [OK] Pillow

python -m pip install pyarrow --quiet
echo  [OK] pyarrow

echo.
echo  ============================================
echo   Toutes les dependances sont installees !
echo  ============================================
echo.
echo  Tu peux maintenant lancer le dashboard
echo  via Launch_Dashboard.bat ou le raccourci.
echo.
pause
