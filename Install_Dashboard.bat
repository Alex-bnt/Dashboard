@echo off
setlocal EnableExtensions EnableDelayedExpansion

title Alpha Fixed Income Dashboard Installation
color 0B

REM ============================================================================
REM CONFIGURATION
REM ============================================================================

set "DASHBOARD_RELATIVE_PATH=IDT\FIXED INCOME PLATFORM\ECHANGES\DASHBOARD"

set "PRIMARY_PROJECT_DIR=P:\%DASHBOARD_RELATIVE_PATH%"
set "FALLBACK_PROJECT_DIR=L:\%DASHBOARD_RELATIVE_PATH%"

REM Dossier contenant ce fichier BAT.
for %%I in ("%~dp0.") do (
    set "INSTALL_DIR=%%~fI"
)

REM Le dashboard est normalement le parent du dossier Install.
for %%I in ("%INSTALL_DIR%\..") do (
    set "LOCAL_PROJECT_DIR=%%~fI"
)

set "INSTALL_DRIVE=%~d0"

set "PROJECT_DIR="
set "PROJECT_DRIVE="

set "REQUIREMENTS_FILE="
set "DASHBOARD_FILE="
set "LAUNCHER_VBS="
set "LOGO_DIR="

set "SHORTCUT_SCRIPT_SOURCE="
set "SHORTCUT_SCRIPT_LOCAL="
set "SHORTCUT_OUTPUT_FILE="

REM Logs.
set "TEMP_LOG_DIR=%LOCALAPPDATA%\AlphaFIDashboard"
set "TEMP_LOG_FILE=%TEMP_LOG_DIR%\dashboard_installation.log"

set "LOG_DIR=%TEMP_LOG_DIR%"
set "LOG_FILE=%TEMP_LOG_FILE%"

REM Python sélectionné.
set "PYTHON_EXE="
set "PYTHON_VERSION="
set "PYTHON_MAJOR="
set "PYTHON_MINOR="
set "PYTHON_MICRO="
set "PYTHON_ARCHITECTURE="

REM Python candidat.
set "CANDIDATE_PYTHON="
set "CANDIDATE_VERSION="
set "CANDIDATE_MAJOR="
set "CANDIDATE_MINOR="
set "CANDIDATE_MICRO="
set "CANDIDATE_ARCH="
set "CANDIDATE_EXE="

REM Fichiers temporaires.
set "PYTHON_PROBE_FILE=%TEMP%\alpha_fi_python_probe_%RANDOM%_%RANDOM%.txt"
set "PYTHON_CANDIDATE_FILE=%TEMP%\alpha_fi_python_candidate_%RANDOM%_%RANDOM%.txt"
set "VERSION_CHECK_SCRIPT=%TEMP%\alpha_fi_check_requirements_%RANDOM%_%RANDOM%.py"
set "SHORTCUT_SCRIPT_LOCAL=%TEMP%\alpha_fi_shortcut_%RANDOM%_%RANDOM%.ps1"
set "SHORTCUT_OUTPUT_FILE=%TEMP%\alpha_fi_shortcut_output_%RANDOM%_%RANDOM%.log"
set "PS_SYNTAX_OUTPUT_FILE=%TEMP%\alpha_fi_ps_syntax_%RANDOM%_%RANDOM%.log"

set "FATAL_MESSAGE="
set "SHORTCUT_RESULT="
set "VERSION_CHECK_RESULT="
set "PS_SYNTAX_RESULT="

if not exist "%TEMP_LOG_DIR%" (
    mkdir "%TEMP_LOG_DIR%" >nul 2>&1
)

call :cleanup_temp_files

REM ============================================================================
REM HEADER
REM ============================================================================

cls

echo.
echo  ============================================================
echo   Alpha Fixed Income Dashboard Installation
echo  ============================================================
echo.
echo  Installer directory:
echo    %INSTALL_DIR%
echo.
echo  Expected dashboard directory:
echo    %LOCAL_PROJECT_DIR%
echo.

call :progress 2 "Initializing the installation"

call :log "Installation started."
call :log "Installer directory: %INSTALL_DIR%"
call :log "Expected dashboard directory: %LOCAL_PROJECT_DIR%"

REM ============================================================================
REM DETECTION DU DOSSIER DASHBOARD
REM ============================================================================

call :progress 5 "Checking dashboard locations"

echo.
echo  Checking dashboard locations...
echo.

REM 1. Dashboard à côté du dossier Install.
call :try_project_path "%LOCAL_PROJECT_DIR%"

if defined PROJECT_DIR (
    goto project_found
)

call :log "Dashboard unavailable next to installer: %LOCAL_PROJECT_DIR%"

REM 2. Dashboard sur P:.
if /I not "%LOCAL_PROJECT_DIR%"=="%PRIMARY_PROJECT_DIR%" (
    call :try_project_path "%PRIMARY_PROJECT_DIR%"

    if defined PROJECT_DIR (
        goto project_found
    )

    call :log "Dashboard unavailable on P: %PRIMARY_PROJECT_DIR%"
)

REM 3. Dashboard sur L:.
if /I not "%LOCAL_PROJECT_DIR%"=="%FALLBACK_PROJECT_DIR%" (
    call :try_project_path "%FALLBACK_PROJECT_DIR%"

    if defined PROJECT_DIR (
        goto project_found
    )

    call :log "Dashboard unavailable on L: %FALLBACK_PROJECT_DIR%"
)

set "FATAL_MESSAGE=The dashboard folder could not be found next to the installer or on P: or L:."
goto fatal

:project_found

for %%I in ("%PROJECT_DIR%") do (
    set "PROJECT_DIR=%%~fI"
    set "PROJECT_DRIVE=%%~dI"
)

set "REQUIREMENTS_FILE=%PROJECT_DIR%\requirements-dashboard.txt"
set "DASHBOARD_FILE=%PROJECT_DIR%\Dashboard.py"
set "LAUNCHER_VBS=%PROJECT_DIR%\Launch_Dashboard.vbs"
set "LOGO_DIR=%PROJECT_DIR%\logo"

set "LOG_DIR=%PROJECT_DIR%\data"
set "LOG_FILE=%LOG_DIR%\dashboard_installation.log"

if not exist "%LOG_DIR%" (
    mkdir "%LOG_DIR%" >nul 2>&1
)

if exist "%TEMP_LOG_FILE%" (
    type "%TEMP_LOG_FILE%" >> "%LOG_FILE%" 2>nul
)

echo.
echo  [OK] Dashboard location selected:
echo    %PROJECT_DIR%
echo.
echo  Dashboard drive:
echo    %PROJECT_DRIVE%
echo.

call :log "Dashboard location selected: %PROJECT_DIR%"
call :log "Dashboard drive selected: %PROJECT_DRIVE%"

REM ============================================================================
REM VALIDATION DES FICHIERS
REM ============================================================================

call :progress 10 "Checking required dashboard files"

if not exist "%DASHBOARD_FILE%" (
    set "FATAL_MESSAGE=Dashboard.py was not found: %DASHBOARD_FILE%"
    goto fatal
)

if not exist "%REQUIREMENTS_FILE%" (
    set "FATAL_MESSAGE=requirements-dashboard.txt was not found: %REQUIREMENTS_FILE%"
    goto fatal
)

if not exist "%LAUNCHER_VBS%" (
    set "FATAL_MESSAGE=Launch_Dashboard.vbs was not found: %LAUNCHER_VBS%"
    goto fatal
)

if not exist "%LOGO_DIR%\" (
    set "FATAL_MESSAGE=The logo folder was not found: %LOGO_DIR%"
    goto fatal
)

where powershell.exe >nul 2>&1

if errorlevel 1 (
    set "FATAL_MESSAGE=Windows PowerShell was not found."
    goto fatal
)

call :find_shortcut_script

if not defined SHORTCUT_SCRIPT_SOURCE (
    set "FATAL_MESSAGE=Install_Shortcut.ps1 was not found."
    goto fatal
)

echo.
echo  [OK] Shortcut script selected:
echo    %SHORTCUT_SCRIPT_SOURCE%
echo.

call :log "Shortcut script selected: %SHORTCUT_SCRIPT_SOURCE%"

REM ============================================================================
REM RECHERCHE ROBUSTE DE PYTHON
REM ============================================================================

call :progress 13 "Searching for installed Python versions"

echo.
echo  Searching for Python installations...
echo.

REM ----------------------------------------------------------------------------
REM SOURCE 1 : WINDOWS PYTHON LAUNCHER
REM ----------------------------------------------------------------------------

call :progress 14 "Checking the Windows Python launcher"

where py.exe >nul 2>&1

if not errorlevel 1 (
    py -3 -c "import sys; print(sys.executable)" > "%PYTHON_CANDIDATE_FILE%" 2>nul

    if not errorlevel 1 (
        set "CANDIDATE_PYTHON="
        set /p CANDIDATE_PYTHON=<"%PYTHON_CANDIDATE_FILE%"

        if defined CANDIDATE_PYTHON (
            call :try_python "!CANDIDATE_PYTHON!"
        )
    )

    py -c "import sys; print(sys.executable)" > "%PYTHON_CANDIDATE_FILE%" 2>nul

    if not errorlevel 1 (
        set "CANDIDATE_PYTHON="
        set /p CANDIDATE_PYTHON=<"%PYTHON_CANDIDATE_FILE%"

        if defined CANDIDATE_PYTHON (
            call :try_python "!CANDIDATE_PYTHON!"
        )
    )
)

REM ----------------------------------------------------------------------------
REM SOURCE 2 : PROGRAM FILES 64 BITS
REM ----------------------------------------------------------------------------

call :progress 15 "Checking Program Files for Python"

for /d %%D in ("%ProgramFiles%\Python*") do (
    call :try_python "%%~fD\python.exe"
)

for /d %%D in ("%ProgramFiles%\Python\Python*") do (
    call :try_python "%%~fD\python.exe"
)

call :try_python "%ProgramFiles%\Python\python.exe"

REM ----------------------------------------------------------------------------
REM SOURCE 3 : PROGRAM FILES 32 BITS
REM ----------------------------------------------------------------------------

if defined ProgramFiles(x86) (
    for /d %%D in ("%ProgramFiles(x86)%\Python*") do (
        call :try_python "%%~fD\python.exe"
    )

    for /d %%D in ("%ProgramFiles(x86)%\Python\Python*") do (
        call :try_python "%%~fD\python.exe"
    )

    call :try_python "%ProgramFiles(x86)%\Python\python.exe"
)

REM ----------------------------------------------------------------------------
REM SOURCE 4 : LOCALAPPDATA
REM ----------------------------------------------------------------------------

call :progress 16 "Checking LocalAppData for Python"

for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python*") do (
    call :try_python "%%~fD\python.exe"
)

call :try_python "%LOCALAPPDATA%\Programs\Python\python.exe"

REM ----------------------------------------------------------------------------
REM SOURCE 5 : DOSSIERS C:\Python*
REM ----------------------------------------------------------------------------

call :progress 17 "Checking common Python installation folders"

for /d %%D in ("C:\Python*") do (
    call :try_python "%%~fD\python.exe"
)

REM ----------------------------------------------------------------------------
REM SOURCE 6 : VERSIONS COURANTES
REM ----------------------------------------------------------------------------

call :try_python "C:\Program Files\Python315\python.exe"
call :try_python "C:\Program Files\Python314\python.exe"
call :try_python "C:\Program Files\Python313\python.exe"
call :try_python "C:\Program Files\Python312\python.exe"
call :try_python "C:\Program Files\Python311\python.exe"
call :try_python "C:\Program Files\Python310\python.exe"
call :try_python "C:\Program Files\Python39\python.exe"

REM ----------------------------------------------------------------------------
REM SOURCE 7 : PATH WINDOWS
REM ----------------------------------------------------------------------------

call :progress 18 "Checking the Windows PATH"

for /f "delims=" %%I in ('where python.exe 2^>nul') do (
    call :try_python "%%I"
)

for /f "delims=" %%I in ('where python3.exe 2^>nul') do (
    call :try_python "%%I"
)

REM ----------------------------------------------------------------------------
REM RESULTAT PYTHON
REM ----------------------------------------------------------------------------

if not defined PYTHON_EXE (
    echo.
    echo  No compatible Python installation was found.
    echo.
    echo  The installer checked:
    echo    - Windows Python launcher
    echo    - Program Files 64 bits
    echo    - Program Files 32 bits
    echo    - LocalAppData
    echo    - C:\Python*
    echo    - Python 3.9 to Python 3.15
    echo    - Windows PATH
    echo.

    set "FATAL_MESSAGE=No working Python installation with major version 3 or later was found."
    goto fatal
)

if not exist "!PYTHON_EXE!" (
    set "FATAL_MESSAGE=The selected Python executable does not exist: !PYTHON_EXE!"
    goto fatal
)

echo.
echo  Python selected:
echo    Version      : !PYTHON_VERSION!
echo    Major        : !PYTHON_MAJOR!
echo    Minor        : !PYTHON_MINOR!
echo    Micro        : !PYTHON_MICRO!
echo    Architecture : !PYTHON_ARCHITECTURE!
echo    Executable   : !PYTHON_EXE!
echo.

call :log "Python selected: !PYTHON_EXE!"
call :log "Python version: !PYTHON_VERSION!"
call :log "Python architecture: !PYTHON_ARCHITECTURE!"

REM ============================================================================
REM VALIDATION DE PIP
REM ============================================================================

call :progress 25 "Checking pip"

"!PYTHON_EXE!" -m pip --version >nul 2>&1

if errorlevel 1 (
    echo.
    echo  pip is not installed. Installing pip...
    echo.

    "!PYTHON_EXE!" -m ensurepip --upgrade

    if errorlevel 1 (
        set "FATAL_MESSAGE=Unable to install pip."
        goto fatal
    )
)

echo.
echo  [OK] pip is available
echo.

call :log "pip is available."

REM ============================================================================
REM MISE A JOUR DES OUTILS PYTHON
REM ============================================================================

call :progress 30 "Updating pip, setuptools, wheel and packaging"

"!PYTHON_EXE!" -m pip install ^
    --upgrade ^
    --prefer-binary ^
    --disable-pip-version-check ^
    pip ^
    setuptools ^
    wheel ^
    packaging

if errorlevel 1 (
    set "FATAL_MESSAGE=Unable to update pip, setuptools, wheel or packaging."
    goto fatal
)

echo.
echo  [OK] Python installation tools are up to date
echo.

call :log "pip, setuptools, wheel and packaging updated."

REM ============================================================================
REM INSTALLATION DES DEPENDANCES
REM ============================================================================

call :progress 40 "Installing dashboard dependencies"

"!PYTHON_EXE!" -m pip install ^
    --upgrade ^
    --prefer-binary ^
    --disable-pip-version-check ^
    --progress-bar on ^
    --requirement "%REQUIREMENTS_FILE%"

if errorlevel 1 (
    set "FATAL_MESSAGE=The dashboard dependency installation failed."
    goto fatal
)

echo.
echo  [OK] All dashboard dependencies have been installed
echo.

call :log "Python dependencies installed."

REM ============================================================================
REM VALIDATION DES IMPORTS
REM ============================================================================

call :progress 72 "Checking the required Python modules"

"!PYTHON_EXE!" -c "import streamlit; import packaging; import pandas; import numpy; import plotly; import openpyxl; import requests; import pyxlsb; import xlrd; import dateutil; import urllib3; import pyarrow; import lxml; import bs4; import PIL; print('All required Python imports are available')"

if errorlevel 1 (
    set "FATAL_MESSAGE=One or more required Python modules could not be imported."
    goto fatal
)

echo.
echo  [OK] Required Python imports validated
echo.

call :log "Required Python imports validated."

REM ============================================================================
REM VALIDATION DES VERSIONS
REM ============================================================================

call :progress 78 "Checking installed dependency versions"

call :create_requirements_check_script

if not exist "%VERSION_CHECK_SCRIPT%" (
    set "FATAL_MESSAGE=Unable to create the dependency validation script."
    goto fatal
)

"!PYTHON_EXE!" "%VERSION_CHECK_SCRIPT%" "%REQUIREMENTS_FILE%"

set "VERSION_CHECK_RESULT=!ERRORLEVEL!"

if not "!VERSION_CHECK_RESULT!"=="0" (
    set "FATAL_MESSAGE=One or more installed dependencies do not satisfy requirements-dashboard.txt."
    goto fatal
)

echo.
echo  [OK] Dependency version requirements are satisfied
echo.

call :log "Dependency version requirements validated."

REM ============================================================================
REM VERIFICATION PIP CHECK
REM ============================================================================

call :progress 84 "Checking the Python environment"

"!PYTHON_EXE!" -m pip check

if errorlevel 1 (
    echo.
    echo  WARNING:
    echo  pip detected a dependency conflict.
    echo  The installation will continue.
    echo.

    call :log "WARNING: pip check reported dependency conflicts."
)
else (
    echo.
    echo  [OK] No dependency conflicts detected
    echo.

    call :log "pip check completed successfully."
)

REM ============================================================================
REM COPIE LOCALE DU SCRIPT POWERSHELL
REM ============================================================================

call :progress 88 "Preparing the shortcut installer locally"

if not exist "%SHORTCUT_SCRIPT_SOURCE%" (
    set "FATAL_MESSAGE=The shortcut script does not exist: %SHORTCUT_SCRIPT_SOURCE%"
    goto fatal
)

copy /Y "%SHORTCUT_SCRIPT_SOURCE%" "%SHORTCUT_SCRIPT_LOCAL%" >nul

if errorlevel 1 (
    set "FATAL_MESSAGE=Unable to copy the PowerShell shortcut script to the temporary folder."
    goto fatal
)

if not exist "%SHORTCUT_SCRIPT_LOCAL%" (
    set "FATAL_MESSAGE=The temporary PowerShell shortcut script was not created."
    goto fatal
)

call :log "Shortcut script copied locally: %SHORTCUT_SCRIPT_LOCAL%"

REM ============================================================================
REM VALIDATION SYNTAXE POWERSHELL
REM ============================================================================

call :progress 90 "Validating the PowerShell shortcut script"

powershell.exe ^
    -NoLogo ^
    -NoProfile ^
    -NonInteractive ^
    -ExecutionPolicy Bypass ^
    -Command ^
    "$tokens=$null; $errors=$null; [System.Management.Automation.Language.Parser]::ParseFile('%SHORTCUT_SCRIPT_LOCAL%',[ref]$tokens,[ref]$errors) > $null; if ($errors.Count -gt 0) { $errors | ForEach-Object { $_.Message }; exit 1 } else { exit 0 }" ^
    > "%PS_SYNTAX_OUTPUT_FILE%" 2>&1

set "PS_SYNTAX_RESULT=!ERRORLEVEL!"

if exist "%PS_SYNTAX_OUTPUT_FILE%" (
    type "%PS_SYNTAX_OUTPUT_FILE%"
    type "%PS_SYNTAX_OUTPUT_FILE%" >> "%LOG_FILE%"
)

if not "!PS_SYNTAX_RESULT!"=="0" (
    echo.
    echo  The PowerShell shortcut script contains a syntax error.
    echo  Please replace Install_Shortcut.ps1 with the corrected version.
    echo.

    set "FATAL_MESSAGE=Install_Shortcut.ps1 contains a PowerShell syntax error."
    goto fatal
)

call :log "PowerShell shortcut script syntax validated."

REM ============================================================================
REM CREATION DU RACCOURCI
REM ============================================================================

call :progress 92 "Creating the desktop shortcut"

echo.
echo  Creating shortcut...
echo.
echo  Shortcut script:
echo    %SHORTCUT_SCRIPT_SOURCE%
echo.
echo  Dashboard folder:
echo    %PROJECT_DIR%
echo.
echo  Launcher:
echo    %LAUNCHER_VBS%
echo.
echo  Python:
echo    !PYTHON_EXE!
echo.

powershell.exe ^
    -NoLogo ^
    -NoProfile ^
    -NonInteractive ^
    -ExecutionPolicy Bypass ^
    -File "%SHORTCUT_SCRIPT_LOCAL%" ^
    -DashboardFolder "%PROJECT_DIR%" ^
    -PythonExecutable "!PYTHON_EXE!" ^
    > "%SHORTCUT_OUTPUT_FILE%" 2>&1

set "SHORTCUT_RESULT=!ERRORLEVEL!"

if exist "%SHORTCUT_OUTPUT_FILE%" (
    type "%SHORTCUT_OUTPUT_FILE%"

    >>"%LOG_FILE%" echo.
    >>"%LOG_FILE%" echo ----- Shortcut installer output -----
    type "%SHORTCUT_OUTPUT_FILE%" >> "%LOG_FILE%"
    >>"%LOG_FILE%" echo ----- End shortcut installer output -----
)

if not "!SHORTCUT_RESULT!"=="0" (
    set "FATAL_MESSAGE=The Windows desktop shortcut could not be created."
    goto fatal
)

REM ============================================================================
REM VERIFICATION DU RACCOURCI
REM ============================================================================

call :progress 96 "Verifying the desktop shortcut"

powershell.exe ^
    -NoLogo ^
    -NoProfile ^
    -NonInteractive ^
    -ExecutionPolicy Bypass ^
    -Command ^
    "$desktop=[Environment]::GetFolderPath([Environment+SpecialFolder]::Desktop); $shortcut=Join-Path $desktop 'Alpha FI Dashboard.lnk'; if (Test-Path -LiteralPath $shortcut -PathType Leaf) { Write-Output $shortcut; exit 0 } else { Write-Error ('Shortcut not found: ' + $shortcut); exit 1 }" ^
    > "%SHORTCUT_OUTPUT_FILE%" 2>&1

set "SHORTCUT_RESULT=!ERRORLEVEL!"

if exist "%SHORTCUT_OUTPUT_FILE%" (
    type "%SHORTCUT_OUTPUT_FILE%"
    type "%SHORTCUT_OUTPUT_FILE%" >> "%LOG_FILE%"
)

if not "!SHORTCUT_RESULT!"=="0" (
    set "FATAL_MESSAGE=The shortcut installer finished, but the desktop shortcut could not be found."
    goto fatal
)

call :log "Desktop shortcut created and verified."

REM ============================================================================
REM FIN
REM ============================================================================

call :progress 100 "Installation completed successfully"

call :log "Installation completed successfully."

call :cleanup_temp_files

echo.
echo  ============================================================
echo   Installation completed successfully
echo  ============================================================
echo.
echo  Dashboard drive:
echo    %PROJECT_DRIVE%
echo.
echo  Dashboard directory:
echo    %PROJECT_DIR%
echo.
echo  Python executable:
echo    !PYTHON_EXE!
echo.
echo  Shortcut:
echo    %USERPROFILE%\Desktop\Alpha FI Dashboard.lnk
echo.
echo  Installation log:
echo    %LOG_FILE%
echo.
echo  The Alpha FI Dashboard shortcut has been created successfully.
echo.

pause
endlocal
exit /b 0

REM ============================================================================
REM SOUS-ROUTINE : TESTER UN DOSSIER DASHBOARD
REM ============================================================================

:try_project_path

set "CANDIDATE_PROJECT_DIR=%~1"

if not defined CANDIDATE_PROJECT_DIR (
    exit /b 1
)

pushd "%CANDIDATE_PROJECT_DIR%" >nul 2>&1

if errorlevel 1 (
    exit /b 1
)

if not exist "Dashboard.py" (
    popd
    exit /b 1
)

for %%I in (".") do (
    set "PROJECT_DIR=%%~fI"
)

popd
exit /b 0

REM ============================================================================
REM SOUS-ROUTINE : TROUVER INSTALL_SHORTCUT.PS1
REM ============================================================================

:find_shortcut_script

set "SHORTCUT_SCRIPT_SOURCE="

REM Priorité au dossier Install du BAT.
if exist "%INSTALL_DIR%\Install_Shortcut.ps1" (
    set "SHORTCUT_SCRIPT_SOURCE=%INSTALL_DIR%\Install_Shortcut.ps1"
    exit /b 0
)

REM Ensuite le dossier dashboard sélectionné.
if exist "%PROJECT_DIR%\Install_Shortcut.ps1" (
    set "SHORTCUT_SCRIPT_SOURCE=%PROJECT_DIR%\Install_Shortcut.ps1"
    exit /b 0
)

REM Puis P:.
if exist "%PRIMARY_PROJECT_DIR%\Install\Install_Shortcut.ps1" (
    set "SHORTCUT_SCRIPT_SOURCE=%PRIMARY_PROJECT_DIR%\Install\Install_Shortcut.ps1"
    exit /b 0
)

if exist "%PRIMARY_PROJECT_DIR%\Install_Shortcut.ps1" (
    set "SHORTCUT_SCRIPT_SOURCE=%PRIMARY_PROJECT_DIR%\Install_Shortcut.ps1"
    exit /b 0
)

REM Enfin L:.
if exist "%FALLBACK_PROJECT_DIR%\Install\Install_Shortcut.ps1" (
    set "SHORTCUT_SCRIPT_SOURCE=%FALLBACK_PROJECT_DIR%\Install\Install_Shortcut.ps1"
    exit /b 0
)

if exist "%FALLBACK_PROJECT_DIR%\Install_Shortcut.ps1" (
    set "SHORTCUT_SCRIPT_SOURCE=%FALLBACK_PROJECT_DIR%\Install_Shortcut.ps1"
    exit /b 0
)

exit /b 1

REM ============================================================================
REM SOUS-ROUTINE : TESTER PYTHON
REM ============================================================================

:try_python

set "CANDIDATE_PYTHON=%~1"

if not defined CANDIDATE_PYTHON (
    exit /b 1
)

if not exist "%CANDIDATE_PYTHON%" (
    exit /b 1
)

"%CANDIDATE_PYTHON%" -c "import platform,sys; print(str(sys.version_info.major)+';'+str(sys.version_info.minor)+';'+str(sys.version_info.micro)+';'+platform.python_version()+';'+platform.architecture()[0]+';'+sys.executable)" > "%PYTHON_PROBE_FILE%" 2>nul

if errorlevel 1 (
    call :log "Rejected Python candidate: %CANDIDATE_PYTHON%"
    exit /b 1
)

set "CANDIDATE_VERSION="
set "CANDIDATE_MAJOR="
set "CANDIDATE_MINOR="
set "CANDIDATE_MICRO="
set "CANDIDATE_ARCH="
set "CANDIDATE_EXE="

for /f "usebackq tokens=1-6 delims=;" %%A in ("%PYTHON_PROBE_FILE%") do (
    set "CANDIDATE_MAJOR=%%A"
    set "CANDIDATE_MINOR=%%B"
    set "CANDIDATE_MICRO=%%C"
    set "CANDIDATE_VERSION=%%D"
    set "CANDIDATE_ARCH=%%E"
    set "CANDIDATE_EXE=%%F"
)

if not defined CANDIDATE_MAJOR (
    call :log "Unable to read Python version from candidate: %CANDIDATE_PYTHON%"
    exit /b 1
)

set /a CANDIDATE_MAJOR_NUMBER=!CANDIDATE_MAJOR!
set /a CANDIDATE_MINOR_NUMBER=!CANDIDATE_MINOR!
set /a CANDIDATE_MICRO_NUMBER=!CANDIDATE_MICRO!

if !CANDIDATE_MAJOR_NUMBER! LSS 3 (
    call :log "Rejected Python version below 3: !CANDIDATE_VERSION!"
    exit /b 1
)

if not defined PYTHON_EXE (
    call :select_python_candidate
    exit /b 0
)

set /a CURRENT_MAJOR_NUMBER=!PYTHON_MAJOR!
set /a CURRENT_MINOR_NUMBER=!PYTHON_MINOR!
set /a CURRENT_MICRO_NUMBER=!PYTHON_MICRO!

if !CANDIDATE_MAJOR_NUMBER! GTR !CURRENT_MAJOR_NUMBER! (
    call :select_python_candidate
    exit /b 0
)

if !CANDIDATE_MAJOR_NUMBER! LSS !CURRENT_MAJOR_NUMBER! (
    exit /b 0
)

if !CANDIDATE_MINOR_NUMBER! GTR !CURRENT_MINOR_NUMBER! (
    call :select_python_candidate
    exit /b 0
)

if !CANDIDATE_MINOR_NUMBER! LSS !CURRENT_MINOR_NUMBER! (
    exit /b 0
)

if !CANDIDATE_MICRO_NUMBER! GTR !CURRENT_MICRO_NUMBER! (
    call :select_python_candidate
)

exit /b 0

REM ============================================================================
REM SOUS-ROUTINE : SELECTIONNER PYTHON
REM ============================================================================

:select_python_candidate

set "PYTHON_EXE=!CANDIDATE_EXE!"
set "PYTHON_VERSION=!CANDIDATE_VERSION!"
set "PYTHON_MAJOR=!CANDIDATE_MAJOR!"
set "PYTHON_MINOR=!CANDIDATE_MINOR!"
set "PYTHON_MICRO=!CANDIDATE_MICRO!"
set "PYTHON_ARCHITECTURE=!CANDIDATE_ARCH!"

call :log "Accepted Python candidate: !PYTHON_EXE! - !PYTHON_VERSION! - !PYTHON_ARCHITECTURE!"

exit /b 0

REM ============================================================================
REM SOUS-ROUTINE : SCRIPT DE VALIDATION DES DEPENDANCES
REM ============================================================================

:create_requirements_check_script

> "%VERSION_CHECK_SCRIPT%" echo from importlib.metadata import PackageNotFoundError, version
>>"%VERSION_CHECK_SCRIPT%" echo from pathlib import Path
>>"%VERSION_CHECK_SCRIPT%" echo import sys
>>"%VERSION_CHECK_SCRIPT%" echo from packaging.requirements import Requirement
>>"%VERSION_CHECK_SCRIPT%" echo from packaging.version import InvalidVersion, Version
>>"%VERSION_CHECK_SCRIPT%" echo.
>>"%VERSION_CHECK_SCRIPT%" echo requirements_path = Path(sys.argv[1])
>>"%VERSION_CHECK_SCRIPT%" echo errors = []
>>"%VERSION_CHECK_SCRIPT%" echo.
>>"%VERSION_CHECK_SCRIPT%" echo for raw_line in requirements_path.read_text(encoding="utf-8").splitlines():
>>"%VERSION_CHECK_SCRIPT%" echo     line = raw_line.strip()
>>"%VERSION_CHECK_SCRIPT%" echo     if not line or line.startswith("#"):
>>"%VERSION_CHECK_SCRIPT%" echo         continue
>>"%VERSION_CHECK_SCRIPT%" echo     try:
>>"%VERSION_CHECK_SCRIPT%" echo         requirement = Requirement(line)
>>"%VERSION_CHECK_SCRIPT%" echo     except Exception as exc:
>>"%VERSION_CHECK_SCRIPT%" echo         errors.append(f"Invalid requirement: {line} - {exc}")
>>"%VERSION_CHECK_SCRIPT%" echo         continue
>>"%VERSION_CHECK_SCRIPT%" echo     try:
>>"%VERSION_CHECK_SCRIPT%" echo         installed_version = version(requirement.name)
>>"%VERSION_CHECK_SCRIPT%" echo     except PackageNotFoundError:
>>"%VERSION_CHECK_SCRIPT%" echo         errors.append(f"{requirement.name}: not installed")
>>"%VERSION_CHECK_SCRIPT%" echo         continue
>>"%VERSION_CHECK_SCRIPT%" echo     try:
>>"%VERSION_CHECK_SCRIPT%" echo         valid = requirement.specifier.contains(Version(installed_version), prereleases=True)
>>"%VERSION_CHECK_SCRIPT%" echo     except InvalidVersion:
>>"%VERSION_CHECK_SCRIPT%" echo         valid = False
>>"%VERSION_CHECK_SCRIPT%" echo     if not valid:
>>"%VERSION_CHECK_SCRIPT%" echo         errors.append(f"{requirement.name}: {installed_version} installed, {requirement.specifier} required")
>>"%VERSION_CHECK_SCRIPT%" echo.
>>"%VERSION_CHECK_SCRIPT%" echo if errors:
>>"%VERSION_CHECK_SCRIPT%" echo     print("Invalid dependencies:")
>>"%VERSION_CHECK_SCRIPT%" echo     for error in errors:
>>"%VERSION_CHECK_SCRIPT%" echo         print(" - " + error)
>>"%VERSION_CHECK_SCRIPT%" echo     raise SystemExit(1)
>>"%VERSION_CHECK_SCRIPT%" echo.
>>"%VERSION_CHECK_SCRIPT%" echo print("All dependency version requirements are satisfied.")

exit /b 0

REM ============================================================================
REM SOUS-ROUTINE : BARRE DE PROGRESSION
REM ============================================================================

:progress

set "PROGRESS_VALUE=%~1"
set "PROGRESS_TEXT=%~2"

set /a PROGRESS_FILLED=PROGRESS_VALUE*40/100
set "PROGRESS_BAR="

for /L %%G in (1,1,40) do (
    if %%G LEQ !PROGRESS_FILLED! (
        set "PROGRESS_BAR=!PROGRESS_BAR!#"
    ) else (
        set "PROGRESS_BAR=!PROGRESS_BAR!-"
    )
)

echo.
echo  [!PROGRESS_BAR!] !PROGRESS_VALUE!%%
echo  !PROGRESS_TEXT!
echo.

exit /b 0

REM ============================================================================
REM SOUS-ROUTINE : LOG
REM ============================================================================

:log

if not exist "%LOG_DIR%" (
    mkdir "%LOG_DIR%" >nul 2>&1
)

>>"%LOG_FILE%" echo [%date% %time%] %~1

exit /b 0

REM ============================================================================
REM SOUS-ROUTINE : NETTOYAGE
REM ============================================================================

:cleanup_temp_files

if exist "%PYTHON_PROBE_FILE%" (
    del "%PYTHON_PROBE_FILE%" >nul 2>&1
)

if exist "%PYTHON_CANDIDATE_FILE%" (
    del "%PYTHON_CANDIDATE_FILE%" >nul 2>&1
)

if exist "%VERSION_CHECK_SCRIPT%" (
    del "%VERSION_CHECK_SCRIPT%" >nul 2>&1
)

if exist "%SHORTCUT_SCRIPT_LOCAL%" (
    del "%SHORTCUT_SCRIPT_LOCAL%" >nul 2>&1
)

if exist "%SHORTCUT_OUTPUT_FILE%" (
    del "%SHORTCUT_OUTPUT_FILE%" >nul 2>&1
)

if exist "%PS_SYNTAX_OUTPUT_FILE%" (
    del "%PS_SYNTAX_OUTPUT_FILE%" >nul 2>&1
)

exit /b 0

REM ============================================================================
REM ERREUR FATALE
REM ============================================================================

:fatal

if not defined FATAL_MESSAGE (
    set "FATAL_MESSAGE=An unknown installation error occurred."
)

echo.
echo  ============================================================
echo   INSTALLATION ERROR
echo  ============================================================
echo.
echo  !FATAL_MESSAGE!
echo.
echo  Installer directory:
echo    %INSTALL_DIR%
echo.
echo  Dashboard locations checked:
echo    %LOCAL_PROJECT_DIR%
echo    %PRIMARY_PROJECT_DIR%
echo    %FALLBACK_PROJECT_DIR%
echo.
echo  Shortcut script selected:
if defined SHORTCUT_SCRIPT_SOURCE (
    echo    %SHORTCUT_SCRIPT_SOURCE%
) else (
    echo    Not found
)
echo.
echo  Installation log:
echo    %LOG_FILE%
echo.

call :log "ERROR: !FATAL_MESSAGE!"

call :cleanup_temp_files

pause
endlocal
exit /b 1
