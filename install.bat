@echo off
setlocal enabledelayedexpansion

:: ============================================================
::  exceltool - Einrichtung und Abhaengigkeiten
::  Einmalig (oder nach Updates) ausfuehren.
:: ============================================================

echo.
echo  ****************************************************
echo  *   exceltool - Einrichtung                        *
echo  ****************************************************
echo.

:: ── 1. Python suchen ─────────────────────────────────────────
echo [1/4] Suche Python...

set PYTHON=
for %%C in (python py) do (
    if "!PYTHON!"=="" (
        %%C --version >nul 2>&1
        if !errorlevel! == 0 set PYTHON=%%C
    )
)

if "!PYTHON!"=="" (
    for %%P in (
        "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
        "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
        "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
        "%LOCALAPPDATA%\Programs\Python\Python310\python.exe"
        "C:\Python313\python.exe"
        "C:\Python312\python.exe"
        "C:\Python311\python.exe"
        "C:\Python310\python.exe"
    ) do (
        if "!PYTHON!"=="" if exist %%P set PYTHON=%%P
    )
)

if "!PYTHON!"=="" (
    echo.
    echo  FEHLER: Python nicht gefunden.
    echo.
    echo  Bitte Python 3.10 oder neuer installieren:
    echo    https://www.python.org/downloads/
    echo.
    echo  Beim Installieren unbedingt anhaeken:
    echo    [x] Add python.exe to PATH
    echo.
    pause
    exit /b 1
)

echo  Python gefunden: !PYTHON!
!PYTHON! --version

!PYTHON! -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if errorlevel 1 (
    echo.
    echo  FEHLER: Python 3.10 oder neuer erforderlich.
    !PYTHON! --version
    pause
    exit /b 1
)
echo  Version OK.
echo.

:: ── 2. pip aktualisieren ──────────────────────────────────────
echo [2/4] Aktualisiere pip...
!PYTHON! -m ensurepip --upgrade >nul 2>&1
!PYTHON! -m pip install --upgrade pip --quiet
echo  pip OK.
echo.

:: ── 3. Abhaengigkeiten installieren ───────────────────────────
echo [3/4] Installiere Abhaengigkeiten aus requirements.txt...
!PYTHON! -m pip install -r "%~dp0requirements.txt" --quiet
if errorlevel 1 (
    echo.
    echo  FEHLER: Abhaengigkeiten konnten nicht installiert werden.
    echo  Bitte Internetverbindung pruefen und install.bat erneut ausfuehren.
    pause
    exit /b 1
)
echo  Abhaengigkeiten OK.
echo.

:: ── 4. Installation pruefen ────────────────────────────────────
echo [4/4] Pruefe Installation...
!PYTHON! -c "import pandas, openpyxl, xlrd, tkinter; print('  Alle Pflicht-Pakete geladen.')"
if errorlevel 1 (
    echo.
    echo  FEHLER bei der Pruefung!
    echo  Unter Linux ggf. nachinstallieren:  sudo apt-get install python3-tk
    pause
    exit /b 1
)

echo.
echo  ****************************************************
echo  *   Installation abgeschlossen!                    *
echo  ****************************************************
echo.
echo  Naechster Schritt:  start.bat
echo.

pause
