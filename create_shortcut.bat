@echo off
:: create_shortcut.bat - legt eine Desktop-Verknuepfung fuer exceltool an.
::
:: Die Verknuepfung zeigt auf start.bat in diesem Ordner (absoluter Pfad).
:: Zum Teilen mit Kolleg:innen: diese .bat-Datei nach dem Klonen des Repos
:: auf dem jeweiligen Rechner einmal ausfuehren - jede Verknuepfung zeigt
:: dann auf die lokale Kopie. Eine bereits erzeugte .lnk-Datei selbst weiter-
:: zugeben funktioniert nur, wenn der Zielrechner exceltool im exakt
:: gleichen Pfad liegen hat.

setlocal enableextensions
cd /d "%~dp0"

set "TARGET=%~dp0start.bat"
set "SHORTCUT=%USERPROFILE%\Desktop\exceltool.lnk"

echo [exceltool] Erstelle Desktop-Verknuepfung ...

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
    "$s = (New-Object -ComObject WScript.Shell).CreateShortcut('%SHORTCUT%');" ^
    "$s.TargetPath = '%TARGET%';" ^
    "$s.WorkingDirectory = '%~dp0';" ^
    "$s.IconLocation = '%SystemRoot%\System32\shell32.dll,43';" ^
    "$s.Description = 'exceltool starten';" ^
    "$s.Save()"

if errorlevel 1 (
    echo [exceltool] FEHLER: Verknuepfung konnte nicht erstellt werden.
    pause
    exit /b 1
)

echo [exceltool] Verknuepfung erstellt: %SHORTCUT%
echo [exceltool] Kann von dort aus per Doppelklick gestartet, an die
echo [exceltool] Taskleiste angeheftet oder an andere Stellen kopiert werden.
pause
