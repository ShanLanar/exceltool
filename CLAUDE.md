# exceltool

Tkinter-GUI (Dark Theme) mit 5 Werkzeugen: CSV/XLS/XLSX → Excel, Blattschutz
entfernen, OpenTrans/ORDERS05/EDIFACT-Parser, CSV-Splitter, XML → CSV.

An den Hausstil der ABE-Tool-Familie (vgl. `bmecat-tool`) angeglichen: Dark
Theme, Logging in Tagesdatei, Einzelinstanz-Lock, `install.bat`/`start.bat`
ohne venv (System-Python + `requirements.txt`). Das Task-/Pipeline-Modell
(`TASKS`-Registry, FTP-Client) der ABE-Familie passt NICHT auf exceltool
(interaktives Werkzeug-Tool, kein Batch-Downloader) und wurde bewusst nicht
übernommen.

## Module

- `core.py` – GUI-freie Geschäftslogik (Parser OpenTrans/ORDERS05/EDIFACT/
  PARAMETER-XML, CSV/XLS/XLSX-Konverter, CSV-Splitter, Blattschutz-Entfernung).
  Keine tkinter-Abhängigkeit, direkt importier-/testbar.
- `design.py` – Theme-Tokens (`THEMES["Classic"]`: GitHub-Dark-Farben, Fonts)
  + Farb-Helfer (`lighten`, `darken`, `add_hover`). Reine Logik bis auf
  `add_hover` (tkinter-Bindings).
- `run_lock.py` – Einzelinstanz-Schutz via Lock-Datei (PID + Stale-Lock-
  Erkennung). Keine tkinter-Abhängigkeit.
- `config.py` – zentrale Konstanten: `APP_NAME`, `VERSION`, `DEFAULT_THEME`,
  `BASE_DIR` (auto, `frozen`-aware für einen künftigen PyInstaller-Build),
  `LOG_DIR`, `LOCK_FILE`.
- `exceltool.py` – GUI (tkinter) + Threading; importiert die Logik aus den
  obigen Modulen und verdrahtet sie mit der Oberfläche.

## Starten
```
pip install -e ".[dev]"               # pandas, openpyxl, xlrd, pytest
python exceltool.py                   # tkinter nötig (Linux: python3-tk)
```
Für Endanwender unter Windows: `install.bat` (einmalig) + `start.bat`
(täglich) — kein venv, System-Python + `requirements.txt`. Optional
`create_shortcut.bat` für eine Desktop-Verknüpfung auf `start.bat`
(absoluter Pfad, daher pro Rechner einmal ausführen – siehe README).

## Tests
```
pytest                                # bzw. python test_*.py einzeln
```
`test_core.py`, `test_design.py`, `test_run_lock.py` testen reine Logik
(brauchen kein tkinter). `test_exceltool.py` prüft die GUI-/Threading-Schicht;
`tkinter` wird dort gestubbt, falls nicht vorhanden. Der GUI-Aufbau steckt in
`main()`/`_main_gui()` und läuft beim Import nicht an.

## Code-Struktur (Konventionen)
- Neue **GUI-freie** Logik nach `core.py` (headless testbar); GUI-Code/Threading
  nach `exceltool.py`.
- Theme-Farben/Fonts nur aus `design.THEMES`/`design.FONT_*` beziehen, nicht
  hartcodieren — klassische tk-Widgets (Listbox/Text) brauchen manuelle
  Farbzuweisung (`_tk_listbox`/`_tk_text` in `exceltool.py`), da `ttk.Style`
  sie nicht erfasst.
- GUI-Aufbau ausschließlich in `main()`/`_main_gui()`; Module bleiben
  import-/testbar.
- Schwere Tasks laufen in Daemon-Threads; UI-Updates **nur** über `_post_ui(...)`
  (Queue + `_pump_ui_queue`), da Tkinter nicht thread-safe ist.
- Blattschutz-Entfernung bearbeitet OOXML-XML rein textuell (kein ElementTree-
  Reparse → kein Namespace-Mangling).
- Logging: `logging.getLogger(__name__)` pro Modul; `exceltool._setup_logging()`
  richtet Konsole + Tagesdatei (`logs/Log_YYYYMMDD.txt`) ein.
- `main()` nimmt den Einzelinstanz-Lock (`run_lock.RunLock`) und reicht erst
  bei Erfolg an `_main_gui()` weiter.

## Git-Workflow (Wunsch des Owners)
**Zum Abschluss jeder Aufgabe** den Arbeits-Branch per Fast-Forward nach `main`
mergen und `main` pushen, damit ein einfaches `git pull` auf `main` genügt:
```
git switch main
git merge --ff-only <arbeitsbranch>
git push origin main
```
(Stehende Freigabe des Owners, nach `main` zu mergen.)
