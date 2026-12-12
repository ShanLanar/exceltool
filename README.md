# exceltool

Schlanke **Tkinter-GUI-Toolbox** (Dark Theme) mit fünf Werkzeugen rund um
Tabellen- und B2B-Datenformate.

## Zweck

| Tab | Funktion |
|-----|----------|
| 📂 **CSV/XLS/XLSX → Excel** | Mehrere Dateien zusammenführen – jede Datei/jedes Blatt wird ein eigener Reiter |
| 🔓 **Blattschutz entfernen** | Sheet-/Arbeitsmappenschutz aus `.xlsx`/`.xls` entfernen (Stapellauf) |
| 📄 **OpenTrans / ORDERS05 / EDIFACT** | Bestell-Dokumente parsen und einheitlich nach Excel exportieren (Header + Positionen) |
| ✂ **CSV-Splitter** | Große CSVs in gleich große Blöcke teilen (jeweils mit Kopfzeile) |
| 🔄 **XML → CSV** | `<PARAMETER DISPLAYNAME="…">`-Fragmente als CSV exportieren |

## Installation & Start (Windows)

Doppelklick genügt, kein venv/CLI nötig:

| Datei | Zweck |
|-------|-------|
| `install.bat` | einmalig: findet Python, installiert Abhängigkeiten aus `requirements.txt`, prüft die Installation |
| `start.bat` | täglicher Start (kein Install) |
| `update.bat` | `git pull` |
| `update-and-run.bat` | `git pull` und anschließend `start.bat` |
| `create_shortcut.bat` | legt eine Desktop-Verknüpfung auf `start.bat` an (per Doppelklick startbar, an Taskleiste anheftbar) |

### Verknüpfung erstellen & teilen

`create_shortcut.bat` einmal ausführen → erzeugt `%USERPROFILE%\Desktop\exceltool.lnk`.
Diese Verknüpfung zeigt auf den **absoluten Pfad** des geklonten Repos auf diesem
Rechner und funktioniert daher nur dort. Um exceltool mit Kolleg:innen zu teilen:

- **Eigener Rechner, jeder hat das Repo geklont:** Repo-Link weitergeben, dort
  `install.bat` dann `create_shortcut.bat` ausführen lassen – jede Verknüpfung
  zeigt automatisch auf die jeweils lokale Kopie.
- **Gemeinsames Netzlaufwerk** mit identischem Pfad für alle: Repo dorthin
  klonen, `create_shortcut.bat` einmal ausführen, die entstandene `.lnk` an
  Kolleg:innen verteilen oder ins gemeinsame Startmenü legen.

## Installation & Start (Linux/macOS/manuell)

```bash
pip install -r requirements.txt       # pandas, openpyxl, xlrd
python exceltool.py                   # tkinter nötig (Linux: python3-tk)
```

## Eigenschaften

- **Dark Theme** (Design-Tokens in `design.py`), konsistent mit der übrigen Tool-Familie.
- **Nicht-blockierendes UI:** Schwere Aufgaben laufen in Hintergrund-Threads;
  UI-Updates werden thread-sicher über eine Queue in den Main-Thread zurückgereicht.
- **Einzelinstanz-Schutz** (`run_lock.py`): verhindert zwei gleichzeitig laufende Instanzen.
- **Tägliche Log-Datei** unter `logs/Log_YYYYMMDD.txt` zusätzlich zur Konsolenausgabe.
- **Namespace-sicheres Entschützen:** Blattschutz wird rein textuell aus der
  OOXML-Struktur entfernt – kein XML-Neuaufbau, dadurch keine beschädigten Dateien.
- **Robuste Eingaben:** Encoding-Fallback (`utf-8-sig` → `utf-8` → `iso-8859-1`
  → `cp1252`), automatische Trennzeichen-Erkennung.
- **Sicherer Export:** Formel-/CSV-Injection wird beim Excel-Export entschärft.

## Entwicklung

```bash
pip install -e ".[dev]"     # editable install + pytest (für Mitwirkende)
pytest                      # bzw. python test_core.py / test_exceltool.py / ...
```

Die Tests laufen **headless**: `tkinter` wird nur gestubbt, wenn nicht vorhanden,
und der GUI-Aufbau steckt komplett in `main()`/`_main_gui()` (läuft beim Import
nicht an). Reine Logik (Parser, Konverter, Splitter, Blattschutz, Theme-Tokens,
Einzelinstanz-Lock) ist damit ohne Display testbar. CI prüft per `py_compile`
die Syntax bei jedem Push/PR.

## Modulstruktur

- `core.py` – GUI-freie Geschäftslogik (Parser, Konverter, Splitter, Blattschutz)
- `design.py` – Theme-Tokens (Farben, Fonts) + Farb-Helfer
- `run_lock.py` – Einzelinstanz-Schutz via Lock-Datei
- `config.py` – zentrale Konstanten (Pfade, Version, Default-Theme)
- `exceltool.py` – GUI (tkinter) + Threading; verdrahtet die obigen Module
