# config.py – Zentrale Konstanten für exceltool
#
# Pfade und App-Metadaten an einer Stelle, statt verstreut über das GUI-Modul.
# Kein GUI, kein State außer reinen Konstanten -> ohne tkinter importierbar.

import os
import sys

APP_NAME = "Excel-Toolbox"
VERSION = "1.1.0"

DEFAULT_THEME = "Classic"

# ── Basispfad ──────────────────────────────────────────────────────────────
# Automatisch: Verzeichnis der Exe (falls künftig mit PyInstaller gebaut) oder
# von config.py (Skript-Modus). Kein manuelles Anpassen nötig.
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

LOG_DIR = os.path.join(BASE_DIR, "logs")
LOCK_FILE = os.path.join(BASE_DIR, "exceltool.lock")
