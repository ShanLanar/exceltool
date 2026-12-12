# design.py – Design-Tokens für exceltool (Dark Theme im Stil der Tool-Familie)
#
# Zentrale Farben/Fonts + kleine Helfer. Reine Daten/Funktionen, bis auf
# add_hover() ohne tkinter-Abhängigkeit -> headless testbar.

FONT_MAIN = ("Segoe UI", 10)
FONT_MONO = ("Consolas", 9)
FONT_HEAD = ("Segoe UI Semibold", 11)

THEMES = {
    # GitHub-Dark-artiges Schema, konsistent mit den übrigen Tools der Familie.
    "Classic": {
        "BG":        "#0d1117",   # Haupt-Hintergrund
        "BG2":       "#161b22",   # Panels, Header/Footer, Notebook-Tabs
        "BG3":       "#1c2128",   # Eingabefelder, Listen
        "ACCENT":    "#7c6af7",   # Buttons, Überschriften
        "ACCENT_H":  "#9580ff",   # Hover
        "GREEN":     "#3fb950",   # Erfolg
        "RED":       "#f85149",   # Fehler
        "YELLOW":    "#d29922",   # Warnung
        "ORANGE":    "#db6d28",   # Info im Log
        "FG":        "#e6edf3",   # Standardtext
        "FG_DIM":    "#7d8590",   # Beschreibungen, Labels, Zeitstempel
        "BORDER":    "#30363d",
        "LOG_BG":    "#010409",
        "LOG_FG":    "#e6edf3",
    },
}


def lighten(hex_color: str, amount: int = 20) -> str:
    """Hellt eine Hex-Farbe um amount (0-255) auf."""
    r = min(255, int(hex_color[1:3], 16) + amount)
    g = min(255, int(hex_color[3:5], 16) + amount)
    b = min(255, int(hex_color[5:7], 16) + amount)
    return f"#{r:02x}{g:02x}{b:02x}"


def darken(hex_color: str, amount: int = 20) -> str:
    """Dunkelt eine Hex-Farbe um amount ab."""
    r = max(0, int(hex_color[1:3], 16) - amount)
    g = max(0, int(hex_color[3:5], 16) - amount)
    b = max(0, int(hex_color[5:7], 16) - amount)
    return f"#{r:02x}{g:02x}{b:02x}"


def add_hover(widget, normal_bg: str, hover_bg: str,
              normal_fg: str | None = None, hover_fg: str | None = None) -> None:
    """Fügt einem tk-Widget (z. B. tk.Listbox) einen Hover-Effekt hinzu."""
    def on_enter(_):
        widget.config(bg=hover_bg)
        if hover_fg:
            widget.config(fg=hover_fg)

    def on_leave(_):
        widget.config(bg=normal_bg)
        if normal_fg:
            widget.config(fg=normal_fg)

    widget.bind("<Enter>", on_enter)
    widget.bind("<Leave>", on_leave)
