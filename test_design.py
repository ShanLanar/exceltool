"""
pytest-Tests für design.py (Theme-Tokens + Farb-Helfer). Reine Logik.

Lauf:  pytest test_design.py   (oder:  python test_design.py)
"""

from design import THEMES, darken, lighten


def check(cond, msg):
    if cond:
        print(f"  ok   - {msg}")
    else:
        print(f"  FAIL - {msg}")
        raise AssertionError(msg)


def test_themes_complete():
    print("test_themes_complete")
    required_keys = {
        "BG", "BG2", "BG3", "ACCENT", "ACCENT_H", "GREEN", "RED", "YELLOW",
        "ORANGE", "FG", "FG_DIM", "BORDER", "LOG_BG", "LOG_FG",
    }
    check("Classic" in THEMES, "Default-Theme 'Classic' vorhanden")
    for name, tokens in THEMES.items():
        missing = required_keys - tokens.keys()
        check(not missing, f"Theme {name!r} hat alle Pflicht-Keys (fehlend: {missing})")
        for key, val in tokens.items():
            check(isinstance(val, str) and val.startswith("#") and len(val) == 7,
                  f"{name}.{key} ist gültiger Hex-Farbwert -> {val!r}")


def test_lighten_darken():
    print("test_lighten_darken")
    check(lighten("#000000", 20) == "#141414", f"lighten schwarz -> {lighten('#000000', 20)!r}")
    check(darken("#ffffff", 20) == "#ebebeb", f"darken weiß -> {darken('#ffffff', 20)!r}")
    check(lighten("#ffffff", 50) == "#ffffff", "lighten clamp bei 255")
    check(darken("#000000", 50) == "#000000", "darken clamp bei 0")


def main():
    for t in (test_themes_complete, test_lighten_darken):
        t()
    print("\n" + ("=" * 50))
    print("ALLE TESTS BESTANDEN")


if __name__ == "__main__":
    main()
