from __future__ import annotations

import sys
from pathlib import Path


def app_dir() -> Path:
    """Папка с exe (в собранном виде) или корень проекта. Здесь лежат config.json и data."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def resource(name: str) -> Path:
    """Файл, упакованный внутрь exe (иконка и т.п.)."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1]))
    return base / name


LOGO_HINT = (
    "Положите сюда файл логотипа (PNG, JPG или ICO) и перезапустите программу.\n"
    "Лучше всего квадратный PNG на прозрачном фоне, от 256x256.\n"
    "Drop your logo here (PNG, JPG or ICO) and restart the program.\n"
    "\u628a\u516c\u53f8\u6807\u5fd7\u653e\u5728\u8fd9\u91cc (PNG, JPG, ICO)\uff0c\u7136\u540e\u91cd\u542f\u7a0b\u5e8f\u3002\n"
)


def logo_dir() -> Path:
    """Папка logo рядом с exe. Создаётся при первом запуске, внутри подсказка."""
    d = app_dir() / "logo"
    try:
        d.mkdir(exist_ok=True)
        hint = d / "ПРОЧТИ.txt"
        if not hint.exists():
            hint.write_text(LOGO_HINT, encoding="utf-8-sig")
    except OSError:
        pass
    return d


def find_logo() -> Path | None:
    d = logo_dir()
    try:
        for ext in (".png", ".jpg", ".jpeg", ".ico", ".bmp"):
            for f in sorted(d.iterdir()):
                if f.suffix.lower() == ext:
                    return f
    except OSError:
        pass
    return None
