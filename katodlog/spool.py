"""Разбор задания печати (файл очереди Windows .SPL): ищем ZPL этикетки и поля в нём."""
from __future__ import annotations

import re

DATE_RE = re.compile(r"20\d\d-\d\d-\d\d \d\d:\d\d:\d\d")
BATCH_RE = re.compile(r"\d{6,10}-\d{1,3}-\d{1,3}")


def _texts(data: bytes) -> list[tuple[str, str]]:
    out = [("ascii/gbk", data.decode("gbk", errors="replace"))]
    try:
        out.append(("utf-16", data.decode("utf-16-le", errors="ignore")))
    except Exception:
        pass
    return out


def analyze_spool(data: bytes) -> list[str]:
    """Строки отчёта о том, что внутри задания печати."""
    L = [f"Размер: {len(data)} байт, начало: {data[:48].hex(' ')}"]
    kinds = []
    if data[40:44] == b" EMF":
        kinds.append("EMF (графика через драйвер, ZPL внутри нет)")
    if b"@PJL" in data:
        kinds.append("PJL")
    if b"\x1b%" in data or b"\x1bE" in data:
        kinds.append("похоже на PCL")
    if b"^XA" in data or "^XA".encode("utf-16-le") in data:
        kinds.append("ZPL (^XA найден)")
    L.append("Тип: " + (", ".join(kinds) if kinds else "не распознан"))
    for name, text in _texts(data):
        zpl = re.findall(r"\^XA.*?\^XZ", text, flags=re.S)
        for i, z in enumerate(zpl[:3], 1):
            L.append(f"--- ZPL #{i} ({name}), {len(z)} симв. ---")
            L.append(z[:3000])
        dates = DATE_RE.findall(text)
        if dates:
            L.append(f"Даты-время в задании ({name}): {sorted(set(dates))[:5]}")
        batches = BATCH_RE.findall(text)
        if batches:
            L.append(f"Похоже на партия-пачка-листы ({name}): {sorted(set(batches))[:5]}")
        for kw in ("admin",):
            if kw in text:
                L.append(f"Найдено «{kw}» ({name})")
    return L
