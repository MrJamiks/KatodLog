"""Сбор отчёта в txt, чтобы принести его обратно на разбор."""
from __future__ import annotations

import platform
import sys
from dataclasses import asdict
from datetime import datetime
from pathlib import Path

from . import __version__
from .config import Config
from .journal import Journal
from .selfcheck import Check


def build_report(cfg: Config, journal: Journal, checks: list[Check], log_path: Path | None) -> Path:
    L: list[str] = []
    add = L.append
    add(f"КатодЛог {__version__} (автозапись в Excel)")
    add(f"Время: {datetime.now():%Y-%m-%d %H:%M:%S}")
    add(f"Python {platform.python_version()} · {platform.platform()} · frozen={getattr(sys, 'frozen', False)}")
    add("")
    add("== Самопроверка ==")
    for c in checks:
        add(f"[{c.state.upper():4}] {c.title}: {c.text}")
    add("")
    add("== Настройки ==")
    d = asdict(cfg)
    d.pop("base_dir", None)
    for k, v in d.items():
        add(f"{k} = {v!r}")
    add("")
    add("== Последние взвешивания (новые сверху) ==")
    for r in journal.recent(60):
        add(f"{r['received_at']} | {r['serial']} | пачка {r['pack_no']} | листов {r['sheets']} | "
            f"{r['net_kg']} кг | {r['status']} | строка {r['excel_row']} | попыток {r['attempts']} | {r['last_error'] or ''}")
    add("")
    add("== События (новые сверху) ==")
    for e in journal.events(150):
        add(f"{e['ts']} | {e['level']:5} | {e['serial'] or '-'} | {e['message']}")
    add("")
    add("== Хвост лога ==")
    if log_path and log_path.exists():
        lines = log_path.read_text(encoding="utf-8", errors="replace").splitlines()
        L.extend(lines[-200:])
    out_dir = cfg.path(cfg.data_dir) / "reports"
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / f"report_{datetime.now():%Y%m%d_%H%M%S}.txt"
    out.write_text("\n".join(L), encoding="utf-8")
    return out
