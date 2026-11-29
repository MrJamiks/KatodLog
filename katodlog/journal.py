"""Локальный журнал (SQLite): что получено и что записано в Excel."""
from __future__ import annotations

import sqlite3
import threading
from dataclasses import replace
from datetime import date, datetime
from pathlib import Path

from .models import Weighing

RECEIVED = "received"   # получено, в Excel ещё не записано
WAITING = "waiting"     # Excel недоступен, повторим
WRITTEN = "written"     # записано в Excel
ERROR = "error"         # нужна проверка человеком (сверка не прошла и т.п.)
CONFIRM = "confirm"     # сильное отклонение веса, ждёт подтверждения
SKIPPED = "skipped"     # оператор решил пропустить

QUEUE = (RECEIVED, WAITING)
BLOCKING = (ERROR, CONFIRM)

_SCHEMA = """
CREATE TABLE IF NOT EXISTS weighings(
  seq INTEGER PRIMARY KEY AUTOINCREMENT,
  serial TEXT UNIQUE NOT NULL,
  day TEXT NOT NULL,
  pack_no INTEGER, sheets INTEGER, net_kg REAL,
  weighed_at TEXT,
  payload TEXT NOT NULL,
  status TEXT NOT NULL,
  attempts INTEGER NOT NULL DEFAULT 0,
  last_error TEXT,
  excel_sheet TEXT, excel_row INTEGER,
  received_at TEXT NOT NULL, written_at TEXT
);
CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS events(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  ts TEXT NOT NULL, level TEXT NOT NULL, serial TEXT, message TEXT NOT NULL
);
"""


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


class Journal:
    def __init__(self, path: str | Path):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        self._db = sqlite3.connect(str(path), timeout=10, check_same_thread=False)
        self._db.row_factory = sqlite3.Row
        self._lock = threading.RLock()
        with self._lock:
            self._db.executescript(_SCHEMA)
            self._db.commit()

    def close(self) -> None:
        with self._lock:
            self._db.close()

    # --- взвешивания ---
    def add(self, w: Weighing, status: str = RECEIVED) -> str | None:
        """Добавить. Вернёт None, если добавлено, иначе статус уже имеющейся записи."""
        with self._lock:
            cur = self._db.execute(
                "INSERT OR IGNORE INTO weighings(serial,day,pack_no,sheets,net_kg,weighed_at,"
                "payload,status,received_at) VALUES(?,?,?,?,?,?,?,?,?)",
                (w.serial, w.day.isoformat(), w.pack_no, w.sheets, w.net_kg,
                 w.weighed_at.isoformat() if w.weighed_at else None,
                 w.to_json(), status, _now()),
            )
            self._db.commit()
            if cur.rowcount:
                return None
            return self.status(w.serial)

    def status(self, serial: str) -> str | None:
        with self._lock:
            r = self._db.execute("SELECT status FROM weighings WHERE serial=?", (serial,)).fetchone()
        return r["status"] if r else None

    def get(self, serial: str) -> sqlite3.Row | None:
        with self._lock:
            return self._db.execute("SELECT * FROM weighings WHERE serial=?", (serial,)).fetchone()

    def set_status(self, serial: str, status: str, error: str | None = None,
                   attempt: bool = False, sheet: str | None = None, row: int | None = None) -> None:
        with self._lock:
            self._db.execute(
                "UPDATE weighings SET status=?, last_error=?, attempts=attempts+?,"
                " excel_sheet=COALESCE(?,excel_sheet), excel_row=COALESCE(?,excel_row),"
                " written_at=CASE WHEN ?='written' THEN ? ELSE written_at END WHERE serial=?",
                (status, error, 1 if attempt else 0, sheet, row, status, _now(), serial),
            )
            self._db.commit()

    def queue(self) -> list[Weighing]:
        with self._lock:
            rows = self._db.execute(
                "SELECT payload FROM weighings WHERE status IN (?,?) ORDER BY seq", QUEUE
            ).fetchall()
        return [Weighing.from_json(r["payload"]) for r in rows]

    def blocking(self) -> sqlite3.Row | None:
        with self._lock:
            return self._db.execute(
                "SELECT * FROM weighings WHERE status IN (?,?) ORDER BY seq LIMIT 1", BLOCKING
            ).fetchone()

    def day_stats(self, day: date) -> dict:
        with self._lock:
            r = self._db.execute(
                "SELECT COUNT(*) n, COALESCE(SUM(net_kg),0) s FROM weighings WHERE day=? AND status=?",
                (day.isoformat(), WRITTEN),
            ).fetchone()
        n, s = r["n"], r["s"]
        return {"count": n, "total_kg": s, "avg_kg": (s / n) if n else 0.0}

    def day_weights(self, day: date) -> list[float]:
        with self._lock:
            rows = self._db.execute(
                "SELECT net_kg FROM weighings WHERE day=? AND status=? ORDER BY seq",
                (day.isoformat(), WRITTEN)).fetchall()
        return [r["net_kg"] for r in rows]

    def prev_weighed_at(self, serial: str, before: datetime) -> datetime | None:
        """Время ближайшего предыдущего взвешивания (кроме самого serial)."""
        with self._lock:
            r = self._db.execute(
                "SELECT MAX(weighed_at) m FROM weighings WHERE serial!=? AND weighed_at IS NOT NULL"
                " AND weighed_at<=? AND status IN (?,?,?,?)",
                (serial, before.isoformat(), WRITTEN, RECEIVED, WAITING, CONFIRM)).fetchone()
        return datetime.fromisoformat(r["m"]) if r and r["m"] else None

    def recent(self, n: int = 30) -> list[sqlite3.Row]:
        with self._lock:
            return self._db.execute("SELECT * FROM weighings ORDER BY seq DESC LIMIT ?", (n,)).fetchall()

    def amend(self, serial: str, net_kg: float, sheets: int) -> None:
        """Новый вес и листы уже записанной пачки (и в payload, чтобы журнал не расходился)."""
        with self._lock:
            r = self._db.execute("SELECT payload FROM weighings WHERE serial=?", (serial,)).fetchone()
            if r is None:
                raise KeyError(serial)
            w = replace(Weighing.from_json(r["payload"]), net_kg=float(net_kg), sheets=int(sheets))
            self._db.execute("UPDATE weighings SET net_kg=?, sheets=?, payload=? WHERE serial=?",
                             (float(net_kg), int(sheets), w.to_json(), serial))
            self._db.commit()

    # --- история ---
    def days_with_records(self) -> dict[str, int]:
        """День (ГГГГ-ММ-ДД) -> сколько взвешиваний. Для календаря."""
        with self._lock:
            rows = self._db.execute(
                "SELECT day, COUNT(*) n FROM weighings GROUP BY day").fetchall()
        return {r["day"]: r["n"] for r in rows}

    def by_day(self, day: date) -> list[sqlite3.Row]:
        """Взвешивания дня по времени (час и минута)."""
        with self._lock:
            return self._db.execute(
                "SELECT * FROM weighings WHERE day=? ORDER BY COALESCE(weighed_at, received_at), seq",
                (day.isoformat(),)).fetchall()

    def all_rows(self) -> list[sqlite3.Row]:
        with self._lock:
            return self._db.execute(
                "SELECT * FROM weighings ORDER BY day, COALESCE(weighed_at, received_at), seq").fetchall()

    # --- служебные значения (например, до какой строки прочитан файл Data) ---
    def get_meta(self, key: str) -> str | None:
        with self._lock:
            r = self._db.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
        return r["value"] if r else None

    def set_meta(self, key: str, value: str) -> None:
        with self._lock:
            self._db.execute("INSERT INTO meta(key,value) VALUES(?,?) "
                             "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, value))
            self._db.commit()

    # --- события ---
    def event(self, level: str, message: str, serial: str | None = None) -> None:
        with self._lock:
            self._db.execute(
                "INSERT INTO events(ts,level,serial,message) VALUES(?,?,?,?)",
                (_now(), level, serial, message),
            )
            self._db.commit()

    def events(self, n: int = 100) -> list[sqlite3.Row]:
        with self._lock:
            return self._db.execute("SELECT * FROM events ORDER BY id DESC LIMIT ?", (n,)).fetchall()
