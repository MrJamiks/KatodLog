"""Источник: база SQLite китайской программы (файл Data). Только чтение.

Файл не открывается напрямую: программа копирует Data (и -wal, -shm, если есть) во
временную папку и читает копию. Китайская программа и её COM-порт не затрагиваются.

Важно: схема базы пока НЕ подтверждена. Колонки ищутся по названиям (китайским,
английским, pinyin). Если не нашлось, источник покажет понятную ошибку, а
tools/probe_data.py покажет, что в файле на самом деле.
"""
from __future__ import annotations

import logging
import re
import shutil
import sqlite3
import tempfile
import time
from datetime import date, datetime, timedelta
from pathlib import Path

from .config import Config
from .models import Weighing

log = logging.getLogger("katodlog")

CANDIDATES = {
    "serial": ["流水号", "serial", "serialno", "lsh", "flowno", "flowid", "waterno"],
    "pack": ["扎号", "zhahao", "zh", "bundle", "bundleno", "packno", "pack", "baleno"],
    "sheets": ["块号", "kuaihao", "kh", "block", "blockno", "sheets", "sheetcount", "qty"],
    "net": ["净重", "jz", "jingzhong", "netweight", "net", "netwt"],
    "gross": ["毛重", "mz", "maozhong", "grossweight", "gross", "grosswt"],
    "tare": ["皮重", "pz", "pizhong", "tareweight", "tare", "tarewt"],
    "batch": ["记录批号", "批号", "batch", "batchno", "pihao"],
    "time": ["称重时间", "记录时间", "时间", "weighttime", "weighingtime", "recordtime", "datetime", "createtime", "time", "date"],
    "product": ["货品名称", "product", "productname", "name"],
    "operator": ["称重人", "operator", "user", "username"],
}
SERIAL_RE = re.compile(r"^\d{2}(\d{8})\d{4}$")     # 01 20261119 0002
SQLITE_MAGIC = b"SQLite format 3\x00"


class SourceProblem(Exception):
    pass


def _norm(s: str) -> str:
    return re.sub(r"[\s_\-()（）]", "", str(s)).lower()


def detect_mapping(columns: list[str], override: dict | None = None) -> dict[str, str]:
    """{'serial': 'имя колонки', ...} по названиям колонок."""
    by_norm = {_norm(c): c for c in columns}
    m: dict[str, str] = {}
    for key, names in CANDIDATES.items():
        if override and override.get(key):
            m[key] = override[key]
            continue
        for n in names:                                   # точное совпадение
            if _norm(n) in by_norm:
                m[key] = by_norm[_norm(n)]
                break
        else:                                             # китайское название внутри колонки: «净重(kg)»
            for n in names:
                if any(ord(ch) > 127 for ch in n):
                    hit = next((o for nc, o in by_norm.items() if n in nc), None)
                    if hit:
                        m[key] = hit
                        break
    return m


def mapping_ok(m: dict) -> bool:
    return all(k in m for k in ("serial", "pack", "sheets")) and ("net" in m or ("gross" in m and "tare" in m))


def to_float(v) -> float:
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if "," in s and "." not in s:
        s = s.replace(",", ".")
    return float(s)


def to_int(v) -> int:
    f = to_float(v)
    if f != int(f):
        raise ValueError(f"не целое число: {v!r}")
    return int(f)


def to_dt(v) -> datetime | None:
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        if v > 1e12:
            return datetime.fromtimestamp(v / 1000)
        if v > 1e9:
            return datetime.fromtimestamp(v)
        if 30000 < v < 80000:                               # Delphi TDateTime / дни Excel
            return datetime(1899, 12, 30) + timedelta(days=float(v))
        return None
    s = str(v).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M",
                "%d.%m.%Y %H:%M:%S", "%Y-%m-%dT%H:%M:%S"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    try:
        return datetime.fromisoformat(s)
    except ValueError:
        return None


def row_to_weighing(row: dict, m: dict[str, str], multiplier: float = 1.0) -> Weighing:
    serial = str(row[m["serial"]]).strip()
    if not serial:
        raise ValueError("пустой 流水号")
    when = to_dt(row.get(m.get("time"))) if m.get("time") else None
    sm = SERIAL_RE.match(serial)
    if sm:
        day = datetime.strptime(sm.group(1), "%Y%m%d").date()
    else:
        day = when.date() if when else date.today()
    if "net" in m:
        net = to_float(row[m["net"]])
    else:
        net = to_float(row[m["gross"]]) - to_float(row[m["tare"]])
    return Weighing(
        serial=serial, day=day, pack_no=to_int(row[m["pack"]]), sheets=to_int(row[m["sheets"]]),
        net_kg=net * multiplier, weighed_at=when,
        gross_kg=to_float(row[m["gross"]]) if "gross" in m and row.get(m["gross"]) not in (None, "") else None,
        tare_kg=to_float(row[m["tare"]]) if "tare" in m and row.get(m["tare"]) not in (None, "") else None,
        batch=str(row.get(m.get("batch"), "") or "") if m.get("batch") else "",
        product=str(row.get(m.get("product"), "") or "") if m.get("product") else "",
        operator=str(row.get(m.get("operator"), "") or "") if m.get("operator") else "")


class ChineseSqliteSource:
    kind = "chinese"
    POLL_EVERY = 2.0   # секунд между проверками файла

    def __init__(self, cfg: Config, journal=None):
        self.cfg = cfg
        self.j = journal
        self._mem_meta: dict[str, str] = {}
        self._tmp = Path(tempfile.mkdtemp(prefix="scale_data_"))
        self._sig = None
        self._table = None
        self._map: dict[str, str] = {}
        self._last_poll = 0.0
        self._pending: int | None = None
        self._state = ("warn", "Источник проверяется…")
        self._last_msg = ""
        self._last_serial = ""

    # ----- публичное -----
    def status(self) -> tuple[str, str]:
        return self._state

    def poll(self) -> list[Weighing]:
        now = time.monotonic()
        if now - self._last_poll < self.POLL_EVERY:
            return []
        self._last_poll = now
        try:
            return self._poll()
        except SourceProblem as e:
            self._set("err", str(e))
        except (sqlite3.Error, OSError) as e:
            self._set("warn", f"Файл Data временно недоступен: {e}")
        return []

    def commit(self) -> None:
        """Вызывается после того, как все полученные записи переданы в движок."""
        if self._pending is not None:
            self._meta_set(self._pending)
            self._pending = None

    def close(self) -> None:
        shutil.rmtree(self._tmp, ignore_errors=True)

    # ----- внутреннее -----
    def _set(self, state: str, text: str) -> None:
        self._state = (state, text)
        if text != self._last_msg:
            self._last_msg = text
            (log.error if state == "err" else log.info)("Источник Data: %s", text)

    def _meta_key(self) -> str:
        return "chinese_last_rowid:" + str(self.cfg.chinese_db_path)

    def _meta_get(self) -> int | None:
        v = self.j.get_meta(self._meta_key()) if self.j else self._mem_meta.get("v")
        return int(v) if v not in (None, "") else None

    def _meta_set(self, rid: int) -> None:
        if self.j:
            self.j.set_meta(self._meta_key(), str(rid))
        else:
            self._mem_meta["v"] = str(rid)

    def _copy(self, src: Path) -> Path:
        dst = self._tmp / "Data"
        for suffix in ("", "-wal", "-shm"):
            s = Path(str(src) + suffix)
            d = Path(str(dst) + suffix)
            if s.exists():
                shutil.copyfile(s, d)
            elif d.exists():
                d.unlink()
        return dst

    def _signature(self, src: Path):
        parts = []
        for suffix in ("", "-wal"):
            p = Path(str(src) + suffix)
            parts.append((p.stat().st_mtime_ns, p.stat().st_size) if p.exists() else None)
        return tuple(parts)

    def _poll(self) -> list[Weighing]:
        path = Path(self.cfg.chinese_db_path)
        if not self.cfg.chinese_db_path:
            raise SourceProblem("Не указан путь к файлу Data (Настройки)")
        if not path.is_file():
            raise SourceProblem(f"Файл Data не найден: {path}")
        sig = self._signature(path)
        if sig == self._sig and self._table:
            return []
        db = self._copy(path)
        with open(db, "rb") as f:
            if f.read(16) != SQLITE_MAGIC:
                raise SourceProblem("Файл Data не похож на SQLite (возможно, зашифрован). "
                                    "Запустите probe_data и пришлите отчёт")
        con = sqlite3.connect(str(db))
        try:
            con.row_factory = sqlite3.Row
            if not self._table:
                self._discover(con)
            rows = self._read_new(con)
        finally:
            con.close()
        self._sig = sig
        return rows

    def _discover(self, con: sqlite3.Connection) -> None:
        tables = [r[0] for r in con.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")]
        if not tables:
            raise SourceProblem("В файле Data нет таблиц")
        override = dict(self.cfg.chinese_columns or {})
        wanted = self.cfg.chinese_table
        best, best_n, report = None, -1, []
        for t in tables:
            if wanted and t != wanted:
                continue
            cols = [r[1] for r in con.execute(f'PRAGMA table_info("{t}")')]
            m = detect_mapping(cols, override)
            if "serial" not in m:                       # запасной путь: колонка с 14-значными номерами
                for c in cols:
                    r = con.execute(f'SELECT "{c}" FROM "{t}" ORDER BY rowid DESC LIMIT 1').fetchone()
                    if r and isinstance(r[0], (str, int)) and re.fullmatch(r"\d{14}", str(r[0])):
                        m["serial"] = c
                        break
            report.append(f"{t}: {sorted(set(CANDIDATES) - set(m))} не найдено")
            if mapping_ok(m):
                n = con.execute(f'SELECT COUNT(*) FROM "{t}"').fetchone()[0]
                if n > best_n:
                    best, best_n, self._map = t, n, m
        if best is None:
            raise SourceProblem("Не нашёл в Data таблицу со взвешиваниями. " + "; ".join(report)
                                + ". Запустите probe_data и пришлите отчёт")
        self._table = best
        log.info("Источник Data: таблица %s, колонки %s", best, self._map)

    def _all_cols(self, con) -> list[str]:
        return [r[1] for r in con.execute(f'PRAGMA table_info("{self._table}")')]

    def _read_new(self, con: sqlite3.Connection) -> list[Weighing]:
        t = self._table
        max_rid = con.execute(f'SELECT COALESCE(MAX(rowid),0) FROM "{t}"').fetchone()[0]
        last = self._meta_get()
        if last is None or last > max_rid:               # первый запуск (или файл пересоздан)
            last = self._baseline(con, max_rid)
            self._meta_set(last)
        cur = con.execute(f'SELECT rowid AS _rid, * FROM "{t}" WHERE rowid > ? ORDER BY rowid', (last,))
        out: list[Weighing] = []
        top = None
        for r in cur:
            d = {k: r[k] for k in r.keys()}
            top = d["_rid"]
            try:
                w = row_to_weighing(d, self._map, self.cfg.chinese_net_multiplier)
            except (ValueError, KeyError, TypeError) as e:
                log.error("Источник Data: строка rowid=%s не разобрана: %s", d["_rid"], e)
                continue
            out.append(w)
            self._last_serial = w.serial
        if top is not None:
            self._pending = top
        self._set("ok", self._ok_text(max_rid, note="" if out or self._last_serial else "ждём новых взвешиваний"))
        return out

    def _baseline(self, con, max_rid: int) -> int:
        """С какой записи начинать. По умолчанию только новые. Режим «today» берёт сегодняшние."""
        if self.cfg.chinese_start_mode != "today":
            return max_rid
        first_today = None
        for r in con.execute(f'SELECT rowid AS _rid, * FROM "{self._table}" ORDER BY rowid DESC LIMIT 500'):
            d = {k: r[k] for k in r.keys()}
            try:
                w = row_to_weighing(d, self._map, 1.0)
            except (ValueError, KeyError, TypeError):
                continue
            if w.day == date.today():
                first_today = d["_rid"]
            else:
                break
        return (first_today - 1) if first_today else max_rid

    def _ok_text(self, rows: int, note: str = "") -> str:
        s = f"Файл Data подключён · таблица {self._table} · записей {rows}"
        if self._last_serial:
            s += f" · последняя {self._last_serial}"
        return s + (f" · {note}" if note else "")
