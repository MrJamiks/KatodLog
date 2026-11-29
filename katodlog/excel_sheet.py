"""Запись веса в существующий xlsx: поиск строки, сверка, бэкап, проверка.

Бэкенд «файл»: правит XML листа и атомарно подменяет файл. Если файл открыт
в WPS/Excel и заблокирован, бросает ExcelUnavailable (запись уйдёт в очередь).
"""
from __future__ import annotations

import hashlib
import io
import os
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook

from .config import Config
from .models import Weighing
from .xlsx_patch import (PatchError, find_sheet_part, patch_sheet_xml,
                         rewrite_part, sheet_names)


class ExcelError(Exception):
    pass


class ExcelUnavailable(ExcelError):
    """Файл занят, перемещён или недоступен. Запись повторим позже."""


class RowMismatch(ExcelError):
    """Строка в Excel не совпадает с данными взвешивания. Ничего не записано."""


class NoTargetRow(ExcelError):
    """В Excel нет заготовленной строки."""


class FileChanged(ExcelError):
    """Файл изменился между чтением и записью."""


@dataclass
class Row:
    row: int
    a: object
    b: object
    c: object
    d: object


@dataclass
class WriteResult:
    sheet: str
    row: int
    value: str
    wrote_date: bool = False
    filled: list[str] = field(default_factory=list)   # какие ещё ячейки заполнила программа (A/B/D)
    dry_run: bool = False
    backup: str | None = None
    warnings: list[str] = field(default_factory=list)

    def describe(self) -> str:
        s = f"лист «{self.sheet}», строка {self.row}: C={self.value}"
        if self.filled:
            s += " (программа заполнила: " + ", ".join(self.filled) + ")"
        return s


# ---------- нормализация значений ----------

def is_empty(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def to_int(v) -> int | None:
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)) and float(v) == int(v):
        return int(v)
    if isinstance(v, str) and re.fullmatch(r"\s*\d+(\.0+)?\s*", v):
        return int(float(v))
    return None


def to_date(v) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 30000 < v < 80000:
        return (datetime(1899, 12, 30) + timedelta(days=float(v))).date()
    if isinstance(v, str):
        s = v.strip()
        for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y", "%d/%m/%Y"):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                pass
    return None


def date_serial(d: date) -> int:
    return (d - date(1899, 12, 30)).days


def sheets_rule(pack_no: int) -> int:
    """Листов в пачке: нечётная пачка 22, чётная 23."""
    return 22 if pack_no % 2 else 23


def fmt_number(x: float) -> str:
    if float(x) == int(x):
        return str(int(x))
    return f"{x:.3f}".rstrip("0").rstrip(".")


# ---------- чтение листа ----------

def read_rows(data: bytes, cfg: Config) -> list[Row]:
    try:
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except (zipfile.BadZipFile, KeyError, ValueError) as e:
        raise ExcelError(f"Файл не открывается как xlsx: {e}") from e
    try:
        if cfg.sheet_name not in wb.sheetnames:
            raise ExcelError(
                f"Листа «{cfg.sheet_name}» нет. Есть: {', '.join(wb.sheetnames)}")
        ws = wb[cfg.sheet_name]
        ws.reset_dimensions()
        cols = [cfg.col_date, cfg.col_pack, cfg.col_net, cfg.col_sheets]
        width = max(_idx(c) for c in cols)
        out = []
        for i, vals in enumerate(ws.iter_rows(min_row=cfg.first_data_row,
                                              max_col=width, values_only=True)):
            vals = list(vals) + [None] * (width - len(vals))
            g = lambda c: vals[_idx(c) - 1]
            out.append(Row(cfg.first_data_row + i, g(cfg.col_date), g(cfg.col_pack),
                           g(cfg.col_net), g(cfg.col_sheets)))
        return out
    finally:
        wb.close()


def _idx(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + ord(ch) - 64
    return n


# ---------- поиск строки и сверка ----------

def find_target(rows: list[Row], w: Weighing, cfg: Config) -> tuple[Row, list[str]]:
    """Строка для записи: первая заготовленная строка после последней с весом.

    Если включено автозаполнение, пустые A (дата), B (пачка) и D (листы) программа
    ставит сама. Строки может не быть вовсе: тогда берётся следующая за последней."""
    last = 0
    for r in rows:
        if not is_empty(r.c):
            last = r.row
    nxt = None
    for r in rows:
        if r.row > last and not all(is_empty(x) for x in (r.a, r.b, r.c, r.d)):
            nxt = r
            break
    auto = cfg.auto_fill_cells
    prev = next((r for r in rows if r.row == last), None) if last else None
    if nxt is None:
        if not auto:
            raise NoTargetRow(
                f"После строки {last} нет заготовленной строки. Добавьте строки дня в Excel.")
        nxt = Row(last + 1 if last else cfg.first_data_row, None, None, None, None)

    warnings = []
    gaps = [r.row for r in rows if r.row < last and is_empty(r.c) and not is_empty(r.b)]
    if gaps:
        warnings.append(f"Выше есть пустые C без веса (строки {gaps[:5]}). Программа их не трогает.")

    if is_empty(nxt.b):
        if not auto:
            raise RowMismatch(f"Строка {nxt.row}: номер пачки B пустой, а автозаполнение выключено.")
        exp = _expected_pack(prev, w, cfg)
        if exp is not None and exp != w.pack_no:
            raise RowMismatch(
                f"Строка {nxt.row}: B пустая, по порядку здесь должна быть пачка {exp}, "
                f"а взвешена пачка {w.pack_no}. Не записываю.")
    elif to_int(nxt.b) != w.pack_no:
        raise RowMismatch(
            f"Строка {nxt.row}: в Excel пачка B={nxt.b!r}, а взвешена пачка {w.pack_no}. Не записываю.")

    if is_empty(nxt.d):
        if not auto:
            raise RowMismatch(f"Строка {nxt.row}: листов D нет, а автозаполнение выключено.")
        if w.sheets != sheets_rule(w.pack_no):
            warnings.append(f"Листов {w.sheets}, по правилу для пачки {w.pack_no} было бы {sheets_rule(w.pack_no)}.")
    elif to_int(nxt.d) != w.sheets:
        raise RowMismatch(
            f"Строка {nxt.row}: в Excel листов D={nxt.d!r}, а взвешено {w.sheets}. Не записываю.")

    if is_empty(nxt.a):
        if not cfg.fill_empty_date:
            raise RowMismatch(f"Строка {nxt.row}: дата A пустая, а автозаполнение даты выключено.")
    else:
        ad = to_date(nxt.a)
        if ad != w.day:
            raise RowMismatch(
                f"Строка {nxt.row}: дата в Excel {nxt.a!r}, а взвешивание за {w.day:%d.%m.%Y}. Не записываю.")
    return nxt, warnings


def _expected_pack(prev: Row | None, w: Weighing, cfg: Config) -> int | None:
    """Какой номер пачки должен быть в пустой строке по порядку."""
    if prev is None:
        return 1
    pp = to_int(prev.b)
    if pp is None:
        return None
    pd = to_date(prev.a)
    if pd is not None and pd != w.day:
        return 1           # другой день: счёт пачек с начала
    return pp + 1


# ---------- файл ----------

def lock_files(path: Path) -> list[Path]:
    """Служебные файлы, которые создают Excel/WPS, пока документ открыт."""
    name = path.name
    cands = {path.with_name("~$" + name), path.with_name("~$" + name[2:]),
             path.with_name(".~" + name), path.with_name(".~lock." + name + "#")}
    return sorted(p for p in cands if p.exists())


def _read_bytes(path: Path) -> bytes:
    try:
        return path.read_bytes()
    except FileNotFoundError as e:
        raise ExcelUnavailable(f"Файл не найден: {path}") from e
    except PermissionError as e:
        raise ExcelUnavailable(f"Файл занят или нет доступа: {path}") from e
    except OSError as e:
        raise ExcelUnavailable(f"Не удаётся прочитать файл: {e}") from e


def _sha(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def _atomic_replace(path: Path, new: bytes, old_sha: str) -> None:
    tmp = path.with_name(path.name + ".katodlog.tmp")
    try:
        tmp.write_bytes(new)
        if _sha(_read_bytes(path)) != old_sha:
            raise FileChanged("Файл изменили, пока шла запись")
        os.replace(tmp, path)
    except PermissionError as e:
        raise ExcelUnavailable(f"Файл занят (открыт в WPS/Excel?): {path}") from e
    except OSError as e:
        raise ExcelUnavailable(f"Не удалось записать файл: {e}") from e
    finally:
        try:
            tmp.unlink()
        except OSError:
            pass


def _same(attr: str, x, y) -> bool:
    if attr == "a":
        return to_date(x) == to_date(y) and (to_date(x) is not None or is_empty(x) == is_empty(y))
    if is_empty(x) or is_empty(y):
        return is_empty(x) and is_empty(y)
    try:
        return abs(float(x) - float(y)) < 1e-9
    except (TypeError, ValueError):
        return x == y


def _verify(before: list[Row], after_bytes: bytes, target_row: int, expect: dict, cfg: Config) -> None:
    """Прочитать результат заново: изменились только нужные ячейки нужной строки.

    expect: {"a": date, "c": 2726.0, ...} ожидаемые значения изменённых ячеек."""
    after = read_rows(after_bytes, cfg)
    amap = {r.row: r for r in after}
    bmap = {r.row: r for r in before}
    for r in before:
        if r.row not in amap:
            raise ExcelError("Проверка: после записи пропали строки. Файл не заменён.")
        n = amap[r.row]
        if r.row == target_row:
            continue
        if any(not _same(k, getattr(n, k), getattr(r, k)) for k in "abcd"):
            raise ExcelError(f"Проверка: изменилась чужая строка {r.row}. Файл не заменён.")
    n = amap.get(target_row)
    if n is None:
        raise ExcelError(f"Проверка: строки {target_row} нет после записи. Файл не заменён.")
    old = bmap.get(target_row)
    for k in "abcd":
        if k in expect:
            if not _same(k, getattr(n, k), expect[k]):
                raise ExcelError(f"Проверка: ячейка {k.upper()} в строке {target_row} записана неверно. Файл не заменён.")
        else:
            was = getattr(old, k) if old is not None else None
            if not _same(k, getattr(n, k), was):
                raise ExcelError(f"Проверка: ячейка {k.upper()} в строке {target_row} изменилась. Файл не заменён.")


class XlsxFileBackend:
    def __init__(self, cfg: Config):
        self.cfg = cfg

    def write(self, w: Weighing, dry_run: bool = False) -> WriteResult:
        for attempt in range(3):
            try:
                return self._write_once(w, dry_run)
            except FileChanged:
                if attempt == 2:
                    raise ExcelUnavailable("Файл постоянно меняется (кто-то сохраняет его параллельно)")
        raise AssertionError("unreachable")

    def _write_once(self, w: Weighing, dry_run: bool) -> WriteResult:
        cfg = self.cfg
        if not cfg.excel_path or not cfg.sheet_name:
            raise ExcelError("В настройках не указан файл Excel или лист")
        path = Path(cfg.excel_path)
        locks = lock_files(path)
        if locks and cfg.respect_lock_files and not dry_run:
            raise ExcelUnavailable(
                "Файл открыт в WPS/Excel (найден " + ", ".join(p.name for p in locks) + ")")

        data = _read_bytes(path)
        rows = read_rows(data, cfg)
        target, warnings = find_target(rows, w, cfg)
        if locks:
            warnings.append("Файл открыт в WPS/Excel: записанное не появится у вас на экране, пока не закроете и не откроете файл.")
        value = fmt_number(w.net_kg)
        edits = {cfg.col_net: value}
        expect: dict = {"c": float(w.net_kg)}
        filled: list[str] = []
        if is_empty(target.a):
            edits[cfg.col_date] = str(date_serial(w.day))
            expect["a"] = w.day
            filled.append(f"{cfg.col_date} дата")
        if is_empty(target.b):
            edits[cfg.col_pack] = str(w.pack_no)
            expect["b"] = float(w.pack_no)
            filled.append(f"{cfg.col_pack} пачка")
        if is_empty(target.d):
            edits[cfg.col_sheets] = str(w.sheets)
            expect["d"] = float(w.sheets)
            filled.append(f"{cfg.col_sheets} листы")
        res = WriteResult(cfg.sheet_name, target.row, value, is_empty(target.a), filled, dry_run, None, warnings)
        if dry_run:
            return res

        # копия перед первой записью за день
        bdir = cfg.path(cfg.backup_dir)
        bdir.mkdir(parents=True, exist_ok=True)
        bpath = bdir / f"{path.stem}_{w.day:%Y%m%d}_before{path.suffix}"
        if not bpath.exists():
            bpath.write_bytes(data)
            res.backup = str(bpath)

        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                part = find_sheet_part(zf, cfg.sheet_name)
                xml = zf.read(part)
            new = rewrite_part(data, part, patch_sheet_xml(xml, target.row, edits))
        except (PatchError, zipfile.BadZipFile, KeyError) as e:
            raise ExcelError(f"Не удалось подготовить запись: {e}") from e

        _verify(rows, new, target.row, expect, cfg)
        _atomic_replace(path, new, _sha(data))
        return res

    # ---------- исправление уже записанной пачки ----------
    def amend(self, row: int, day: date, pack_no: int, old_kg: float, old_sheets: int,
              new_kg: float, new_sheets: int) -> str:
        """Изменить вес (C) и число листов (D) уже записанной строки.

        Перед правкой сверяется, что в строке именно эта пачка и старый вес на месте:
        если кто-то менял её вручную, ничего не пишется. Формулы не трогаются."""
        for attempt in range(3):
            try:
                return self._amend_once(row, day, pack_no, old_kg, old_sheets, new_kg, new_sheets)
            except FileChanged:
                if attempt == 2:
                    raise ExcelUnavailable("Файл постоянно меняется (кто-то сохраняет его параллельно)")
        raise AssertionError("unreachable")

    def _amend_once(self, row, day, pack_no, old_kg, old_sheets, new_kg, new_sheets) -> str:
        cfg = self.cfg
        path = Path(cfg.excel_path)
        locks = lock_files(path)
        if locks and cfg.respect_lock_files:
            raise ExcelUnavailable(
                "Файл открыт в WPS/Excel (найден " + ", ".join(p.name for p in locks) +
                "). Закройте файл и повторите исправление.")
        data = _read_bytes(path)
        rows = read_rows(data, cfg)
        cur = next((r for r in rows if r.row == row), None)
        if cur is None:
            raise RowMismatch(f"Строки {row} в Excel нет.")
        if to_int(cur.b) != pack_no:
            raise RowMismatch(f"Строка {row}: в Excel пачка B={cur.b!r}, а правим пачку {pack_no}. Не меняю.")
        if not is_empty(cur.a) and to_date(cur.a) != day:
            raise RowMismatch(f"Строка {row}: дата в Excel {cur.a!r}, а пачка за {day:%d.%m.%Y}. Не меняю.")
        if is_empty(cur.c) or not _same("c", cur.c, old_kg):
            raise RowMismatch(f"Строка {row}: вес в Excel {cur.c!r}, а программа записывала {fmt_number(old_kg)}. "
                              "Кто-то менял ячейку вручную. Не меняю.")
        edits, expect, over = {}, {}, set()
        if abs(new_kg - old_kg) > 1e-9:
            edits[cfg.col_net] = fmt_number(new_kg)
            expect["c"] = float(new_kg)
            over.add(cfg.col_net)
        if new_sheets != old_sheets:
            if not is_empty(cur.d) and to_int(cur.d) != old_sheets:
                raise RowMismatch(f"Строка {row}: листов в Excel {cur.d!r}, а программа записывала {old_sheets}. Не меняю.")
            edits[cfg.col_sheets] = str(new_sheets)
            expect["d"] = float(new_sheets)
            over.add(cfg.col_sheets)
        if not edits:
            return ""
        bdir = cfg.path(cfg.backup_dir)
        bdir.mkdir(parents=True, exist_ok=True)
        bpath = bdir / f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}_before_edit{path.suffix}"
        bpath.write_bytes(data)
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                part = find_sheet_part(zf, cfg.sheet_name)
                xml = zf.read(part)
            new = rewrite_part(data, part, patch_sheet_xml(xml, row, edits, over))
        except (PatchError, zipfile.BadZipFile, KeyError) as e:
            raise ExcelError(f"Не удалось подготовить исправление: {e}") from e
        _verify(rows, new, row, expect, cfg)
        _atomic_replace(path, new, _sha(data))
        return str(bpath)


def peek_next(cfg: Config) -> Row | None:
    """Следующая заготовленная строка после последней с весом (только чтение)."""
    data = _read_bytes(Path(cfg.excel_path))
    rows = read_rows(data, cfg)
    last = max([r.row for r in rows if not is_empty(r.c)], default=0)
    for r in rows:
        if r.row > last and not all(is_empty(x) for x in (r.a, r.b, r.c, r.d)):
            return r
    return None


def inspect_sheets(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as zf:
        return sheet_names(zf)
