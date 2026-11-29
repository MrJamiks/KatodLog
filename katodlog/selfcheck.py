"""Самопроверка: источник, Excel, принтер, папка данных. Только чтение."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from . import printing
from .config import Config
from .excel_sheet import ExcelError, lock_files, peek_next, to_int


@dataclass
class Check:
    key: str      # source / excel / printer / storage
    state: str    # ok / warn / err / off
    title: str
    text: str


def check_excel(cfg: Config) -> Check:
    t = "Excel"
    if not cfg.excel_path:
        return Check("excel", "err", t, "Файл не выбран (Настройки)")
    p = Path(cfg.excel_path)
    if not p.exists():
        return Check("excel", "err", t, f"Файл не найден: {p.name}")
    if not cfg.sheet_name:
        return Check("excel", "err", t, "Лист не выбран (Настройки)")
    try:
        r = peek_next(cfg)
    except ExcelError as e:
        return Check("excel", "err", t, str(e))
    except Exception as e:
        return Check("excel", "err", t, f"{type(e).__name__}: {e}")
    state, notes = "ok", []
    if lock_files(p):
        state = "warn"
        notes.append("открыт в WPS/Excel")
    else:
        try:
            with open(p, "r+b"):
                pass
        except PermissionError:
            state = "warn"
            notes.append("занят программой, запись пойдёт в очередь")
        except OSError:
            pass
    if r is None:
        state = "warn"
        base = f"{p.name} · лист {cfg.sheet_name} · нет заготовленной строки"
    else:
        base = (f"{p.name} · лист {cfg.sheet_name} · дальше строка {r.row}: "
                f"пачка {to_int(r.b) or r.b}, листов {to_int(r.d) or r.d}")
    return Check("excel", state, t, base + (" · " + ", ".join(notes) if notes else ""))


def check_printer(cfg: Config) -> Check:
    t = "Принтер"
    if not printing.available():
        return Check("printer", "off", t, "Список принтеров доступен только в Windows")
    names, err = printing.list_printers_safe()
    if err:
        return Check("printer", "warn", t, err)
    if not cfg.printer_name:
        return Check("printer", "off", t, "Не выбран. Этикетку печатает китайская программа.")
    if cfg.printer_name not in names:
        return Check("printer", "err", t, f"«{cfg.printer_name}» не найден среди принтеров Windows")
    tail = "печать нашей программой включена" if cfg.print_enabled else "печать нашей программой выключена"
    return Check("printer", "ok", t, f"{cfg.printer_name} · {tail}")


def check_storage(cfg: Config) -> Check:
    t = "Журнал"
    try:
        d = cfg.path(cfg.data_dir)
        d.mkdir(parents=True, exist_ok=True)
        probe = d / ".write_test"
        probe.write_text("ok")
        probe.unlink()
        s = str(d)
        s = s if len(s) <= 34 else "…" + s[-33:]
        return Check("storage", "ok", t, f"Журнал и логи пишутся в {s}")
    except OSError as e:
        return Check("storage", "err", t, f"Нет записи в папку данных: {e}")


def run_checks(cfg: Config, source) -> list[Check]:
    st, text = source.status()
    return [Check("source", st, "Источник", text), check_excel(cfg),
            check_printer(cfg), check_storage(cfg)]
