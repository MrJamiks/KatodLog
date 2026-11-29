"""Логика: дедупликация, журнал, очередь, предупреждения. Excel подключается как backend."""
from __future__ import annotations

import logging
import statistics
from dataclasses import dataclass

from . import journal as J
from .config import Config
from .excel_sheet import (ExcelError, ExcelUnavailable, NoTargetRow,
                          RowMismatch)
from .journal import Journal
from .models import Weighing

log = logging.getLogger("katodlog")


@dataclass
class Outcome:
    serial: str
    status: str        # written / duplicate / waiting / error / confirm / blocked / dry_run / dry_run_error / dry_run_confirm
    message: str
    row: int | None = None

    @property
    def ok(self) -> bool:
        return self.status in ("written", "dry_run")


class Engine:
    def __init__(self, cfg: Config, journal: Journal, backend):
        self.cfg = cfg
        self.j = journal
        self.backend = backend
        # состояние сухого прогона (в журнал в нём ничего не пишется)
        self._dry_last_at = None
        self._dry_weights: dict = {}

    # ---------- вход ----------
    def submit(self, w: Weighing) -> Outcome:
        cfg = self.cfg
        problem = self._validate(w)

        if cfg.dry_run:
            if problem:
                return self._out(w, "dry_run_error", problem, journal=False)
            reasons = [r for r in (self._interval(w, self._dry_last_at),
                                   self._deviation(w, self._dry_weights.get(w.day, []))) if r]
            if w.weighed_at is not None:
                self._dry_last_at = w.weighed_at
            if reasons:
                return self._out(w, "dry_run_confirm",
                                 "СУХОЙ ПРОГОН: понадобилось бы подтверждение. " + " ".join(reasons),
                                 journal=False)
            try:
                res = self.backend.write(w, dry_run=True)
            except ExcelError as e:
                return self._out(w, "dry_run_error", str(e), journal=False)
            self._dry_weights.setdefault(w.day, []).append(w.net_kg)
            msg = "СУХОЙ ПРОГОН, записал бы: " + res.describe()
            if res.warnings:
                msg += " | " + " ".join(res.warnings)
            return self._out(w, "dry_run", msg, row=res.row, journal=False)

        existing = self.j.add(w)
        if existing is not None:
            if existing in J.QUEUE:
                self._event("info", f"Повторно получено {w.serial}, оно ещё в очереди", w.serial)
                return self._finish(w)
            return self._out(w, "duplicate",
                             f"Взвешивание {w.serial} уже есть в журнале (статус: {existing}). Пропущено.")
        self._event("info", f"Получено: {w.serial}, пачка {w.pack_no}, листов {w.sheets}, {w.net_kg} кг", w.serial)

        if problem:
            self.j.set_status(w.serial, J.ERROR, error=problem)
            return self._out(w, "error", problem, level="error")
        reasons = [r for r in (self._interval(w, self._prev_time(w)),
                               self._deviation(w, self.j.day_weights(w.day))) if r]
        if reasons:
            text = " ".join(reasons)
            self.j.set_status(w.serial, J.CONFIRM, error=text)
            return self._out(w, "confirm", text, level="warn")
        return self._finish(w)

    def _finish(self, w: Weighing) -> Outcome:
        outs = self.process_queue()
        for o in outs:
            if o.serial == w.serial:
                return o
        st = self.j.status(w.serial)
        blk = self.j.blocking()
        if blk and st in J.QUEUE:
            return Outcome(w.serial, "blocked",
                           f"Ждёт: сначала нужно решить вопрос по {blk['serial']} ({blk['last_error']})")
        if st in J.QUEUE:
            return Outcome(w.serial, "waiting",
                           "В очереди: сначала должны записаться более ранние взвешивания")
        return Outcome(w.serial, st or "unknown", f"Статус: {st}")

    # ---------- очередь ----------
    def process_queue(self) -> list[Outcome]:
        """Записать накопленное по порядку. Останавливается на первой проблеме,
        чтобы пачки не легли в Excel в неправильном порядке."""
        outs: list[Outcome] = []
        blk = self.j.blocking()
        if blk:
            return outs
        for w in self.j.queue():
            try:
                res = self.backend.write(w)
            except ExcelUnavailable as e:
                self.j.set_status(w.serial, J.WAITING, error=str(e), attempt=True)
                outs.append(self._out(w, "waiting", f"Ждёт, повторю: {e}", level="warn"))
                break
            except (RowMismatch, NoTargetRow) as e:
                self.j.set_status(w.serial, J.ERROR, error=str(e), attempt=True)
                outs.append(self._out(w, "error", str(e), level="error"))
                break
            except Exception as e:  # любая неожиданность: безопасно остановиться
                log.exception("Сбой записи %s", w.serial)
                self.j.set_status(w.serial, J.ERROR, error=f"{type(e).__name__}: {e}", attempt=True)
                outs.append(self._out(w, "error", f"{type(e).__name__}: {e}", level="error"))
                break
            self.j.set_status(w.serial, J.WRITTEN, attempt=True, sheet=res.sheet, row=res.row)
            msg = "Записано: " + res.describe()
            if res.backup:
                msg += f" | копия файла: {res.backup}"
            for wn in res.warnings:
                self._event("warn", wn, w.serial)
            outs.append(self._out(w, "written", msg, row=res.row))
        return outs

    # ---------- решения оператора ----------
    def resolve(self, serial: str, action: str) -> None:
        """action: retry (ещё раз), confirm (подтвердить отклонение), skip (пропустить)."""
        st = self.j.status(serial)
        if st is None:
            raise KeyError(serial)
        if action in ("retry", "confirm"):
            if st not in J.BLOCKING + (J.WAITING,):
                raise ValueError(f"{serial}: статус {st}, повторять нечего")
            self.j.set_status(serial, J.RECEIVED)
            self._event("info", f"Оператор: {action} для {serial}", serial)
        elif action == "skip":
            if st == J.WRITTEN:
                raise ValueError(f"{serial} уже записано, пропускать нельзя")
            self.j.set_status(serial, J.SKIPPED, error="пропущено оператором")
            self._event("warn", f"Оператор пропустил {serial}. Проверьте строку в Excel вручную.", serial)
        else:
            raise ValueError(action)

    # ---------- исправление записанной пачки ----------
    def amend(self, serial: str, new_kg: float, new_sheets: int) -> Outcome:
        """Изменить вес и число листов уже записанной в Excel пачки.

        ValueError: нельзя править (не записана, вес вне диапазона, сухой прогон).
        ExcelError (в т.ч. ExcelUnavailable, RowMismatch): Excel не изменён, журнал тоже."""
        rec = self.j.get(serial)
        if rec is None:
            raise KeyError(serial)
        if rec["status"] != J.WRITTEN or not rec["excel_row"]:
            raise ValueError("Править можно только пачку, уже записанную в Excel.")
        c = self.cfg
        if not (c.net_min_kg <= new_kg <= c.net_max_kg):
            raise ValueError(f"Вес {new_kg:g} кг вне допустимого диапазона {c.net_min_kg:g} до {c.net_max_kg:g}")
        if new_sheets < 1:
            raise ValueError("Число листов должно быть больше нуля")
        old_kg, old_sheets = float(rec["net_kg"]), int(rec["sheets"])
        w = Weighing.from_json(rec["payload"])
        if abs(new_kg - old_kg) < 1e-9 and new_sheets == old_sheets:
            return Outcome(serial, "unchanged", "Значения не изменились.", rec["excel_row"])
        if c.dry_run:
            raise ValueError("Включён сухой прогон: в Excel ничего не пишется. Выключите его в настройках.")
        backup = self.backend.amend(int(rec["excel_row"]), w.day, w.pack_no, old_kg, old_sheets,
                                    float(new_kg), int(new_sheets))
        self.j.amend(serial, new_kg, new_sheets)
        msg = (f"Исправлено: пачка {w.pack_no}, строка {rec['excel_row']}: "
               f"вес {old_kg:g} → {new_kg:g} кг, листов {old_sheets} → {new_sheets}")
        if backup:
            msg += f" | копия файла: {backup}"
        self._event("warn", msg, serial)
        return Outcome(serial, "amended", msg, rec["excel_row"])

    # ---------- сводка ----------
    def stats(self, day) -> dict:
        s = self.j.day_stats(day)
        s["expected"] = self.cfg.packs_per_day
        s["done"] = s["count"] >= self.cfg.packs_per_day > 0
        return s

    # ---------- внутреннее ----------
    def _validate(self, w: Weighing) -> str | None:
        c = self.cfg
        if not w.serial:
            return "Нет номера 流水号"
        if w.pack_no < 1:
            return f"Некорректный номер пачки: {w.pack_no}"
        if w.sheets < 1:
            return f"Некорректное число листов: {w.sheets}"
        if not (c.net_min_kg <= w.net_kg <= c.net_max_kg):
            return f"Вес {w.net_kg} кг вне допустимого диапазона {c.net_min_kg:g} до {c.net_max_kg:g}"
        return None

    def _prev_time(self, w: Weighing):
        if w.weighed_at is None:
            return None
        return self.j.prev_weighed_at(w.serial, w.weighed_at)

    def _interval(self, w: Weighing, prev) -> str | None:
        """Слишком быстро после прошлого взвешивания: груз мог качаться."""
        n = self.cfg.min_interval_sec
        if n <= 0 or w.weighed_at is None or prev is None:
            return None
        gap = (w.weighed_at - prev).total_seconds()
        if 0 <= gap < n:
            return (f"С прошлого взвешивания прошло {gap:.0f} с (минимум {n} с). "
                    "Груз мог качаться, проверьте вес. Подтвердите запись.")
        return None

    def _deviation(self, w: Weighing, weights: list) -> str | None:
        c = self.cfg
        if len(weights) < c.deviation_min_count:
            return None
        ref = statistics.median(weights)   # медиана, чтобы один выброс не сдвигал сравнение
        if ref <= 0:
            return None
        pct = abs(w.net_kg - ref) / ref * 100
        if pct > c.deviation_warn_pct:
            return (f"Вес {w.net_kg:g} кг отличается от обычного за день "
                    f"({ref:.0f} кг) на {pct:.1f}%. Подтвердите запись.")
        return None

    def _event(self, level: str, msg: str, serial: str | None = None) -> None:
        self.j.event(level, msg, serial)
        getattr(log, {"warn": "warning"}.get(level, level), log.info)(msg)

    def _out(self, w: Weighing, status: str, message: str, row: int | None = None,
             level: str = "info", journal: bool = True) -> Outcome:
        if journal:
            self._event(level, message, w.serial)
        else:
            log.info("[%s] %s: %s", status, w.serial, message)
        return Outcome(w.serial, status, message, row)
