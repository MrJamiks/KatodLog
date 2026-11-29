"""Источники взвешиваний. Всё, что даёт Weighing, подключается здесь.

DemoSource (имитация для проверки дома), NullSource (ничего, остаётся ручной ввод)
и ChineseSqliteSource (sources_chinese.py: файл Data китайской программы).
"""
from __future__ import annotations

import random
from datetime import date, datetime, timedelta

from .config import Config
from .excel_sheet import ExcelError, peek_next, to_date, to_int
from .models import Weighing

DEMO_KINDS = {
    "normal": "Обычная пачка (по следующей строке Excel)",
    "outlier": "Вес с сильным отклонением",
    "duplicate": "Повтор последней (дубликат 流水号)",
    "fast": "Слишком быстро (через 10 с после прошлой)",
    "wrongpack": "Неверный номер пачки",
    "lowweight": "Нереальный вес (120 кг)",
}


class NullSource:
    kind = "none"

    def status(self) -> tuple[str, str]:
        return "off", "Источник не подключён. Доступен ручной ввод."

    def poll(self) -> list[Weighing]:
        return []


class DemoSource:
    kind = "demo"

    def __init__(self, cfg: Config):
        self.cfg = cfg
        self.counter = 0
        self.last: Weighing | None = None
        self.rng = random.Random()
        self.clock = datetime.now()   # время демо идёт своим ходом: +45 с на пачку

    def status(self) -> tuple[str, str]:
        return "warn", "Тестовый режим: взвешивания имитируются кнопкой «Демо»"

    def poll(self) -> list[Weighing]:
        return []

    def make(self, kind: str = "normal") -> Weighing:
        if kind == "duplicate" and self.last is not None:
            return self.last
        day, pack, sheets = date.today(), (self.counter % 12) + 1, 22
        try:
            r = peek_next(self.cfg)
        except ExcelError:
            r = None
        if r is not None:
            day = to_date(r.a) or day
            pack = to_int(r.b) or pack
            sheets = to_int(r.d) or sheets
        elif self.last is not None:
            day, pack = self.last.day, self.last.pack_no + 1
            sheets = 23 if pack % 2 == 0 else 22
        kg = round(self.rng.gauss(2740, 60))
        if kind == "outlier":
            kg = 3500
        elif kind == "lowweight":
            kg = 120
        elif kind == "wrongpack":
            pack += 3
        self.counter += 1
        self.clock += timedelta(seconds=10 if kind == "fast" else 45)
        now = self.clock
        w = Weighing(serial=f"DEMO{day:%Y%m%d}{self.counter:04d}", day=day, pack_no=pack,
                     sheets=sheets, net_kg=float(kg), weighed_at=now,
                     batch=f"{day:%Y%m%d}", product="DEMO", operator="demo")
        self.last = w
        return w


def make_source(cfg: Config, journal=None):
    if cfg.source_kind == "demo":
        return DemoSource(cfg)
    if cfg.source_kind == "chinese":
        from .sources_chinese import ChineseSqliteSource
        return ChineseSqliteSource(cfg, journal)
    return NullSource()
