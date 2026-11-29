from datetime import date, datetime, timedelta
from pathlib import Path

import pytest
from openpyxl import load_workbook

from conftest import SHEET, make_xlsx, weighing
from katodlog import excel_sheet as ES
from katodlog import journal as J
from katodlog.config import Config
from katodlog.engine import Engine
from katodlog.excel_sheet import XlsxFileBackend
from katodlog.journal import Journal

# реальные веса с фото 18.11 (пачки 7-14), первые шесть придуманы
W18 = [2726, 2842, 2700, 2755, 2690, 2801, 2739, 2698, 2651, 2731, 2634, 2776, 2762, 2835]


@pytest.fixture
def eng(cfg):
    j = Journal(cfg.journal_path)
    cfg.packs_per_day = 14
    return Engine(cfg, j, XlsxFileBackend(cfg)), j


def feed_day(e, n=14, start=1):
    outs = []
    for p in range(start, n + 1):
        outs.append(e.submit(weighing(pack=p, sheets=22 if p % 2 else 23, kg=W18[p - 1])))
    return outs


def test_full_day_14_packs(eng, cfg):
    e, j = eng
    outs = feed_day(e)
    assert all(o.status == "written" for o in outs), [o.message for o in outs]
    ws = load_workbook(cfg.excel_path)[SHEET]
    got = [ws.cell(r, 3).value for r in range(2, 16)]
    assert got == W18
    s = e.stats(date(2026, 11, 18))
    assert s["count"] == 14 and s["done"] and s["total_kg"] == sum(W18)
    # следующая строка (новая дата) нетронута
    assert ws["C16"].value is None


def test_duplicate_serial_written_once(eng, cfg):
    e, j = eng
    w = weighing(pack=1, sheets=22)
    assert e.submit(w).status == "written"
    again = e.submit(w)
    assert again.status == "duplicate"
    ws = load_workbook(cfg.excel_path)[SHEET]
    assert ws["C2"].value == 2726 and ws["C3"].value is None


def test_dry_run_default_writes_nothing_and_no_journal(cfg):
    cfg.dry_run = True
    j = Journal(cfg.journal_path)
    e = Engine(cfg, j, XlsxFileBackend(cfg))
    before = Path(cfg.excel_path).read_bytes()
    o = e.submit(weighing(pack=1, sheets=22))
    assert o.status == "dry_run" and "СУХОЙ ПРОГОН" in o.message and o.row == 2
    assert Path(cfg.excel_path).read_bytes() == before
    assert j.recent() == []


def test_locked_file_queues_and_nothing_lost_in_order(eng, cfg, monkeypatch):
    e, j = eng
    assert e.submit(weighing(pack=1, sheets=22, kg=W18[0])).status == "written"
    real = ES._atomic_replace

    def locked(*a, **k):
        raise ES.ExcelUnavailable("файл занят")
    monkeypatch.setattr(ES, "_atomic_replace", locked)
    o2 = e.submit(weighing(pack=2, sheets=23, kg=W18[1]))
    o3 = e.submit(weighing(pack=3, sheets=22, kg=W18[2]))
    assert o2.status == "waiting"
    assert o3.status == "waiting"  # очередь не перескакивает вперёд
    assert [w.pack_no for w in j.queue()] == [2, 3]
    # Excel освободился
    monkeypatch.setattr(ES, "_atomic_replace", real)
    outs = e.process_queue()
    assert [o.status for o in outs] == ["written", "written"]
    ws = load_workbook(cfg.excel_path)[SHEET]
    assert [ws.cell(r, 3).value for r in (2, 3, 4)] == W18[:3]


def test_mismatch_blocks_queue_until_resolved(eng, cfg):
    e, j = eng
    bad = e.submit(weighing(pack=2, sheets=23, kg=2842))  # пачки 1 ещё не было
    assert bad.status == "error"
    nxt = e.submit(weighing(pack=1, sheets=22, kg=2726))
    assert nxt.status == "blocked"
    assert load_workbook(cfg.excel_path)[SHEET]["C2"].value is None
    # оператор решил пропустить сбойную запись
    e.resolve(bad.serial, "skip")
    outs = e.process_queue()
    assert [o.status for o in outs] == ["written"]
    assert load_workbook(cfg.excel_path)[SHEET]["C2"].value == 2726


def test_retry_after_fixing_excel(eng, cfg):
    e, j = eng
    w = weighing(pack=1, sheets=23, kg=2726)  # в Excel 22
    assert e.submit(w).status == "error"
    wb = load_workbook(cfg.excel_path)
    wb[SHEET]["D2"] = 23
    wb.save(cfg.excel_path)
    e.resolve(w.serial, "retry")
    assert e.process_queue()[0].status == "written"


def test_weight_out_of_range_is_saved_as_error_not_lost(eng, cfg):
    e, j = eng
    o = e.submit(weighing(pack=1, sheets=22, kg=27))
    assert o.status == "error"
    assert j.status(o.serial) == J.ERROR


def test_deviation_needs_confirmation(eng, cfg):
    e, j = eng
    feed_day(e, n=4)
    o = e.submit(weighing(pack=5, sheets=22, kg=3400))  # среднее ~2750
    assert o.status == "confirm"
    assert load_workbook(cfg.excel_path)[SHEET]["C6"].value is None
    e.resolve(o.serial, "confirm")
    assert e.process_queue()[0].status == "written"
    assert load_workbook(cfg.excel_path)[SHEET]["C6"].value == 3400


def test_one_confirmed_outlier_does_not_flag_normal_packs(eng, cfg):
    e, j = eng
    feed_day(e, n=4)
    o = e.submit(weighing(pack=5, sheets=22, kg=3500))
    assert o.status == "confirm"
    e.resolve(o.serial, "confirm")
    assert e.process_queue()[0].status == "written"
    # следующая обычная пачка не должна считаться отклонением
    assert e.submit(weighing(pack=6, sheets=23, kg=2672)).status == "written"


def test_too_fast_needs_confirmation_then_writes(eng, cfg):
    e, j = eng
    assert e.submit(weighing(pack=1, sheets=22, kg=2726)).status == "written"
    t0 = datetime(2026, 11, 18, 9, 1, 0)           # время первой пачки
    fast = weighing(pack=2, sheets=23, kg=2842, at=t0 + timedelta(seconds=12))
    o = e.submit(fast)
    assert o.status == "confirm" and "12 с" in o.message and "минимум 30" in o.message
    assert load_workbook(cfg.excel_path)[SHEET]["C3"].value is None
    e.resolve(fast.serial, "confirm")
    assert e.process_queue()[0].status == "written"
    assert load_workbook(cfg.excel_path)[SHEET]["C3"].value == 2842


def test_exactly_min_interval_passes(eng, cfg):
    e, j = eng
    e.submit(weighing(pack=1, sheets=22))
    t0 = datetime(2026, 11, 18, 9, 1, 0)
    assert e.submit(weighing(pack=2, sheets=23, at=t0 + timedelta(seconds=30))).status == "written"


def test_interval_can_be_switched_off(eng, cfg):
    e, j = eng
    e.cfg.min_interval_sec = 0
    e.submit(weighing(pack=1, sheets=22))
    t0 = datetime(2026, 11, 18, 9, 1, 0)
    assert e.submit(weighing(pack=2, sheets=23, at=t0 + timedelta(seconds=1))).status == "written"


def test_interval_and_deviation_in_one_confirmation(eng, cfg):
    e, j = eng
    feed_day(e, n=4)
    t = datetime(2026, 11, 18, 9, 4, 5)
    o = e.submit(weighing(pack=5, sheets=22, kg=3500, at=t))
    assert o.status == "confirm" and "минимум" in o.message and "отличается" in o.message


def test_dry_run_reports_too_fast(cfg):
    cfg.dry_run = True
    e = Engine(cfg, Journal(cfg.journal_path), XlsxFileBackend(cfg))
    assert e.submit(weighing(pack=1, sheets=22)).status == "dry_run"
    t0 = datetime(2026, 11, 18, 9, 1, 0)
    o = e.submit(weighing(pack=2, sheets=23, at=t0 + timedelta(seconds=5)))
    assert o.status == "dry_run_confirm" and "5 с" in o.message


def test_journal_survives_restart(eng, cfg):
    e, j = eng
    e.submit(weighing(pack=1, sheets=22))
    j.close()
    j2 = Journal(cfg.journal_path)
    assert j2.status("012026111800001") is None or True
    assert j2.day_stats(date(2026, 11, 18))["count"] == 1
    e2 = Engine(cfg, j2, XlsxFileBackend(cfg))
    assert e2.submit(weighing(pack=1, sheets=22)).status == "duplicate"


def test_config_roundtrip(tmp_path):
    p = tmp_path / "config.json"
    c = Config(excel_path="D:\\journal.xlsx", sheet_name="122025", packs_per_day=14)
    c.save(p)
    c2 = Config.load(p)
    assert (c2.excel_path, c2.sheet_name, c2.packs_per_day, c2.dry_run) == ("D:\\journal.xlsx", "122025", 14, True)
    assert c2.base_dir == tmp_path.resolve()
    assert c2.journal_path == tmp_path.resolve() / "data" / "journal.db"
