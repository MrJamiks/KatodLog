"""Автозаполнение A/B/D и исправление уже записанной пачки."""
from datetime import date

import pytest
from openpyxl import load_workbook

from conftest import SHEET, make_xlsx, weighing
from katodlog import journal as J
from katodlog.config import Config
from katodlog.engine import Engine
from katodlog.excel_sheet import (ExcelError, ExcelUnavailable, RowMismatch,
                                      XlsxFileBackend, sheets_rule)
from katodlog.journal import Journal
from katodlog.xlsx_patch import patch_sheet_xml  # noqa: F401

D18, D19 = date(2026, 11, 18), date(2026, 11, 19)


def setup(tmp_path, filled=2, **kw):
    p = make_xlsx(tmp_path / "x.xlsx", days=((D18, filled, None),), filled=filled)
    cfg = Config(excel_path=str(p), sheet_name=SHEET, dry_run=False, **kw)
    cfg.base_dir = tmp_path
    return p, cfg, XlsxFileBackend(cfg)


def vals(p, row):
    ws = load_workbook(p)[SHEET]
    return [ws.cell(row, c).value for c in (1, 2, 3, 4)]


def test_sheets_rule():
    assert [sheets_rule(i) for i in (1, 2, 3, 4)] == [22, 23, 22, 23]


def test_creates_row_after_last_with_date_pack_sheets(tmp_path):
    p, cfg, be = setup(tmp_path)
    res = be.write(weighing(pack=3, sheets=22, kg=2750, day=D18))
    assert res.row == 4 and len(res.filled) == 3
    a, b, c, d = vals(p, 4)
    assert (b, c, d) == (3, 2750, 22) and a.date() == D18
    assert vals(p, 3)[2] == 2701                       # соседнюю не тронули
    ws = load_workbook(p)[SHEET]
    assert ws["C4"].fill.fgColor.rgb == ws["C3"].fill.fgColor.rgb   # стиль скопирован сверху
    assert ws["F2"].value == "=SUM(C2:C4)"             # формулы целы


def test_new_day_starts_from_pack_one(tmp_path):
    p, cfg, be = setup(tmp_path)
    with pytest.raises(RowMismatch):
        be.write(weighing(pack=3, day=D19))            # новый день, а пачка 3
    res = be.write(weighing(pack=1, sheets=22, day=D19))
    assert vals(p, res.row)[0].date() == D19 and vals(p, res.row)[1] == 1


def test_wrong_pack_in_empty_row_refused(tmp_path):
    p, cfg, be = setup(tmp_path)
    with pytest.raises(RowMismatch):
        be.write(weighing(pack=5, day=D18))
    assert vals(p, 4) == [None, None, None, None]


def test_partly_empty_row_real_file_case(tmp_path):
    """Как в настоящем файле: строка есть, B пустая, D=22, дата стоит."""
    p, cfg, be = setup(tmp_path, filled=2)
    wb = load_workbook(p)
    ws = wb[SHEET]
    ws["A4"], ws["D4"] = ws["A3"].value, 22
    wb.save(p)
    res = be.write(weighing(pack=3, sheets=22, day=D18))
    assert res.row == 4 and [f.split()[0] for f in res.filled] == ["B"]
    assert vals(p, 4)[1:] == [3, 2726, 22]


def test_auto_off_keeps_old_strict_behavior(tmp_path):
    p, cfg, be = setup(tmp_path, auto_fill_cells=False)
    with pytest.raises(ExcelError):
        be.write(weighing(pack=3, day=D18))


def test_amend_weight_and_sheets(tmp_path):
    p, cfg, be = setup(tmp_path)
    be.write(weighing(pack=3, sheets=22, kg=2750, day=D18))
    bak = be.amend(4, D18, 3, 2750, 22, 2790, 23)
    assert bak and vals(p, 4)[1:] == [3, 2790, 23]
    assert vals(p, 3)[2] == 2701 and vals(p, 2)[2] == 2700


def test_amend_refuses_if_changed_by_hand(tmp_path):
    p, cfg, be = setup(tmp_path)
    be.write(weighing(pack=3, sheets=22, kg=2750, day=D18))
    wb = load_workbook(p)
    wb[SHEET]["C4"] = 9999
    wb.save(p)
    with pytest.raises(RowMismatch):
        be.amend(4, D18, 3, 2750, 22, 2790, 22)
    assert vals(p, 4)[2] == 9999


def test_amend_refuses_formula(tmp_path):
    p, cfg, be = setup(tmp_path)
    wb = load_workbook(p)
    wb[SHEET]["C3"] = "=2700+1"
    wb.save(p)
    with pytest.raises(ExcelError):
        be.amend(3, D18, 2, 2701, 23, 2800, 23)


def test_amend_locked_file(tmp_path):
    p, cfg, be = setup(tmp_path)
    be.write(weighing(pack=3, kg=2750, day=D18))
    (tmp_path / "~$x.xlsx").write_text("lock")
    with pytest.raises(ExcelUnavailable):
        be.amend(4, D18, 3, 2750, 22, 2790, 22)


def test_engine_amend_updates_journal_and_events(tmp_path):
    p, cfg, be = setup(tmp_path)
    j = Journal(tmp_path / "j.db")
    e = Engine(cfg, j, be)
    o = e.submit(weighing(pack=3, sheets=22, kg=2750, day=D18, serial="S3"))
    assert o.status == "written"
    o2 = e.amend("S3", 2790, 23)
    assert o2.status == "amended"
    r = j.get("S3")
    assert (r["net_kg"], r["sheets"]) == (2790, 23)
    assert "2790" in r["payload"]
    assert any("2750" in ev["message"] and "2790" in ev["message"] for ev in j.events(5))
    assert vals(p, 4)[1:] == [3, 2790, 23]
    assert j.day_stats(D18)["total_kg"] == 2790


def test_engine_amend_rules(tmp_path):
    p, cfg, be = setup(tmp_path)
    j = Journal(tmp_path / "j.db")
    e = Engine(cfg, j, be)
    e.submit(weighing(pack=3, kg=2750, day=D18, serial="S3"))
    with pytest.raises(ValueError):
        e.amend("S3", 100, 22)          # вне диапазона
    with pytest.raises(ValueError):
        e.amend("S3", 2800, 0)
    with pytest.raises(KeyError):
        e.amend("nope", 2800, 22)
    assert e.amend("S3", 2750, 22).status == "unchanged"
    j.add(weighing(pack=4, serial="Q4", day=D18), J.WAITING)
    with pytest.raises(ValueError):
        e.amend("Q4", 2800, 23)          # ещё не записано в Excel
