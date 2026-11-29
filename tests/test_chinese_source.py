import sqlite3
from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import load_workbook

from conftest import SHEET, make_xlsx
from katodlog.config import Config
from katodlog.engine import Engine
from katodlog.excel_sheet import XlsxFileBackend
from katodlog.journal import Journal
from katodlog.sources import make_source
from katodlog.sources_chinese import (ChineseSqliteSource, detect_mapping, mapping_ok,
                                          row_to_weighing, to_dt)

CN = ["流水号", "货品名称", "牌号", "执行标准", "包装材料", "毛重", "皮重", "净重", "记录批号",
      "扎号", "块号", "称重人", "称重时间"]


def make_db(path: Path, cols=CN, wal=False):
    con = sqlite3.connect(str(path))
    if wal:
        con.execute("PRAGMA journal_mode=WAL")
        con.execute("PRAGMA wal_autocheckpoint=0")
    con.execute("CREATE TABLE records (" + ",".join(f'"{c}"' for c in cols) + ")")
    con.commit()
    return con


def add(con, cols, serial, pack, sheets, net, tm, tare=0):
    vals = {"流水号": serial, "货品名称": "PROD-1", "牌号": "GRADE-1", "执行标准": "STD-1",
            "包装材料": "净重", "毛重": net + tare, "皮重": tare, "净重": net, "记录批号": "202261119",
            "扎号": pack, "块号": sheets, "称重人": "admin", "称重时间": tm}
    con.execute("INSERT INTO records VALUES (" + ",".join("?" * len(cols)) + ")", [vals[c] for c in cols])
    con.commit()


def src_for(tmp_path, db, journal=None, **kw):
    cfg = Config(chinese_db_path=str(db), source_kind="chinese", **kw)
    cfg.base_dir = tmp_path
    s = ChineseSqliteSource(cfg, journal)
    s.POLL_EVERY = 0
    return s


def test_mapping_chinese_and_variants():
    assert mapping_ok(detect_mapping(CN))
    m = detect_mapping(["id", "serial_no", "bundle_no", "block_no", "net_weight", "weigh_time"])
    assert m["serial"] == "serial_no" and m["pack"] == "bundle_no" and m["net"] == "net_weight"
    m = detect_mapping(["流水号", "扎号", "块号", "净重(kg)"])
    assert m["net"] == "净重(kg)" and mapping_ok(m)
    assert not mapping_ok(detect_mapping(["a", "b", "c"]))


def test_baseline_then_new_rows_then_restart(tmp_path):
    db = tmp_path / "Data"
    con = make_db(db)
    add(con, CN, "01202611190001", 1, 22, 2726, "2026-11-19 09:50:00")   # было до запуска
    j = Journal(tmp_path / "j.db")
    s = src_for(tmp_path, db, j)
    assert s.poll() == []                                    # первый запуск: только запоминаем
    assert s.status()[0] == "ok"
    add(con, CN, "01202611190002", 2, 23, 2842, "2026-11-19 09:58:15")
    got = s.poll()
    assert [w.serial for w in got] == ["01202611190002"]
    w = got[0]
    assert (w.day, w.pack_no, w.sheets, w.net_kg) == (date(2026, 11, 19), 2, 23, 2842.0)
    assert w.weighed_at == datetime(2026, 11, 19, 9, 58, 15) and w.operator == "admin"
    s.commit()
    assert s.poll() == []
    # перезапуск программы: продолжает с места остановки, пропущенное за время простоя подхватывает
    add(con, CN, "01202611190003", 3, 22, 2700, "2026-11-19 10:05:00")
    s2 = src_for(tmp_path, db, j)
    assert [w.serial for w in s2.poll()] == ["01202611190003"]


def test_uncommitted_rows_come_again_after_restart(tmp_path):
    db = tmp_path / "Data"
    con = make_db(db)
    j = Journal(tmp_path / "j.db")
    s = src_for(tmp_path, db, j)
    s.poll()
    add(con, CN, "01202611190001", 1, 22, 2726, "2026-11-19 09:50:00")
    assert len(s.poll()) == 1                                # получили, но commit не вызван (сбой)
    s2 = src_for(tmp_path, db, j)
    assert len(s2.poll()) == 1                               # придёт снова; дубль отсеет журнал


def test_wal_rows_are_visible(tmp_path):
    db = tmp_path / "Data"
    con = make_db(db, wal=True)
    s = src_for(tmp_path, db)
    s.poll()
    add(con, CN, "01202611190001", 1, 22, 2726, "2026-11-19 09:50:00")
    assert (tmp_path / "Data-wal").exists() and (tmp_path / "Data-wal").stat().st_size > 0
    assert len(s.poll()) == 1
    con.close()


def test_not_sqlite_file(tmp_path):
    db = tmp_path / "Data"
    db.write_bytes(bytes(range(256)) * 20)
    s = src_for(tmp_path, db)
    assert s.poll() == []
    st, text = s.status()
    assert st == "err" and "probe_data" in text


def test_missing_file_then_appears(tmp_path):
    db = tmp_path / "Data"
    s = src_for(tmp_path, db)
    s.poll()
    assert s.status()[0] == "err" and "не найден" in s.status()[1]
    make_db(db)
    s.poll()
    assert s.status()[0] == "ok"


def test_unknown_columns_error_and_override(tmp_path):
    db = tmp_path / "Data"
    cols = ["c1", "c2", "c3", "c4"]
    con = make_db(db, cols=cols)
    con.execute("INSERT INTO records VALUES ('01202611190001', 1, 22, 2726)")
    con.commit()
    s = src_for(tmp_path, db)
    s.poll()
    st, text = s.status()
    assert st == "err" and "probe_data" in text
    s2 = src_for(tmp_path, db, chinese_columns={"serial": "c1", "pack": "c2", "sheets": "c3", "net": "c4"})
    s2.poll()
    assert s2.status()[0] == "ok"
    con.execute("INSERT INTO records VALUES ('01202611190002', 2, 23, 2842)")
    con.commit()
    got = s2.poll()
    assert got and got[0].net_kg == 2842.0 and got[0].day == date(2026, 11, 19)


def test_row_parsing_variants():
    m = detect_mapping(["流水号", "扎号", "块号", "毛重", "皮重", "称重时间"])
    w = row_to_weighing({"流水号": "01202611190004", "扎号": "04", "块号": 23.0, "毛重": 2800, "皮重": 40,
                         "称重时间": 46345.5}, m)
    assert w.net_kg == 2760 and w.pack_no == 4 and w.sheets == 23 and w.day == date(2026, 11, 19)
    assert to_dt("2026/11/19 09:58:15") == datetime(2026, 11, 19, 9, 58, 15)
    assert to_dt(1763546295).year == 2025
    m2 = detect_mapping(["流水号", "扎号", "块号", "净重"])
    assert row_to_weighing({"流水号": "01202611190004", "扎号": 4, "块号": 22, "净重": 2.726}, m2, 1000).net_kg == 2726


def test_bad_row_skipped_others_pass(tmp_path):
    db = tmp_path / "Data"
    con = make_db(db)
    s = src_for(tmp_path, db)
    s.poll()
    add(con, CN, "01202611190001", "abc", 22, 2726, "2026-11-19 09:50:00")   # пачка не число
    add(con, CN, "01202611190002", 2, 23, 2842, "2026-11-19 09:58:15")
    assert [w.serial for w in s.poll()] == ["01202611190002"]


def test_start_mode_today_takes_only_todays_rows(tmp_path):
    db = tmp_path / "Data"
    con = make_db(db)
    today = date.today()
    ds = f"{today:%Y%m%d}"
    add(con, CN, "01202511010001", 1, 22, 2700, "2025-11-01 09:00:00")        # старое, не берём
    add(con, CN, f"01{ds}0001", 1, 22, 2726, f"{today} 08:00:00")
    add(con, CN, f"01{ds}0002", 2, 23, 2842, f"{today} 09:00:00")
    s = src_for(tmp_path, db, chinese_start_mode="today")
    assert [w.serial for w in s.poll()] == [f"01{ds}0001", f"01{ds}0002"]
    # режим по умолчанию («new») те же строки не берёт
    s2 = src_for(tmp_path, db)
    assert s2.poll() == []


def test_file_recreated_rebaselines(tmp_path):
    db = tmp_path / "Data"
    con = make_db(db)
    add(con, CN, "01202611190001", 1, 22, 2726, "2026-11-19 09:50:00")
    add(con, CN, "01202611190002", 2, 23, 2842, "2026-11-19 09:58:00")
    j = Journal(tmp_path / "j.db")
    s = src_for(tmp_path, db, j)
    s.poll()
    con.close()
    db.unlink()
    con = make_db(db)                                        # файл создан заново, строк меньше
    add(con, CN, "01202611200001", 1, 22, 2700, "2026-11-20 08:00:00")
    s.poll()
    add(con, CN, "01202611200002", 2, 23, 2800, "2026-11-20 08:05:00")
    assert [w.serial for w in s.poll()] == ["01202611200002"]


def test_make_source_factory(tmp_path):
    cfg = Config(source_kind="chinese", chinese_db_path=str(tmp_path / "Data"))
    assert make_source(cfg, None).kind == "chinese"


def test_end_to_end_with_engine_and_excel(tmp_path):
    db = tmp_path / "Data"
    con = make_db(db)
    xlsx = make_xlsx(tmp_path / "journal.xlsx", days=((date(2026, 11, 19), 12, None),))
    cfg = Config(excel_path=str(xlsx), sheet_name=SHEET, dry_run=False, source_kind="chinese",
                 chinese_db_path=str(db))
    cfg.base_dir = tmp_path
    j = Journal(cfg.journal_path)
    src = ChineseSqliteSource(cfg, j)
    src.POLL_EVERY = 0
    eng = Engine(cfg, j, XlsxFileBackend(cfg))
    src.poll()                                               # baseline
    weights = [2726, 2842, 2700]
    for i, kg in enumerate(weights, start=1):
        add(con, CN, f"0120261119{i:04d}", i, 22 if i % 2 else 23, kg, f"2026-11-19 09:{i:02d}:00")
    for w in src.poll():
        assert eng.submit(w).status == "written"
    src.commit()
    ws = load_workbook(xlsx)[SHEET]
    assert [ws.cell(r, 3).value for r in (2, 3, 4)] == weights
    # повторный опрос и повторная подача того же ничего не меняют
    assert src.poll() == []
    assert eng.submit(row_to_weighing({"流水号": "012026111900001", "扎号": 1, "块号": 22, "净重": 1},
                                      {"serial": "流水号", "pack": "扎号", "sheets": "块号", "net": "净重"})).status in ("error", "duplicate", "blocked")
