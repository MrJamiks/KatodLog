import os
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from conftest import SHEET, make_xlsx
from katodlog import printing
from katodlog.config import Config
from katodlog.excel_sheet import XlsxFileBackend
from katodlog.engine import Engine
from katodlog.journal import Journal
from katodlog.report import build_report
from katodlog.selfcheck import check_excel, check_printer, run_checks
from katodlog.sources import DemoSource, NullSource


@pytest.fixture
def cfg2(tmp_path):
    x = make_xlsx(tmp_path / "journal.xlsx", days=((date(2026, 11, 19), 12, None),))
    c = Config(excel_path=str(x), sheet_name=SHEET, dry_run=False, packs_per_day=12, source_kind="demo")
    c.base_dir = tmp_path
    return c


def test_demo_source_follows_excel_rows(cfg2):
    src = DemoSource(cfg2)
    eng = Engine(cfg2, Journal(cfg2.journal_path), XlsxFileBackend(cfg2))
    for i in range(1, 6):
        w = src.make("normal")
        assert w.pack_no == i
        assert eng.submit(w).status == "written"
    ws = load_workbook(cfg2.excel_path)[SHEET]
    assert all(ws.cell(r, 3).value for r in range(2, 7)) and ws["C7"].value is None


def test_demo_special_kinds(cfg2):
    src = DemoSource(cfg2)
    eng = Engine(cfg2, Journal(cfg2.journal_path), XlsxFileBackend(cfg2))
    w = src.make("normal")
    assert eng.submit(w).status == "written"
    assert eng.submit(src.make("duplicate")).status == "duplicate"
    assert eng.submit(src.make("lowweight")).status == "error"      # нереальный вес
    eng.resolve(next(iter(eng.j.recent(1)))["serial"], "skip")
    assert eng.submit(src.make("wrongpack")).status == "error"      # пачка не по порядку


def test_demo_fast_kind_is_too_fast(cfg2):
    src = DemoSource(cfg2)
    eng = Engine(cfg2, Journal(cfg2.journal_path), XlsxFileBackend(cfg2))
    assert eng.submit(src.make("normal")).status == "written"
    assert eng.submit(src.make("fast")).status == "confirm"


def test_null_source():
    assert NullSource().poll() == [] and NullSource().status()[0] == "off"


def test_selfcheck_excel_states(cfg2):
    c = check_excel(cfg2)
    assert c.state == "ok" and "строка 2" in c.text and "пачка 1" in c.text
    (Path(cfg2.excel_path).parent / ("~$" + Path(cfg2.excel_path).name)).write_bytes(b"x")
    assert check_excel(cfg2).state == "warn"
    cfg2.sheet_name = "нет"
    assert check_excel(cfg2).state == "err"
    cfg2.excel_path = ""
    assert check_excel(cfg2).state == "err"


def test_selfcheck_printer_without_windows():
    c = Config()
    if not printing.available():
        assert check_printer(c).state == "off"


def test_report_contains_everything(cfg2):
    j = Journal(cfg2.journal_path)
    eng = Engine(cfg2, j, XlsxFileBackend(cfg2))
    eng.submit(DemoSource(cfg2).make("normal"))
    p = build_report(cfg2, j, run_checks(cfg2, NullSource()), None)
    t = p.read_text(encoding="utf-8")
    for s in ("Самопроверка", "Настройки", "Последние взвешивания", "События", "DEMO20261119"):
        assert s in t


def _fake_win32print(monkeypatch, exc):
    import sys
    import types
    m = types.ModuleType("win32print")
    m.PRINTER_ENUM_LOCAL, m.PRINTER_ENUM_CONNECTIONS = 2, 4

    def boom(flags):
        raise exc
    m.EnumPrinters = boom
    monkeypatch.setitem(sys.modules, "win32print", m)


def test_spooler_down_error_1722_does_not_crash(monkeypatch):
    _fake_win32print(monkeypatch, Exception(1722, "EnumPrinters", "The RPC server is unavailable."))
    names, err = printing.list_printers_safe()
    assert names == [] and "1722" in err and "Print Spooler" in err
    c = Config(printer_name="ZT211")
    chk = check_printer(c)
    assert chk.state == "warn" and "1722" in chk.text


def test_settings_dialog_opens_when_spooler_down(monkeypatch, cfg2):
    _fake_win32print(monkeypatch, Exception(1722, "EnumPrinters", "The RPC server is unavailable."))
    _gui()
    from katodlog.ui.dialogs import SettingsDialog
    d = SettingsDialog(cfg2)
    assert d.printer.count() == 1 and d.printer_err.text()


def test_zpl_test_label():
    z = printing.test_label_zpl(Config(label_width_mm=60, label_height_mm=40), "ZDesigner ZT211")
    s = z.decode()
    assert s.startswith("^XA") and s.endswith("^XZ") and "^PW480" in s and "^LL320" in s


# ---------- окно (без экрана) ----------

def _gui():
    pytest.importorskip("PySide6")
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from katodlog.ui.theme import QSS
    app = QApplication.instance() or QApplication([])
    app.setStyleSheet(QSS)
    return app


def test_window_demo_is_always_dry_unless_allowed(cfg2):
    app = _gui()
    from katodlog.ui.main_window import MainWindow
    before = Path(cfg2.excel_path).read_bytes()
    w = MainWindow(cfg2, cfg2.base_dir / "config.json", Journal(cfg2.journal_path))
    assert w.ecfg.dry_run is True                       # демо без разрешения не пишет
    w.on_demo("normal")
    assert Path(cfg2.excel_path).read_bytes() == before
    assert "СУХОЙ" in w.badge_mode.text()
    w.close()


def test_window_full_flow(cfg2):
    app = _gui()
    from katodlog.ui.main_window import MainWindow
    w = MainWindow(cfg2, cfg2.base_dir / "config.json", Journal(cfg2.journal_path))
    w.allow_demo_write = True
    w.apply_config()
    w.source.rng.seed(1)
    assert w.ecfg.dry_run is False
    for _ in range(4):
        w.on_demo("normal")
    assert w.day_count.text().startswith("4 из 12")
    assert w.table.rowCount() == 4
    w.on_demo("outlier")
    assert w.issue.isVisibleTo(w) and w.btn_confirm.isVisibleTo(w)
    w._resolve("confirm")
    assert not w.issue.isVisibleTo(w) and w.day_count.text().startswith("5 из 12")
    w.on_demo("wrongpack")
    assert w.issue.isVisibleTo(w) and w.btn_retry.isVisibleTo(w)
    w.close()


def test_window_pause_countdown(cfg2):
    app = _gui()
    from katodlog.ui.main_window import MainWindow
    w = MainWindow(cfg2, cfg2.base_dir / "config.json", Journal(cfg2.journal_path))
    assert w.pause.text() == ""
    w.on_demo("normal")
    w._update_pause()
    assert "не раньше чем через" in w.pause.text()
    w.last_accept_mono -= 31
    w._update_pause()
    assert "Можно взвешивать" in w.pause.text()
    w.close()


def test_window_day_complete_banner(cfg2):
    app = _gui()
    from katodlog.ui.main_window import MainWindow
    cfg2.packs_per_day = 3
    w = MainWindow(cfg2, cfg2.base_dir / "config.json", Journal(cfg2.journal_path))
    w.allow_demo_write = True
    w.apply_config()
    for _ in range(3):
        w.on_demo("normal")
    assert "День завершён" in w.banner.text()
    w.close()


def test_window_report_button_creates_file(cfg2, monkeypatch):
    app = _gui()
    from PySide6.QtWidgets import QMessageBox
    from katodlog.ui.main_window import MainWindow
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)
    w = MainWindow(cfg2, cfg2.base_dir / "config.json", Journal(cfg2.journal_path))
    w.on_report()
    assert list((cfg2.base_dir / "data" / "reports").glob("report_*.txt"))
    w.close()
