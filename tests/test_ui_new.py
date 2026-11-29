"""История, исправление пачки из окна и переключение языков."""
import os
from datetime import date

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
from PySide6.QtWidgets import QApplication  # noqa: E402

from conftest import SHEET, make_xlsx  # noqa: E402
from katodlog import i18n  # noqa: E402
from katodlog.config import Config  # noqa: E402
from katodlog.journal import Journal  # noqa: E402
from katodlog.ui.main_window import MainWindow  # noqa: E402
from katodlog.ui.theme import QSS  # noqa: E402

D = date(2026, 11, 19)


@pytest.fixture(autouse=True)
def _ru():
    i18n.set_lang("ru")
    yield
    i18n.set_lang("ru")


@pytest.fixture(scope="module")
def app():
    a = QApplication.instance() or QApplication([])
    a.setStyleSheet(QSS)
    return a


def make_win(tmp_path, app, **kw):
    x = make_xlsx(tmp_path / "x.xlsx", days=((D, 12, None),))
    cfg = Config(excel_path=str(x), sheet_name=SHEET, dry_run=False, source_kind="demo", **kw)
    cfg.base_dir = tmp_path
    w = MainWindow(cfg, tmp_path / "config.json", Journal(cfg.journal_path))
    w.allow_demo_write = True
    w.apply_config()
    return w, x


def test_history_lists_day_by_hour_and_minute(tmp_path, app):
    w, _ = make_win(tmp_path, app)
    for _ in range(3):
        w.on_demo("normal")
    w.show_page(1)
    h = w.history
    h.day = D
    h.refresh()
    t = h.table
    texts = [t.item(r, 0).text() for r in range(t.rowCount()) if t.item(r, 0)]
    assert any("шт." in x for x in texts)                    # заголовок часа
    assert sum(1 for x in texts if x.count(":") == 2) == 3    # три взвешивания с временем
    assert "2026-11-19" in w.journal.days_with_records()
    assert "3 пачек" in h.day_summary.text()


def test_history_filters_and_search(tmp_path, app):
    w, _ = make_win(tmp_path, app)
    for _ in range(3):
        w.on_demo("normal")
    h = w.history
    h.day = D
    h.search.setText("2")
    rows = h._rows()
    assert len(rows) == 1 and rows[0]["pack_no"] == 2
    h.search.setText("")
    h.status.setCurrentIndex(2)           # проблемные
    assert h._rows() == []


def test_history_csv(tmp_path, app, monkeypatch):
    w, _ = make_win(tmp_path, app)
    w.on_demo("normal")
    out = tmp_path / "h.csv"
    from PySide6.QtWidgets import QFileDialog
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(out), ""))
    w.history._export()
    txt = out.read_text(encoding="utf-8-sig")
    assert txt.splitlines()[0].startswith("day;time;pack") and "DEMO" in txt


def test_edit_from_window(tmp_path, app, monkeypatch):
    from openpyxl import load_workbook

    from katodlog.ui import main_window as mw

    w, x = make_win(tmp_path, app)
    w.on_demo("normal")
    serial = w.journal.recent(1)[0]["serial"]
    rec = w.journal.get(serial)

    class FakeDlg:
        new_kg, new_sheets = 2999.0, 23

        def __init__(self, *a, **k):
            pass

        def exec(self):
            return True
    monkeypatch.setattr(mw, "EditDialog", FakeDlg)
    w.on_edit(serial)
    ws = load_workbook(x)[SHEET]
    assert ws.cell(rec["excel_row"], 3).value == 2999 and ws.cell(rec["excel_row"], 4).value == 23
    assert w.journal.get(serial)["net_kg"] == 2999


def test_edit_button_only_for_written(tmp_path, app):
    w, _ = make_win(tmp_path, app)
    w.on_demo("normal")
    h = w.history
    h.day = D
    h.refresh()
    first = next(r for r in range(h.table.rowCount()) if h.table.item(r, 0).data(0x100))
    h.table.selectRow(first)
    assert h.btn_edit.isEnabled()


@pytest.mark.parametrize("lang,word", [("en", "Settings"), ("zh", "设置"), ("ru", "Настройки")])
def test_language_switch_rebuilds_window(tmp_path, app, lang, word):
    w, _ = make_win(tmp_path, app)
    w.cfg.language = lang
    i18n.set_lang(lang)
    w.rebuild()
    assert word in w.btn_settings.text()
    assert w.nav_hist.text().strip().endswith(i18n.t("history"))
    w.on_demo("normal")          # окно живое после пересборки
    assert w.table.rowCount() == 1


def test_all_texts_have_three_languages():
    for k, v in i18n.S.items():
        assert len(v) == 3 and all(x.strip() for x in v), k
        # одинаковые поля подстановки во всех языках
        import re
        fields = [set(re.findall(r"{(\w+)}", x)) for x in v]
        assert fields[0] == fields[1] == fields[2], k
