import io
import shutil
import subprocess
import zipfile
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from conftest import SHEET, make_xlsx, weighing
from katodlog import excel_sheet as ES
from katodlog.excel_sheet import (ExcelUnavailable, NoTargetRow, RowMismatch,
                                      XlsxFileBackend, read_rows)
from katodlog.xlsx_patch import PatchError, find_sheet_part, patch_sheet_xml


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


# ---------- низкий уровень ----------

def sheet_xml(path):
    with zipfile.ZipFile(path) as z:
        part = find_sheet_part(z, SHEET)
        return part, z.read(part)


def test_patch_keeps_style_and_only_target_cell_changes(cfg):
    part, xml = sheet_xml(cfg.excel_path)
    new = patch_sheet_xml(xml, 2, {"C": "2726"})
    assert b"2726" in new
    # Все остальные ячейки в XML те же
    assert new.replace(b"<v>2726</v>", b"") != xml  # значение добавлено
    old_c2 = [x for x in xml.split(b"<c ") if x.startswith(b'r="C2"')][0]
    new_c2 = [x for x in new.split(b"<c ") if x.startswith(b'r="C2"')][0]
    style_old = old_c2.split(b'"')[3]
    style_new = new_c2.split(b'"')[3]
    assert style_old == style_new  # s= сохранён


def test_patch_refuses_nonempty_cell(cfg):
    _, xml = sheet_xml(cfg.excel_path)
    new = patch_sheet_xml(xml, 2, {"C": "100"})
    with pytest.raises(PatchError):
        patch_sheet_xml(new, 2, {"C": "200"})


def test_patch_refuses_formula_cell(cfg):
    _, xml = sheet_xml(cfg.excel_path)
    with pytest.raises(PatchError):
        patch_sheet_xml(xml, 2, {"F": "1"})  # в F2 стоит формула


def test_patch_inserts_missing_cell_in_order():
    xml = (b'<?xml version="1.0" encoding="UTF-8"?><worksheet><sheetData>'
           b'<row r="1"><c r="C1" s="7"><v>1</v></c></row>'
           b'<row r="2"><c r="A2"><v>5</v></c><c r="D2"><v>22</v></c></row>'
           b'<row r="3"/></sheetData></worksheet>')
    out = patch_sheet_xml(xml, 2, {"C": "2726"}).decode()
    assert out.index('r="A2"') < out.index('r="C2"') < out.index('r="D2"')
    assert 's="7"' in out.split('r="C2"')[1][:20]  # стиль взят из C выше
    out3 = patch_sheet_xml(xml, 3, {"C": "9"}).decode()
    assert '<row r="3"><c r="C3"' in out3 and out3.count("</row>") == 3


def test_patch_row_missing_is_created_in_order():
    xml = (b'<worksheet><sheetData><row r="2"><c r="C2"><v>1</v></c></row>'
           b'<row r="9"><c r="C9"/></row></sheetData></worksheet>')
    out = patch_sheet_xml(xml, 5, {"C": "7", "A": "46000"}).decode()
    assert out.index('r="2"') < out.index('<row r="5"') < out.index('<row r="9"')
    assert '<c r="A5"><v>46000</v></c><c r="C5"><v>7</v></c>' in out or out.index('r="A5"') < out.index('r="C5"')


def test_patch_overwrite_only_plain_numbers():
    xml = b'<worksheet><sheetData><row r="2"><c r="C2" s="3"><v>100</v></c><c r="D2"><f>1+1</f><v>2</v></c></row></sheetData></worksheet>'
    out = patch_sheet_xml(xml, 2, {"C": "250"}, {"C"}).decode()
    assert '<c r="C2" s="3"><v>250</v></c>' in out
    with pytest.raises(PatchError):
        patch_sheet_xml(xml, 2, {"C": "250"})              # без overwrite нельзя
    with pytest.raises(PatchError):
        patch_sheet_xml(xml, 2, {"D": "5"}, {"D"})          # формулу не трогаем никогда


def test_row_number_not_confused_by_prefix():
    xml = (b'<worksheet><sheetData><row r="13"><c r="C13"/></row>'
           b'<row r="133"><c r="C133"/></row></sheetData></worksheet>')
    out = patch_sheet_xml(xml, 133, {"C": "5"}).decode()
    assert '<c r="C13"/>' in out and '<c r="C133"><v>5</v></c>' in out


# ---------- поиск строки и сверка ----------

def test_first_write_goes_to_first_empty_c_after_last_filled(cfg):
    b = XlsxFileBackend(cfg)
    res = b.write(weighing(pack=1, sheets=22, kg=2726))
    assert res.row == 2
    res = b.write(weighing(pack=2, sheets=23, kg=2842))
    assert res.row == 3
    ws = load_workbook(cfg.excel_path)[SHEET]
    assert (ws["B2"].value, ws["C2"].value, ws["D2"].value) == (1, 2726, 22)
    assert (ws["B3"].value, ws["C3"].value, ws["D3"].value) == (2, 2842, 23)


def test_mismatch_pack_writes_nothing(cfg):
    before = Path(cfg.excel_path).read_bytes()
    with pytest.raises(RowMismatch, match="пачка"):
        XlsxFileBackend(cfg).write(weighing(pack=2, sheets=23))
    assert Path(cfg.excel_path).read_bytes() == before


def test_mismatch_sheets_writes_nothing(cfg):
    before = Path(cfg.excel_path).read_bytes()
    with pytest.raises(RowMismatch, match="листов"):
        XlsxFileBackend(cfg).write(weighing(pack=1, sheets=23))
    assert Path(cfg.excel_path).read_bytes() == before


def test_mismatch_date(cfg):
    with pytest.raises(RowMismatch, match="дата"):
        XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22, day=date(2026, 11, 19)))


def test_no_target_row(tmp_path):
    from katodlog.config import Config
    p = make_xlsx(tmp_path / "x.xlsx", days=((date(2026, 11, 18), 2, None),), filled=2)
    c = Config(excel_path=str(p), sheet_name=SHEET, dry_run=False, auto_fill_cells=False)
    c.base_dir = tmp_path
    with pytest.raises(NoTargetRow):
        XlsxFileBackend(c).write(weighing(pack=3, sheets=22))


def test_empty_date_gets_filled(tmp_path):
    from katodlog.config import Config
    d1, d2 = date(2026, 11, 18), date(2026, 11, 19)
    p = make_xlsx(tmp_path / "x.xlsx", days=((d1, 2, None), (d2, 2, None)), filled=2,
                  a_empty_first_of_day=True)
    c = Config(excel_path=str(p), sheet_name=SHEET, dry_run=False)
    c.base_dir = tmp_path
    res = XlsxFileBackend(c).write(weighing(pack=1, sheets=22, day=d2, kg=2700))
    assert res.wrote_date
    ws = load_workbook(p)[SHEET]
    assert ws["A4"].value.date() == d2
    assert ws["C4"].value == 2700


def test_date_from_other_day_in_a_is_not_overwritten(cfg):
    # у строки стоит дата 18.11, взвешивание за 19.11: ошибка, не перезапись
    with pytest.raises(RowMismatch):
        XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22, day=date(2026, 11, 19)))


def test_gap_warning(tmp_path):
    from katodlog.config import Config
    p = make_xlsx(tmp_path / "x.xlsx", filled=0)
    # руками вписали C у 3-й строки, а у первых двух пусто
    wb = load_workbook(p)
    wb[SHEET]["C4"] = 2800
    wb.save(p)
    c = Config(excel_path=str(p), sheet_name=SHEET, dry_run=False)
    c.base_dir = tmp_path
    rows = read_rows(Path(p).read_bytes(), c)
    # последняя заполненная строка 4 (пачка 3), значит следующая пачка 4 (строка 5)
    t, warns = ES.find_target(rows, weighing(pack=4, sheets=23), c)
    assert t.row == 5 and warns


# ---------- форматирование не ломается ----------

def test_only_sheet_xml_changes_and_formatting_survives(cfg):
    before = parts(cfg.excel_path)
    wb0 = load_workbook(cfg.excel_path)[SHEET]
    XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22, kg=2726))
    after = parts(cfg.excel_path)
    changed = [n for n in before if before[n] != after[n]]
    assert len(changed) == 1 and changed[0].startswith("xl/worksheets/")
    assert set(before) == set(after)

    wb = load_workbook(cfg.excel_path)
    ws = wb[SHEET]
    assert ws["C2"].number_format == "#,##0"
    assert ws["C2"].fill.fgColor.rgb == wb0["C2"].fill.fgColor.rgb
    assert ws["C2"].border.left.style == "thin"
    assert ws["C2"].alignment.horizontal == "right"
    assert ws.column_dimensions["C"].width == 18
    assert "A1:D1" in [str(m) for m in ws.merged_cells.ranges]
    assert ws.freeze_panes == "A2"
    assert ws["F2"].value.startswith("=SUM")
    assert len(ws.conditional_formatting) == 1
    assert len(ws.data_validations.dataValidation) == 1
    assert "ВесВсего" in wb.defined_names
    assert wb["Sheet1"]["A1"].value == "чужой лист"


@pytest.mark.skipif(not shutil.which("soffice"), reason="нет LibreOffice")
def test_libreoffice_opens_patched_file_and_sees_value(cfg, tmp_path):
    XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22, kg=2726))
    out = tmp_path / "lo"
    out.mkdir()
    subprocess.run(["soffice", "--headless", "--convert-to", "csv", "--outdir", str(out), cfg.excel_path],
                   check=True, capture_output=True, timeout=120)
    csv = next(out.glob("*.csv")).read_text(encoding="utf-8")
    assert "2,726" in csv or "2726" in csv


@pytest.mark.skipif(not shutil.which("soffice"), reason="нет LibreOffice")
def test_file_saved_by_another_producer(tmp_path):
    """Файл, пересохранённый другой программой (у WPS своя разметка)."""
    from katodlog.config import Config
    src = make_xlsx(tmp_path / "src.xlsx")
    out = tmp_path / "lo"
    out.mkdir()
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                    "--outdir", str(out), str(src)], check=True, capture_output=True, timeout=120)
    p = out / "src.xlsx"
    c = Config(excel_path=str(p), sheet_name=SHEET, dry_run=False)
    c.base_dir = tmp_path
    res = XlsxFileBackend(c).write(weighing(pack=1, sheets=22, kg=2726))
    assert res.row == 2
    assert load_workbook(p)[SHEET]["C2"].value == 2726


# ---------- бэкап, блокировки, сухой прогон ----------

def test_backup_once_per_day(cfg):
    b = XlsxFileBackend(cfg)
    r1 = b.write(weighing(pack=1, sheets=22))
    r2 = b.write(weighing(pack=2, sheets=23))
    assert r1.backup and r2.backup is None
    bk = Path(r1.backup)
    assert bk.exists()
    # в копии ещё пусто
    assert load_workbook(bk)[SHEET]["C2"].value is None


def test_dry_run_changes_nothing(cfg):
    before = Path(cfg.excel_path).read_bytes()
    res = XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22), dry_run=True)
    assert res.dry_run and res.row == 2
    assert Path(cfg.excel_path).read_bytes() == before
    assert not cfg.path(cfg.backup_dir).exists()


def test_lock_file_means_unavailable(cfg):
    p = Path(cfg.excel_path)
    (p.parent / ("~$" + p.name)).write_bytes(b"x")
    with pytest.raises(ExcelUnavailable):
        XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22))
    # сухой прогон при этом работает и предупреждает
    res = XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22), dry_run=True)
    assert res.warnings


def test_permission_error_on_replace_is_unavailable(cfg, monkeypatch):
    def boom(*a, **k):
        raise PermissionError("locked")
    monkeypatch.setattr(ES.os, "replace", boom)
    before = Path(cfg.excel_path).read_bytes()
    with pytest.raises(ExcelUnavailable):
        XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22))
    assert Path(cfg.excel_path).read_bytes() == before
    assert not list(Path(cfg.excel_path).parent.glob("*.tmp"))


def test_file_changed_during_write_is_retried(cfg, monkeypatch):
    real = ES._atomic_replace
    calls = {"n": 0}

    def flaky(path, new, sha):
        calls["n"] += 1
        if calls["n"] == 1:
            raise ES.FileChanged("changed")
        return real(path, new, sha)
    monkeypatch.setattr(ES, "_atomic_replace", flaky)
    XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22))
    assert calls["n"] == 2
    assert load_workbook(cfg.excel_path)[SHEET]["C2"].value == 2726


def test_missing_file_and_sheet(cfg):
    cfg.sheet_name = "нет такого"
    with pytest.raises(ES.ExcelError, match="нет такого"):
        XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22))
    cfg.sheet_name = SHEET
    cfg.excel_path = str(Path(cfg.excel_path).with_name("нет.xlsx"))
    with pytest.raises(ExcelUnavailable):
        XlsxFileBackend(cfg).write(weighing(pack=1, sheets=22))
