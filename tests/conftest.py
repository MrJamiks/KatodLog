import sys
from datetime import date, datetime, timedelta
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from katodlog.config import Config  # noqa: E402
from katodlog.models import Weighing  # noqa: E402

SHEET = "122025"


def make_xlsx(path: Path, days=((date(2026, 11, 18), 14, None), (date(2026, 11, 19), 12, None)),
              filled=0, a_empty_first_of_day=False, a_only_first=False):
    """Файл как у оператора: A дата, B пачка, C нетто (пустое), D листов.
    filled: сколько первых строк уже с весом. Строки дня заготовлены заранее."""
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    thin = Side(style="thin")
    ws.merge_cells("A1:D1")
    ws["A1"] = "Журнал"
    ws["A1"].font = Font(bold=True, size=14)
    ws.freeze_panes = "A2"
    ws.column_dimensions["C"].width = 18
    r = 2
    n = 0
    for d, packs, _ in days:
        for p in range(1, packs + 1):
            if not (a_empty_first_of_day and p == 1 and d == days[-1][0]):
                if not (a_only_first and p > 1):
                    ws.cell(r, 1, datetime(d.year, d.month, d.day)).number_format = "yyyy-mm-dd"
            ws.cell(r, 2, p)
            c = ws.cell(r, 3)
            c.number_format = "#,##0"
            c.fill = PatternFill("solid", fgColor="FFF2CC")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            c.alignment = Alignment(horizontal="right")
            if n < filled:
                c.value = 2700 + n
            ws.cell(r, 4, 22 if p % 2 else 23)
            r += 1
            n += 1
    ws["F2"] = f"=SUM(C2:C{r})"
    ws.conditional_formatting.add(f"C2:C{r}", CellIsRule(operator="greaterThan", formula=["3000"],
                                                         fill=PatternFill("solid", bgColor="FF9999")))
    dv = DataValidation(type="list", formula1='"22,23"')
    ws.add_data_validation(dv)
    dv.add(f"D2:D{r}")
    wb.defined_names["ВесВсего"] = DefinedName("ВесВсего", attr_text=f"'{SHEET}'!$F$2")
    ws2 = wb.create_sheet("Sheet1")
    ws2["A1"] = "чужой лист"
    wb.save(path)
    return path


def weighing(pack=1, sheets=22, kg=2726, day=date(2026, 11, 18), serial=None, at=None):
    """По умолчанию каждая следующая пачка на минуту позже предыдущей (пауза 30 с не срабатывает)."""
    when = at or datetime(day.year, day.month, day.day, 9, 0, 0) + timedelta(minutes=pack)
    return Weighing(serial=serial or f"0120261118{pack:04d}", day=day, pack_no=pack, sheets=sheets,
                    net_kg=kg, weighed_at=when)


@pytest.fixture
def cfg(tmp_path):
    xlsx = make_xlsx(tmp_path / "journal.xlsx")
    c = Config(excel_path=str(xlsx), sheet_name=SHEET, dry_run=False)
    c.base_dir = tmp_path
    return c
