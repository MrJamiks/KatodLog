"""Страница «История»: календарь слева, взвешивания выбранного дня справа (по часам и минутам)."""
from __future__ import annotations

import csv
from datetime import date, datetime

from PySide6.QtCore import QDate, QLocale, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QTextCharFormat
from PySide6.QtWidgets import (QCalendarWidget, QComboBox, QFileDialog, QFrame, QHBoxLayout, QLabel,
                               QLineEdit, QMessageBox, QPushButton, QTableWidget, QTableWidgetItem,
                               QVBoxLayout, QWidget)

from ..i18n import S, get_lang, t
from ..journal import BLOCKING, QUEUE, WRITTEN, Journal
from . import theme

STATUS_COLOR = {"received": theme.WARN, "waiting": theme.WARN, "written": theme.OK,
                "error": theme.ERR, "confirm": theme.WARN, "skipped": theme.OFF}
PROBLEM = BLOCKING + QUEUE + ("skipped",)


def fmt_kg(v: float) -> str:
    s = f"{v:,.0f}" if float(v) == int(v) else f"{v:,.1f}"
    return s.replace(",", " ")


def row_time(r) -> datetime | None:
    s = r["weighed_at"] or r["received_at"]
    try:
        return datetime.fromisoformat(s) if s else None
    except ValueError:
        return None


class HistoryPage(QWidget):
    edit_requested = Signal(str)     # serial

    def __init__(self, journal: Journal):
        super().__init__()
        self.j = journal
        self.day = date.today()
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(14)

        # ---- левая колонка: календарь
        left = QFrame()
        left.setObjectName("card")
        left.setFixedWidth(330)
        lv = QVBoxLayout(left)
        lv.setContentsMargins(12, 12, 12, 12)
        self.cal = QCalendarWidget()
        self.cal.setGridVisible(False)
        self.cal.setVerticalHeaderFormat(QCalendarWidget.NoVerticalHeader)
        self.cal.setLocale({"ru": QLocale(QLocale.Russian), "zh": QLocale(QLocale.Chinese)}.get(
            get_lang(), QLocale(QLocale.English)))
        self.cal.setFirstDayOfWeek(Qt.Monday)
        hdr = QTextCharFormat()
        hdr.setForeground(QBrush(QColor(theme.MUTED)))
        hdr.setBackground(QBrush(QColor(theme.CARD)))
        for dow in (Qt.Monday, Qt.Tuesday, Qt.Wednesday, Qt.Thursday, Qt.Friday, Qt.Saturday, Qt.Sunday):
            self.cal.setWeekdayTextFormat(dow, hdr)
        self.cal.setMinimumHeight(250)
        self.cal.clicked.connect(self._on_day)
        self.cal.currentPageChanged.connect(lambda *_: self._mark_days())
        lv.addWidget(self.cal)
        self.btn_today = QPushButton(t("hist_today"))
        self.btn_today.clicked.connect(self._go_today)
        lv.addWidget(self.btn_today)
        self.day_summary = QLabel("")
        self.day_summary.setWordWrap(True)
        self.day_summary.setObjectName("muted")
        lv.addWidget(self.day_summary)
        lv.addStretch(1)
        lay.addWidget(left)

        # ---- правая колонка
        right = QVBoxLayout()
        right.setSpacing(10)
        lay.addLayout(right, 1)
        self.search = QLineEdit()
        self.search.setPlaceholderText(t("hist_search"))
        self.search.textChanged.connect(self.refresh)
        self.status = QComboBox()
        self.status.addItem(t("hist_all"), "all")
        self.status.addItem(t("hist_written_only"), "written")
        self.status.addItem(t("hist_problems"), "problems")
        self.status.currentIndexChanged.connect(self.refresh)
        self.btn_edit = QPushButton(t("hist_edit"))
        self.btn_edit.setObjectName("primary")
        self.btn_edit.setEnabled(False)
        self.btn_edit.clicked.connect(self._edit)
        self.btn_csv = QPushButton(t("hist_export"))
        self.btn_csv.clicked.connect(self._export)
        right.addWidget(self.search)
        bar = QHBoxLayout()
        bar.addWidget(self.status, 1)
        bar.addWidget(self.btn_edit)
        bar.addWidget(self.btn_csv)
        right.addLayout(bar)

        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels([t("th_time"), t("th_pack"), t("th_sheets"), t("th_net"),
                                              t("th_status"), t("th_row"), "流水号"])
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        self.table.setShowGrid(False)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(34)
        self.table.horizontalHeader().setStretchLastSection(True)
        for i, w in enumerate((82, 62, 62, 92, 105, 58)):
            self.table.setColumnWidth(i, w)
        self.table.itemSelectionChanged.connect(self._sel_changed)
        self.table.itemDoubleClicked.connect(lambda *_: self._edit())
        right.addWidget(self.table, 1)
        self.hint = QLabel(t("hist_pick"))
        self.hint.setObjectName("muted")
        right.addWidget(self.hint)
        self.refresh()

    # ---------------- данные ----------------
    def _mark_days(self) -> None:
        plain = QTextCharFormat()
        self.cal.setDateTextFormat(QDate(), plain)           # сбросить все пометки
        mark = QTextCharFormat()
        mark.setFontWeight(QFont.Bold)
        mark.setForeground(QBrush(QColor(theme.ON_ACCENT)))
        mark.setBackground(QBrush(QColor(theme.ACCENT)))
        for iso in self.j.days_with_records():
            try:
                d = date.fromisoformat(iso)
            except ValueError:
                continue
            self.cal.setDateTextFormat(QDate(d.year, d.month, d.day), mark)

    def _on_day(self, qd: QDate) -> None:
        self.day = date(qd.year(), qd.month(), qd.day())
        self.refresh()

    def _go_today(self) -> None:
        self.day = date.today()
        self.cal.setSelectedDate(QDate(self.day.year, self.day.month, self.day.day))
        self.refresh()

    def _rows(self) -> list:
        rows = list(self.j.by_day(self.day))
        mode = self.status.currentData()
        if mode == "written":
            rows = [r for r in rows if r["status"] == WRITTEN]
        elif mode == "problems":
            rows = [r for r in rows if r["status"] in PROBLEM]
        q = self.search.text().strip().lower()
        if q:
            if q.isdigit() and len(q) <= 3:      # короткое число = номер пачки
                rows = [r for r in rows if str(r["pack_no"]) == q]
            else:
                rows = [r for r in rows if q in (r["serial"] or "").lower()]
        return rows

    def refresh(self, *_) -> None:
        self._mark_days()
        self.cal.setSelectedDate(QDate(self.day.year, self.day.month, self.day.day))
        rows = self._rows()
        st = self.j.day_stats(self.day)
        if st["count"]:
            self.day_summary.setText(t("hist_day_total", day=f"{self.day:%d.%m.%Y}", n=st["count"],
                                       kg=fmt_kg(st["total_kg"]), avg=fmt_kg(st["avg_kg"])))
        else:
            self.day_summary.setText(f"{self.day:%d.%m.%Y}: " + t("hist_empty"))

        self.table.clearSpans()
        self.table.setRowCount(0)
        groups: dict[int, list] = {}
        for r in rows:
            tm = row_time(r)
            groups.setdefault(tm.hour if tm else -1, []).append(r)
        for hour in sorted(groups):
            items = groups[hour]
            total = sum(r["net_kg"] for r in items if r["status"] == WRITTEN)
            self._add_group(str(hour) if hour >= 0 else "?",
                            len(items), total)
            for r in items:
                self._add_row(r)
        self._sel_changed()

    def _add_group(self, h: str, n: int, kg: float) -> None:
        i = self.table.rowCount()
        self.table.insertRow(i)
        it = QTableWidgetItem(t("hist_hour", h=h, n=n, kg=fmt_kg(kg)))
        f = it.font()
        f.setBold(True)
        it.setFont(f)
        it.setForeground(QColor(theme.ACCENT))
        it.setFlags(Qt.ItemIsEnabled)
        it.setBackground(QColor(theme.CARD2))
        self.table.setItem(i, 0, it)
        self.table.setSpan(i, 0, 1, 7)

    def _add_row(self, r) -> None:
        i = self.table.rowCount()
        self.table.insertRow(i)
        tm = row_time(r)
        vals = [tm.strftime("%H:%M:%S") if tm else "", r["pack_no"], r["sheets"], fmt_kg(r["net_kg"]),
                t("st_" + r["status"]) if ("st_" + r["status"]) in S else r["status"],
                r["excel_row"] or "", r["serial"]]
        for j, v in enumerate(vals):
            it = QTableWidgetItem(str(v))
            if j in (1, 2, 3, 5):
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            if j == 4:
                it.setForeground(QColor(STATUS_COLOR.get(r["status"], theme.TEXT)))
            if r["last_error"]:
                it.setToolTip(r["last_error"])
            if j == 0:
                it.setData(Qt.UserRole, r["serial"])
                it.setData(Qt.UserRole + 1, r["status"])
            self.table.setItem(i, j, it)

    def selected_serial(self) -> str | None:
        rows = {i.row() for i in self.table.selectedItems()}
        for r in rows:
            it = self.table.item(r, 0)
            if it is not None and it.data(Qt.UserRole):
                return it.data(Qt.UserRole)
        return None

    def _sel_changed(self) -> None:
        s = self.selected_serial()
        ok = False
        if s:
            rec = self.j.get(s)
            ok = bool(rec and rec["status"] == WRITTEN and rec["excel_row"])
        self.btn_edit.setEnabled(ok)

    def _edit(self) -> None:
        s = self.selected_serial()
        if s and self.btn_edit.isEnabled():
            self.edit_requested.emit(s)

    def _export(self) -> None:
        default = f"history_{datetime.now():%Y%m%d}.csv"
        path, _ = QFileDialog.getSaveFileName(self, t("hist_csv_title"), default, "CSV (*.csv)")
        if not path:
            return
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(["day", "time", "pack", "sheets", "net_kg", "status", "excel_row", "serial"])
                for r in self.j.all_rows():
                    tm = row_time(r)
                    w.writerow([r["day"], tm.strftime("%H:%M:%S") if tm else "", r["pack_no"], r["sheets"],
                                r["net_kg"], r["status"], r["excel_row"] or "", r["serial"]])
        except OSError as e:
            QMessageBox.warning(self, t("hist_csv_title"), str(e))
            return
        self.hint.setText(t("hist_saved_csv", p=path))
