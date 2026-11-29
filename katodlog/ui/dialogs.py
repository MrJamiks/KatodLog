from __future__ import annotations

import zipfile
from datetime import date, datetime
from pathlib import Path

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDateEdit, QDialog, QDoubleSpinBox,
                               QFileDialog, QFormLayout, QFrame, QHBoxLayout, QLabel, QLineEdit,
                               QMessageBox, QPushButton, QSpinBox, QVBoxLayout, QWidget)

from .. import printing
from ..i18n import LANGS, t
from ..config import Config
from ..excel_sheet import ExcelError, peek_next, to_date, to_int
from ..models import Weighing
from ..xlsx_patch import sheet_names

DAY_PROFILES = [
    ("Профиль A (12 пачек в день)", 12),
    ("Профиль B (14 пачек в день)", 14),
    ("Другое (вручную)", 0),
]


def _row(label: str, widget: QWidget, hint: str = "") -> tuple[QLabel, QWidget]:
    lab = QLabel(label)
    if hint:
        widget.setToolTip(hint)
        lab.setToolTip(hint)
    return lab, widget


class SettingsDialog(QDialog):
    def __init__(self, cfg: Config, parent=None):
        super().__init__(parent)
        self.cfg = cfg
        self.setWindowTitle(t("set_title"))
        self.setMinimumWidth(780)
        root = QVBoxLayout(self)
        root.setSpacing(14)
        title = QLabel(t("set_title"))
        title.setObjectName("h1")
        root.addWidget(title)

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignRight)
        form.setHorizontalSpacing(14)
        form.setVerticalSpacing(10)
        root.addLayout(form)

        # язык
        self.lang = QComboBox()
        for code, name in LANGS.items():
            self.lang.addItem(name, code)
        self.lang.setCurrentIndex(max(0, self.lang.findData(cfg.language)))
        self.lang.setToolTip(t("set_lang_note"))
        form.addRow(t("set_language"), self.lang)

        # Excel
        self.path = QLineEdit(cfg.excel_path)
        self.path.setPlaceholderText("D:\\...\\journal.xlsx")
        browse = QPushButton(t("set_browse"))
        browse.clicked.connect(self._browse)
        pr = QHBoxLayout()
        pr.addWidget(self.path, 1)
        pr.addWidget(browse)
        form.addRow(t("set_excel"), pr)

        self.sheet = QComboBox()
        self.sheet.setEditable(True)
        self.sheet.setCurrentText(cfg.sheet_name)
        reload = QPushButton(t("set_refresh"))
        reload.setToolTip("Прочитать список листов из файла")
        reload.clicked.connect(self._load_sheets)
        sr = QHBoxLayout()
        sr.addWidget(self.sheet, 1)
        sr.addWidget(reload)
        form.addRow(t("set_sheet"), sr)
        self._load_sheets(quiet=True)

        # профиль дня
        self.group = QComboBox()
        for name, _ in DAY_PROFILES:
            self.group.addItem(name)
        idx = next((i for i, (n, _) in enumerate(DAY_PROFILES) if n == cfg.day_profile), len(DAY_PROFILES) - 1)
        self.group.setCurrentIndex(idx)
        self.packs = QSpinBox()
        self.packs.setRange(1, 40)
        self.packs.setValue(cfg.packs_per_day)
        self.group.currentIndexChanged.connect(self._group_changed)
        gr = QHBoxLayout()
        gr.addWidget(self.group, 1)
        gr.addWidget(QLabel(t("set_packs_day")))
        gr.addWidget(self.packs)
        form.addRow(t("set_group"), gr)

        # источник
        self.source = QComboBox()
        self.source.addItem(t("set_src_demo"), "demo")
        self.source.addItem(t("set_src_none"), "none")
        self.source.addItem(t("set_src_chinese"), "chinese")
        self.source.setCurrentIndex({"demo": 0, "none": 1, "chinese": 2}.get(cfg.source_kind, 1))
        form.addRow(t("set_source"), self.source)
        self.data_path = QLineEdit(cfg.chinese_db_path)
        self.data_path.setPlaceholderText("D:\\scale_app\\Data")
        dbrowse = QPushButton(t("set_browse"))
        dbrowse.clicked.connect(self._browse_data)
        self.data_row = QWidget()
        dr = QHBoxLayout(self.data_row)
        dr.setContentsMargins(0, 0, 0, 0)
        dr.addWidget(self.data_path, 1)
        dr.addWidget(dbrowse)
        self.data_label = QLabel(t("set_data_file"))
        form.addRow(self.data_label, self.data_row)
        self.source.currentIndexChanged.connect(self._source_changed)
        self._source_changed()

        # режим записи
        self.dry = QCheckBox(t("set_dry"))
        self.dry.setChecked(cfg.dry_run)
        form.addRow(t("set_mode"), self.dry)
        self.lockfiles = QCheckBox(t("set_lock"))
        self.lockfiles.setChecked(cfg.respect_lock_files)
        form.addRow("", self.lockfiles)
        self.filldate = QCheckBox(t("set_filldate"))
        self.filldate.setChecked(cfg.fill_empty_date)
        form.addRow("", self.filldate)
        self.autofill = QCheckBox(t("set_autofill"))
        self.autofill.setChecked(cfg.auto_fill_cells)
        form.addRow("", self.autofill)

        # контроль веса
        self.dev = QDoubleSpinBox()
        self.dev.setRange(1, 50)
        self.dev.setDecimals(1)
        self.dev.setSuffix(" %")
        self.dev.setValue(cfg.deviation_warn_pct)
        form.addRow(t("set_dev"), self.dev)
        self.interval = QSpinBox()
        self.interval.setRange(0, 600)
        self.interval.setSuffix(" с")
        self.interval.setSpecialValueText(t("set_off"))
        self.interval.setValue(cfg.min_interval_sec)
        self.interval.setToolTip("Минимум времени между взвешиваниями. Если пришло раньше, запись ждёт подтверждения: "
                                 "груз мог качаться, вес мог быть нестабильным.")
        form.addRow(t("set_interval"), self.interval)
        rng = QHBoxLayout()
        self.wmin = QDoubleSpinBox()
        self.wmax = QDoubleSpinBox()
        for s, v in ((self.wmin, cfg.net_min_kg), (self.wmax, cfg.net_max_kg)):
            s.setRange(1, 99999)
            s.setDecimals(0)
            s.setSuffix(" " + t("kg"))
            s.setValue(v)
        rng.addWidget(self.wmin)
        rng.addWidget(QLabel(t("set_to")))
        rng.addWidget(self.wmax)
        form.addRow(t("set_range"), rng)

        # принтер
        self.printer = QComboBox()
        self.printer.addItem(t("set_no_printer"), "")
        names, perr = printing.list_printers_safe()
        for p in names:
            self.printer.addItem(p, p)
        if perr:
            self.printer.setToolTip(perr)
            self.printer_err = QLabel(perr)
            self.printer_err.setObjectName("muted")
            self.printer_err.setWordWrap(True)
        i = self.printer.findData(cfg.printer_name)
        if i >= 0:
            self.printer.setCurrentIndex(i)
        elif cfg.printer_name:
            self.printer.addItem(cfg.printer_name + " (не найден)", cfg.printer_name)
            self.printer.setCurrentIndex(self.printer.count() - 1)
        if not printing.available():
            self.printer.setToolTip("Список принтеров доступен только в Windows с pywin32")
        form.addRow(t("set_printer"), self.printer)
        if getattr(self, "printer_err", None) is not None:
            form.addRow("", self.printer_err)
        self.print_on = QCheckBox(t("set_print_on"))
        self.print_on.setChecked(cfg.print_enabled)
        form.addRow("", self.print_on)
        lab = QHBoxLayout()
        self.lw = QSpinBox()
        self.lh = QSpinBox()
        for s, v in ((self.lw, cfg.label_width_mm), (self.lh, cfg.label_height_mm)):
            s.setRange(10, 200)
            s.setSuffix(t("set_mm"))
            s.setValue(v)
        lab.addWidget(self.lw)
        lab.addWidget(QLabel("×"))
        lab.addWidget(self.lh)
        lab.addStretch(1)
        form.addRow(t("set_label"), lab)

        btns = QHBoxLayout()
        btns.addStretch(1)
        cancel = QPushButton(t("cancel"))
        cancel.clicked.connect(self.reject)
        ok = QPushButton(t("ok"))
        ok.setObjectName("primary")
        ok.clicked.connect(self._accept)
        btns.addWidget(cancel)
        btns.addWidget(ok)
        root.addLayout(btns)

    def _source_changed(self) -> None:
        on = self.source.currentData() == "chinese"
        self.data_row.setVisible(on)
        self.data_label.setVisible(on)

    def _browse_data(self) -> None:
        start = str(Path(self.data_path.text()).parent) if self.data_path.text() else ""
        f, _ = QFileDialog.getOpenFileName(self, "Выберите файл Data китайской программы", start, "Все файлы (*)")
        if f:
            self.data_path.setText(f)

    def _group_changed(self, i: int) -> None:
        n = DAY_PROFILES[i][1]
        if n:
            self.packs.setValue(n)

    def _browse(self) -> None:
        start = str(Path(self.path.text()).parent) if self.path.text() else ""
        f, _ = QFileDialog.getOpenFileName(self, "Выберите journal.xlsx", start, "Excel (*.xlsx)")
        if f:
            self.path.setText(f)
            self._load_sheets()

    def _load_sheets(self, quiet: bool = False) -> None:
        p = Path(self.path.text().strip().strip('"'))
        if not p.is_file():
            return
        try:
            with zipfile.ZipFile(p) as z:
                names = sheet_names(z)
        except Exception as e:
            if not quiet:
                QMessageBox.warning(self, "Файл", f"Не удалось прочитать список листов:\n{e}")
            return
        cur = self.sheet.currentText()
        self.sheet.clear()
        self.sheet.addItems(names)
        self.sheet.setCurrentText(cur if cur in names else (names[0] if names else ""))

    def _accept(self) -> None:
        path = self.path.text().strip().strip('"')
        if path and not Path(path).is_file():
            if QMessageBox.question(self, t("set_file_missing_t"), t("set_file_missing")) != QMessageBox.Yes:
                return
        if self.wmin.value() >= self.wmax.value():
            QMessageBox.warning(self, t("set_range"), t("set_weight_err"))
            return
        c = self.cfg
        c.excel_path, c.sheet_name = path, self.sheet.currentText().strip()
        gi = self.group.currentIndex()
        c.day_profile = DAY_PROFILES[gi][0]
        c.packs_per_day = self.packs.value()
        c.source_kind = self.source.currentData()
        c.chinese_db_path = self.data_path.text().strip().strip('"')
        c.dry_run = self.dry.isChecked()
        c.respect_lock_files = self.lockfiles.isChecked()
        c.fill_empty_date = self.filldate.isChecked()
        c.auto_fill_cells = self.autofill.isChecked()
        c.language = self.lang.currentData()
        c.deviation_warn_pct = self.dev.value()
        c.min_interval_sec = self.interval.value()
        c.net_min_kg, c.net_max_kg = self.wmin.value(), self.wmax.value()
        c.printer_name = self.printer.currentData() or ""
        c.print_enabled = self.print_on.isChecked()
        c.label_width_mm, c.label_height_mm = self.lw.value(), self.lh.value()
        self.accept()


class ManualDialog(QDialog):
    """Ручной ввод взвешивания (запасной вариант, если источник не работает)."""

    def __init__(self, cfg: Config, parent=None):
        super().__init__(parent)
        self.setWindowTitle(t("man_title"))
        self.setMinimumWidth(420)
        self.result_w: Weighing | None = None
        day, pack, sheets = date.today(), 1, 22
        try:
            r = peek_next(cfg)
            if r is not None:
                day, pack, sheets = to_date(r.a) or day, to_int(r.b) or pack, to_int(r.d) or sheets
        except ExcelError:
            pass
        root = QVBoxLayout(self)
        tl = QLabel(t("man_title"))
        tl.setObjectName("h1")
        root.addWidget(tl)
        hint = QLabel(t("man_hint"))
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        root.addWidget(hint)
        f = QFormLayout()
        f.setVerticalSpacing(10)
        root.addLayout(f)
        self.day = QDateEdit(QDate(day.year, day.month, day.day))
        self.day.setCalendarPopup(True)
        self.day.setDisplayFormat("dd.MM.yyyy")
        self.pack = QSpinBox()
        self.pack.setRange(1, 99)
        self.pack.setValue(pack)
        self.sheets = QSpinBox()
        self.sheets.setRange(1, 60)
        self.sheets.setValue(sheets)
        self.pack.valueChanged.connect(lambda n: self.sheets.setValue(22 if n % 2 else 23))
        self.kg = QDoubleSpinBox()
        self.kg.setRange(0, 99999)
        self.kg.setDecimals(1)
        self.kg.setSuffix(" " + t("kg"))
        self.kg.setValue(0)
        self.serial = QLineEdit()
        self.serial.setPlaceholderText(t("man_serial_ph"))
        f.addRow(t("man_date"), self.day)
        f.addRow(t("man_pack"), self.pack)
        f.addRow(t("man_sheets"), self.sheets)
        f.addRow(t("man_net"), self.kg)
        f.addRow("流水号", self.serial)
        b = QHBoxLayout()
        b.addStretch(1)
        c = QPushButton(t("cancel"))
        c.clicked.connect(self.reject)
        ok = QPushButton(t("man_write"))
        ok.setObjectName("primary")
        ok.clicked.connect(self._ok)
        b.addWidget(c)
        b.addWidget(ok)
        root.addLayout(b)

    def _ok(self) -> None:
        if self.kg.value() <= 0:
            QMessageBox.warning(self, t("man_net"), t("man_need_kg"))
            return
        d = self.day.date().toPython()
        now = datetime.now()
        serial = self.serial.text().strip() or f"MAN{now:%Y%m%d%H%M%S}"
        self.result_w = Weighing(serial=serial, day=d, pack_no=self.pack.value(),
                                 sheets=self.sheets.value(), net_kg=self.kg.value(),
                                 weighed_at=now, operator="manual")
        self.accept()


class EditDialog(QDialog):
    """Изменить вес и листы уже записанной пачки."""

    def __init__(self, cfg: Config, rec, parent=None):
        super().__init__(parent)
        self.rec = rec
        self.new_kg = float(rec["net_kg"])
        self.new_sheets = int(rec["sheets"])
        self.setWindowTitle(t("edit_title"))
        self.setMinimumWidth(460)
        root = QVBoxLayout(self)
        root.setSpacing(12)
        h = QLabel(t("edit_title"))
        h.setObjectName("h1")
        root.addWidget(h)
        hint = QLabel(t("edit_hint", pack=rec["pack_no"], row=rec["excel_row"]))
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        root.addWidget(hint)
        f = QFormLayout()
        f.setVerticalSpacing(10)
        root.addLayout(f)
        self.kg = QDoubleSpinBox()
        self.kg.setRange(0, 99999)
        self.kg.setDecimals(1)
        self.kg.setSuffix(" " + t("kg"))
        self.kg.setValue(self.new_kg)
        self.sheets = QSpinBox()
        self.sheets.setRange(1, 60)
        self.sheets.setValue(self.new_sheets)
        f.addRow(t("edit_kg"), self.kg)
        f.addRow(t("edit_sheets"), self.sheets)
        b = QHBoxLayout()
        b.addStretch(1)
        c = QPushButton(t("cancel"))
        c.clicked.connect(self.reject)
        ok = QPushButton(t("edit_save"))
        ok.setObjectName("primary")
        ok.clicked.connect(self._ok)
        b.addWidget(c)
        b.addWidget(ok)
        root.addLayout(b)

    def _ok(self) -> None:
        kg, sh = float(self.kg.value()), int(self.sheets.value())
        r = self.rec
        if QMessageBox.question(
                self, t("edit_title"),
                t("edit_confirm", old=f"{r['net_kg']:g}", new=f"{kg:g}", so=r["sheets"], sn=sh,
                  row=r["excel_row"], pack=r["pack_no"]),
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        self.new_kg, self.new_sheets = kg, sh
        self.accept()
