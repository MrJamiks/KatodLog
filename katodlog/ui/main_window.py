from __future__ import annotations

import dataclasses
import logging
import os
import sys
import time
from datetime import date, datetime
from pathlib import Path

from PySide6.QtCore import Qt, QTimer, QUrl
from PySide6.QtGui import QColor, QDesktopServices, QPixmap
from PySide6.QtWidgets import (QApplication, QFrame, QStackedWidget, QHBoxLayout, QLabel, QListWidget,
                               QListWidgetItem, QMainWindow, QMenu, QMessageBox, QProgressBar,
                               QPushButton, QTableWidget, QTableWidgetItem, QTabWidget,
                               QVBoxLayout, QWidget)

from .. import APP_NAME, AUTHORS, __version__, i18n, printing
from ..i18n import t
from ..paths import find_logo, resource
from ..config import Config
from ..engine import Engine, Outcome
from ..excel_sheet import XlsxFileBackend
from ..journal import (BLOCKING, CONFIRM, ERROR, QUEUE, RECEIVED, SKIPPED, WAITING, WRITTEN,
                       Journal)
from ..models import Weighing
from ..report import build_report
from ..selfcheck import run_checks
from ..sources import DEMO_KINDS, DemoSource, make_source
from . import theme
from .dialogs import EditDialog, ManualDialog, SettingsDialog
from .history import HistoryPage
from ..excel_sheet import ExcelError

log = logging.getLogger("katodlog")

STATUS_COLOR = {RECEIVED: theme.WARN, WAITING: theme.WARN, WRITTEN: theme.OK,
                ERROR: theme.ERR, CONFIRM: theme.WARN, SKIPPED: theme.OFF}
LEVEL_COLOR = {"info": theme.TEXT, "warn": theme.WARN, "error": theme.ERR, "ok": theme.OK}


def fmt_kg(v: float) -> str:
    s = f"{v:,.0f}" if float(v) == int(v) else f"{v:,.1f}"
    return s.replace(",", " ")


def card() -> QFrame:
    f = QFrame()
    f.setObjectName("card")
    return f


class StatusCard(QFrame):
    def __init__(self, title: str):
        super().__init__()
        self.setObjectName("statusrow")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(12, 8, 12, 9)
        lay.setSpacing(4)
        row = QHBoxLayout()
        self.dot = QLabel("●")
        self.title = QLabel(title.upper())
        self.title.setObjectName("cardTitle")
        row.addWidget(self.dot)
        row.addWidget(self.title)
        row.addStretch(1)
        lay.addLayout(row)
        self.text = QLabel("—")
        self.text.setWordWrap(True)
        self.text.setMinimumHeight(40)
        lay.addWidget(self.text)
        self.set("off", "—")

    def set(self, state: str, text: str) -> None:
        self.dot.setStyleSheet(f"color: {theme.STATE_COLOR.get(state, theme.OFF)}; font-size: 14px;")
        self.text.setText(text)
        self.text.setToolTip(text)


class MainWindow(QMainWindow):
    def __init__(self, cfg: Config, cfg_path: Path, journal: Journal, log_path: Path | None = None):
        super().__init__()
        self.cfg, self.cfg_path, self.journal, self.log_path = cfg, Path(cfg_path), journal, log_path
        self.allow_demo_write = False          # не сохраняется между запусками
        self.dry_seen: dict[str, float] = {}   # что «записал бы» в сухом прогоне
        self.last_day: date | None = None
        self.last_accept_mono: float | None = None   # когда пришло последнее взвешивание (для паузы)
        self.setWindowTitle(f"{APP_NAME} {__version__}")
        i18n.set_lang(cfg.language)
        self.resize(1280, 820)
        self.setMinimumSize(1100, 760)
        self._build()
        self.apply_config()
        self._preload_events()

        self.t_poll = QTimer(self)
        self.t_poll.timeout.connect(self._tick_poll)
        self.t_poll.start(1000)
        self.t_queue = QTimer(self)
        self.t_queue.timeout.connect(self._tick_queue)
        self.t_queue.start(5000)
        self.t_check = QTimer(self)
        self.t_check.timeout.connect(self.update_checks)
        self.t_check.start(20000)

    # ---------------- построение окна ----------------
    def _build(self) -> None:
        root = QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)
        outer = QHBoxLayout(root)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # ---- боковая панель
        side = QFrame()
        side.setObjectName("sidebar")
        side.setFixedWidth(310)
        sv = QVBoxLayout(side)
        sv.setContentsMargins(16, 18, 16, 14)
        sv.setSpacing(8)

        brand = QHBoxLayout()
        brand.setSpacing(10)
        self.logo = QLabel()
        self.logo.setFixedSize(44, 44)
        self.logo.setAlignment(Qt.AlignCenter)
        self._load_logo()
        names = QVBoxLayout()
        names.setSpacing(0)
        tt = QLabel(APP_NAME)
        tt.setObjectName("brand")
        tg = QLabel(t("tagline"))
        self.tagline = tg
        tg.setObjectName("tagline")
        names.addWidget(tt)
        names.addWidget(tg)
        brand.addWidget(self.logo)
        brand.addLayout(names, 1)
        sv.addLayout(brand)
        sv.addSpacing(6)
        self.badge_mode = self._badge("", theme.WARN)
        sv.addWidget(self.badge_mode, 0, Qt.AlignLeft)
        sv.addSpacing(8)

        self.nav_today = QPushButton("▦  " + t("today"))
        self.nav_hist = QPushButton("🕘  " + t("history"))
        for b in (self.nav_today, self.nav_hist):
            b.setObjectName("nav")
            b.setCheckable(True)
            sv.addWidget(b)
        self.nav_today.setChecked(True)
        self.nav_today.clicked.connect(lambda: self.show_page(0))
        self.nav_hist.clicked.connect(lambda: self.show_page(1))
        sv.addSpacing(8)
        st = QLabel(t("state"))
        st.setObjectName("sectionTitle")
        sv.addWidget(st)
        self.c_source = StatusCard(t("card_source"))
        self.c_excel = StatusCard(t("card_excel"))
        self.c_printer = StatusCard(t("card_printer"))
        self.c_storage = StatusCard(t("card_journal"))
        for c in (self.c_source, self.c_excel, self.c_printer, self.c_storage):
            sv.addWidget(c)
        sv.addStretch(1)

        self.btn_manual = QPushButton("✎  " + t("btn_manual"))
        self.btn_demo = QPushButton("▶  " + t("btn_demo") + " ▾")
        self.btn_queue = QPushButton("⟳  " + t("btn_queue"))
        self.btn_print = QPushButton("🖶  " + t("btn_print"))
        self.btn_report = QPushButton("🗎  " + t("btn_report"))
        self.btn_settings = QPushButton("⚙  " + t("btn_settings"))
        self.btn_settings.setObjectName("primary")
        self.btn_manual.clicked.connect(self.on_manual)
        self.btn_queue.clicked.connect(self._tick_queue)
        self.btn_print.clicked.connect(self.on_test_print)
        self.btn_report.clicked.connect(self.on_report)
        self.btn_settings.clicked.connect(self.on_settings)
        self.demo_menu = QMenu(self)
        for k, label in DEMO_KINDS.items():
            a = self.demo_menu.addAction(label)
            a.triggered.connect(lambda checked=False, kk=k: self.on_demo(kk))
        self.demo_menu.addSeparator()
        self.act_demo_write = self.demo_menu.addAction(t("demo_allow"))
        self.act_demo_write.setCheckable(True)
        self.act_demo_write.toggled.connect(self._demo_write_toggled)
        self.btn_demo.setMenu(self.demo_menu)
        for b in (self.btn_manual, self.btn_demo, self.btn_queue, self.btn_print, self.btn_report):
            b.setObjectName("side")
            sv.addWidget(b)
        sv.addSpacing(4)
        sv.addWidget(self.btn_settings)
        sv.addSpacing(6)
        cr = QLabel(f"{t('developer')}: {AUTHORS}\n{t('version')} {__version__}")
        cr.setObjectName("credits")
        cr.setAlignment(Qt.AlignCenter)
        sv.addWidget(cr)
        outer.addWidget(side)

        # ---- основная часть
        v = QVBoxLayout()
        v.setContentsMargins(22, 18, 22, 18)
        v.setSpacing(14)
        outer.addLayout(v, 1)

        h = QHBoxLayout()
        title = QLabel(t("today"))
        self.page_title = title
        title.setObjectName("h1")
        self.clock = QLabel("")
        self.clock.setObjectName("muted")
        h.addWidget(title)
        h.addStretch(1)
        h.addWidget(self.clock)
        v.addLayout(h)

        self.banner = QLabel("")
        self.banner.setObjectName("banner")
        self.banner.setWordWrap(True)
        self.banner.hide()
        v.addWidget(self.banner)

        self.issue = card()
        il = QHBoxLayout(self.issue)
        il.setContentsMargins(14, 10, 14, 10)
        self.issue_text = QLabel("")
        self.issue_text.setWordWrap(True)
        il.addWidget(self.issue_text, 1)
        self.btn_retry = QPushButton(t("btn_retry"))
        self.btn_confirm = QPushButton(t("btn_confirm"))
        self.btn_confirm.setObjectName("primary")
        self.btn_skip = QPushButton(t("btn_skip"))
        self.btn_skip.setObjectName("danger")
        self.btn_retry.clicked.connect(lambda: self._resolve("retry"))
        self.btn_confirm.clicked.connect(lambda: self._resolve("confirm"))
        self.btn_skip.clicked.connect(self._skip)
        for b in (self.btn_retry, self.btn_confirm, self.btn_skip):
            il.addWidget(b)
        self.issue.hide()
        v.addWidget(self.issue)

        self.stack = QStackedWidget()
        v.addWidget(self.stack, 1)
        page0 = QWidget()
        p0 = QVBoxLayout(page0)
        p0.setContentsMargins(0, 0, 0, 0)
        p0.setSpacing(14)
        self.stack.addWidget(page0)
        self.history = HistoryPage(self.journal)
        self.history.edit_requested.connect(self.on_edit)
        self.stack.addWidget(self.history)

        top = QHBoxLayout()
        top.setSpacing(14)
        p0.addLayout(top)

        last = QFrame()
        last.setObjectName("hero")
        ll = QVBoxLayout(last)
        ll.setContentsMargins(24, 18, 24, 20)
        ll.setSpacing(2)
        lt = QLabel(t("last_weighing"))
        lt.setObjectName("cardTitle")
        ll.addWidget(lt)
        kr = QHBoxLayout()
        self.big = QLabel("—")
        self.big.setObjectName("bigkg")
        unit = QLabel(t("kg"))
        unit.setObjectName("bigunit")
        unit.setAlignment(Qt.AlignBottom)
        kr.addWidget(self.big)
        kr.addWidget(unit)
        kr.addStretch(1)
        ll.addLayout(kr)
        self.last_info = QLabel(t("wait_first"))
        self.last_info.setObjectName("muted")
        ll.addWidget(self.last_info)
        self.last_chip = self._badge("", theme.CARD2, theme.MUTED)
        self.last_chip.hide()
        ll.addSpacing(6)
        ll.addWidget(self.last_chip, 0, Qt.AlignLeft)
        self.pause = QLabel("")
        self.pause.setObjectName("muted")
        ll.addWidget(self.pause)
        top.addWidget(last, 3)

        day = card()
        dl = QVBoxLayout(day)
        dl.setContentsMargins(22, 18, 22, 18)
        dt = QLabel(t("day_title"))
        dt.setObjectName("cardTitle")
        dl.addWidget(dt)
        self.day_count = QLabel(t("day_count", n=0, total=12))
        self.day_count.setObjectName("bigcount")
        dl.addWidget(self.day_count)
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        dl.addWidget(self.progress)
        dl.addSpacing(4)
        self.day_sum = QLabel(t("day_sum", v=0))
        self.day_avg = QLabel(t("day_avg_none"))
        self.day_avg.setObjectName("muted")
        dl.addWidget(self.day_sum)
        dl.addWidget(self.day_avg)
        dl.addStretch(1)
        top.addWidget(day, 2)

        self.tabs = QTabWidget()
        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels([t("th_time"), "流水号", t("th_pack"), t("th_sheets"), t("th_net"), t("th_status"), t("th_row")])
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(34)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setColumnWidth(0, 80)
        self.table.setColumnWidth(1, 170)
        self.table.setColumnWidth(4, 100)
        self.table.setColumnWidth(5, 120)
        self.events = QListWidget()
        self.tabs.addTab(self.table, t("tab_weighings"))
        self.tabs.addTab(self.events, t("tab_events"))
        p0.addWidget(self.tabs, 1)

    def show_page(self, i: int) -> None:
        self.stack.setCurrentIndex(i)
        self.nav_today.setChecked(i == 0)
        self.nav_hist.setChecked(i == 1)
        self.page_title.setText(t("today") if i == 0 else t("hist_title"))
        if i == 1:
            self.history.refresh()

    def _load_logo(self) -> None:
        pm = None
        f = find_logo()
        if f is not None:
            pm = QPixmap(str(f))
        if pm is None or pm.isNull():
            ic = resource("assets/icon.png")
            pm = QPixmap(str(ic)) if ic.exists() else None
        if pm is not None and not pm.isNull():
            self.logo.setPixmap(pm.scaled(44, 44, Qt.KeepAspectRatio, Qt.SmoothTransformation))

    def _badge(self, text: str, bg: str, fg: str = "#14100b") -> QLabel:
        b = QLabel(text)
        b.setObjectName("badge")
        b.setStyleSheet(f"background: {bg}; color: {fg};")
        return b

    # ---------------- конфигурация ----------------
    def _effective_dry(self) -> bool:
        if self.cfg.dry_run:
            return True
        return self.cfg.source_kind == "demo" and not self.allow_demo_write

    def apply_config(self) -> None:
        cfg = self.cfg
        old = getattr(self, "source", None)
        if old is not None and hasattr(old, "close"):
            old.close()
        self.source = make_source(cfg, self.journal)
        self.ecfg = dataclasses.replace(cfg, dry_run=self._effective_dry())
        self.backend = XlsxFileBackend(self.ecfg)
        self.engine = Engine(self.ecfg, self.journal, self.backend)
        is_demo = isinstance(self.source, DemoSource)
        self.btn_demo.setVisible(is_demo)
        self.btn_print.setEnabled(True)
        self._update_mode_badge()
        self.update_checks()
        self.refresh()

    def _update_mode_badge(self) -> None:
        if self.ecfg.dry_run:
            self.badge_mode.setText(t("mode_dry"))
            self.badge_mode.setStyleSheet(f"background: {theme.WARN}; color: #2d1a05;")
        else:
            self.badge_mode.setText(t("mode_live"))
            self.badge_mode.setStyleSheet(f"background: {theme.ERR}; color: #2e0f0d;")

    def _demo_write_toggled(self, on: bool) -> None:
        if on:
            ok = QMessageBox.warning(
                self, "Демо пишет в Excel",
                "Демо-взвешивания будут реально записаны в выбранный файл Excel.\n"
                "Включайте это только для ТЕСТОВОГО файла, не для настоящего рабочего файла.\n\n"
                "Режим «Сухой прогон» в настройках при этом тоже должен быть выключен.\nВключить?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if ok != QMessageBox.Yes:
                self.act_demo_write.blockSignals(True)
                self.act_demo_write.setChecked(False)
                self.act_demo_write.blockSignals(False)
                return
        self.allow_demo_write = on
        self.apply_config()

    # ---------------- вход взвешиваний ----------------
    def submit(self, w: Weighing) -> None:
        try:
            o = self.engine.submit(w)
        except Exception as e:  # программа не должна падать из-за одной записи
            log.exception("Сбой обработки %s", w.serial)
            self.log_ui("error", f"Сбой обработки {w.serial}: {type(e).__name__}: {e}")
            QApplication.beep()
            return
        self._handle(o, w)
        self.update_checks()
        self.refresh()

    def _handle(self, o: Outcome, w: Weighing | None = None) -> None:
        level = {"written": "ok", "dry_run": "ok", "duplicate": "warn", "waiting": "warn",
                 "blocked": "warn", "confirm": "warn", "error": "error", "dry_run_error": "error",
                 "dry_run_confirm": "warn"}.get(o.status, "info")
        self.log_ui(level, f"{o.serial}: {o.message}")
        if o.status == "dry_run" and w is not None:
            self.dry_seen[w.serial] = w.net_kg
        if w is not None and o.status != "duplicate":
            self._set_last(w, o)
            self.last_accept_mono = time.monotonic()
        if o.status in ("error", "dry_run_error", "confirm"):
            QApplication.beep()

    def _set_last(self, w: Weighing, o: Outcome) -> None:
        self.big.setText(fmt_kg(w.net_kg))
        tm = w.weighed_at.strftime("%H:%M:%S") if w.weighed_at else ""
        self.last_info.setText(t("pack_info", pack=w.pack_no, sheets=w.sheets, dt=f"{w.day:%d.%m.%Y} {tm}"))
        W, E = ("#2d1a05"), ("#2e0f0d")
        chips = {
            "written": (theme.OK, "#0e2a1b", t("chip_written", row=o.row)),
            "dry_run": (theme.WARN, W, t("chip_dry", row=o.row)),
            "waiting": (theme.WARN, W, t("chip_waiting")),
            "blocked": (theme.WARN, W, t("chip_blocked")),
            "confirm": (theme.WARN, W, t("chip_confirm")),
            "error": (theme.ERR, E, t("chip_error")),
            "dry_run_error": (theme.ERR, E, t("chip_dry_error")),
            "dry_run_confirm": (theme.WARN, W, t("chip_dry_confirm")),
        }
        bg, fg, text = chips.get(o.status, (theme.CARD2, theme.MUTED, o.status))
        self.last_chip.setText(text)
        self.last_chip.setStyleSheet(f"background: {bg}; color: {fg};")
        self.last_chip.show()
        self.last_day = w.day

    def on_demo(self, kind: str) -> None:
        if isinstance(self.source, DemoSource):
            self.submit(self.source.make(kind))

    def on_manual(self) -> None:
        d = ManualDialog(self.cfg, self)
        if d.exec() and d.result_w:
            self.submit(d.result_w)

    def _tick_poll(self) -> None:
        self.clock.setText(datetime.now().strftime("%d.%m.%Y  %H:%M:%S"))
        self._update_pause()
        try:
            for w in self.source.poll():
                self.submit(w)
            commit = getattr(self.source, "commit", None)
            if commit:
                commit()      # источник запоминает, до какой записи всё передано
        except Exception as e:
            log.exception("Сбой источника")
            self.log_ui("error", f"Сбой источника: {type(e).__name__}: {e}")

    def _update_pause(self) -> None:
        n = self.cfg.min_interval_sec
        if n <= 0 or self.last_accept_mono is None:
            self.pause.setText("")
            return
        left = n - (time.monotonic() - self.last_accept_mono)
        if left > 0:
            self.pause.setText(t("pause_wait", n=f"{left:.0f}"))
            self.pause.setStyleSheet(f"color: {theme.WARN};")
        else:
            self.pause.setText(t("pause_ok"))
            self.pause.setStyleSheet(f"color: {theme.OK};")

    def _tick_queue(self) -> None:
        if self.ecfg.dry_run:
            return
        try:
            outs = self.engine.process_queue()
        except Exception as e:
            log.exception("Сбой очереди")
            self.log_ui("error", f"Сбой очереди: {type(e).__name__}: {e}")
            return
        for o in outs:
            w = Weighing.from_json(self.journal.get(o.serial)["payload"])
            self._handle(o, w)
        if outs:
            self.update_checks()
            self.refresh()

    # ---------------- решения оператора ----------------
    def _resolve(self, action: str) -> None:
        b = self.journal.blocking()
        if b is None:
            return
        self.engine.resolve(b["serial"], action)
        self._tick_queue()
        self.refresh()

    def _skip(self) -> None:
        b = self.journal.blocking()
        if b is None:
            return
        r = QMessageBox.question(
            self, t("skip_title"),
            t("skip_text", serial=b['serial'], pack=b['pack_no'], kg=b['net_kg']), QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if r == QMessageBox.Yes:
            self._resolve("skip")

    # ---------------- обновление экрана ----------------
    def refresh(self) -> None:
        cfg = self.ecfg
        day = self.last_day or date.today()
        total = cfg.packs_per_day
        if cfg.dry_run:
            n, s = len(self.dry_seen), sum(self.dry_seen.values())
        else:
            st = self.journal.day_stats(day)
            n, s = st["count"], st["total_kg"]
        self.day_count.setText(t("day_count", n=n, total=total))
        self.progress.setRange(0, max(total, 1))
        self.progress.setValue(min(n, total))
        self.day_sum.setText(t("day_sum", v=fmt_kg(s)))
        self.day_avg.setText(t("day_avg", v=fmt_kg(s / n)) if n else t("day_avg_none"))
        self._fill_table()
        self._update_issue_and_banner(n, s, total)

    def _fill_table(self) -> None:
        rows = self.journal.recent(100)
        self.table.setRowCount(len(rows))
        for i, r in enumerate(rows):
            vals = [(r["received_at"] or "")[11:19], r["serial"], r["pack_no"], r["sheets"],
                    fmt_kg(r["net_kg"]), t("st_" + r["status"]), r["excel_row"] or ""]
            for j, v in enumerate(vals):
                it = QTableWidgetItem(str(v))
                if j in (2, 3, 4, 6):
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if j == 5:
                    it.setForeground(QColor(STATUS_COLOR.get(r["status"], theme.TEXT)))
                if r["last_error"]:
                    it.setToolTip(r["last_error"])
                self.table.setItem(i, j, it)

    def _update_issue_and_banner(self, n: int, s: float, total: int) -> None:
        blk = None if self.ecfg.dry_run else self.journal.blocking()
        if blk is not None:
            self.issue_text.setText(
                f"<b>{t('issue_title')}</b> {blk['serial']} (пачка {blk['pack_no']}, {fmt_kg(blk['net_kg'])} кг)<br>"
                f"<span style='color:{theme.MUTED}'>{blk['last_error']}</span>")
            self.btn_confirm.setVisible(blk["status"] == CONFIRM)
            self.btn_retry.setVisible(blk["status"] == ERROR)
            self.issue.show()
            self._banner("err", t("ban_stopped"))
            return
        self.issue.hide()
        waiting = 0 if self.ecfg.dry_run else len(self.journal.queue())
        if waiting:
            self._banner("warn", t("ban_queue", n=waiting))
        elif total and n >= total:
            self._banner("ok", t("ban_done", n=n, sum=fmt_kg(s), avg=fmt_kg(s / n)))
        elif self.ecfg.dry_run:
            self._banner("info", t("ban_dry"))
        else:
            self.banner.hide()

    def _banner(self, kind: str, text: str) -> None:
        self.banner.setText(text)
        self.banner.setStyleSheet(theme.banner_style(kind))
        self.banner.show()

    def update_checks(self) -> None:
        try:
            checks = run_checks(self.cfg, self.source)
        except Exception as e:
            log.exception("Сбой самопроверки")
            checks = []
            self.log_ui("error", f"Сбой самопроверки: {e}")
        cards = {"source": self.c_source, "excel": self.c_excel, "printer": self.c_printer,
                 "storage": self.c_storage}
        for c in checks:
            cards[c.key].set(c.state, c.text)
        self._checks = checks

    # ---------------- журнал событий ----------------
    def log_ui(self, level: str, msg: str) -> None:
        it = QListWidgetItem(f"{datetime.now():%H:%M:%S}  {msg}")
        it.setForeground(QColor(LEVEL_COLOR.get(level, theme.TEXT)))
        self.events.insertItem(0, it)
        while self.events.count() > 500:
            self.events.takeItem(self.events.count() - 1)

    def _preload_events(self) -> None:
        for e in reversed(self.journal.events(40)):
            it = QListWidgetItem(f"{e['ts'][11:19]}  {e['message']}")
            it.setForeground(QColor(LEVEL_COLOR.get({"warn": "warn", "error": "error"}.get(e["level"], "info"))))
            self.events.insertItem(0, it)

    # ---------------- кнопки ----------------
    def on_settings(self) -> None:
        old_lang = self.cfg.language
        d = SettingsDialog(self.cfg, self)
        if d.exec():
            try:
                self.cfg.save(self.cfg_path)
            except OSError as e:
                QMessageBox.warning(self, "config.json", f"{e}")
            if self.cfg.language != old_lang:
                i18n.set_lang(self.cfg.language)
                self.rebuild()
            self.apply_config()
            self.log_ui("info", "Настройки сохранены")

    def rebuild(self) -> None:
        """Пересобрать окно на другом языке (журнал, таймеры и настройки остаются)."""
        page = self.stack.currentIndex() if hasattr(self, "stack") else 0
        self._build()
        self._preload_events()
        self.btn_demo.setVisible(isinstance(self.source, DemoSource))
        self._update_mode_badge()
        self.update_checks()
        self.show_page(page)
        self.refresh()

    # ---------------- исправление записанной пачки ----------------
    def on_edit(self, serial: str) -> None:
        rec = self.journal.get(serial)
        if rec is None or rec["status"] != WRITTEN or not rec["excel_row"]:
            QMessageBox.information(self, t("edit_title"), t("edit_only_written"))
            return
        d = EditDialog(self.cfg, rec, self)
        if not d.exec():
            return
        try:
            o = self.engine.amend(serial, d.new_kg, d.new_sheets)
        except (ValueError, ExcelError, KeyError) as e:
            self.log_ui("error", str(e))
            QMessageBox.warning(self, t("edit_title"), t("edit_fail", e=e))
            return
        self.log_ui("warn", o.message)
        self.refresh()
        self.history.refresh()

    def on_test_print(self) -> None:
        if not printing.available():
            QMessageBox.information(self, t("tp_title"), t("tp_only_win"))
            return
        name = self.cfg.printer_name
        if not name:
            QMessageBox.information(self, t("tp_title"), t("tp_no_printer"))
            return
        r = QMessageBox.question(self, t("tp_title"),
                                 t("tp_ask", name=name, w=self.cfg.label_width_mm, h=self.cfg.label_height_mm),
                                 QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if r != QMessageBox.Yes:
            return
        try:
            printing.send_raw(name, printing.test_label_zpl(self.cfg, name))
            self.log_ui("ok", f"Тестовая этикетка отправлена на «{name}»")
        except Exception as e:
            log.exception("Тест печати")
            self.log_ui("error", f"Печать не удалась: {e}")
            QMessageBox.warning(self, "Тест печати", f"Не удалось отправить на печать:\n{e}")

    def on_report(self) -> None:
        try:
            self.update_checks()
            p = build_report(self.cfg, self.journal, self._checks, self.log_path)
        except Exception as e:
            log.exception("Отчёт")
            QMessageBox.warning(self, "Отчёт", f"Не удалось собрать отчёт:\n{e}")
            return
        self.log_ui("ok", f"Отчёт сохранён: {p}")
        QMessageBox.information(self, t("rep_title"), t("rep_text", p=p))
        try:
            if sys.platform.startswith("win"):
                os.startfile(str(p.parent))  # noqa: S606
            else:
                QDesktopServices.openUrl(QUrl.fromLocalFile(str(p.parent)))
        except Exception:
            pass

    def closeEvent(self, e) -> None:  # noqa: N802
        for t in (self.t_poll, self.t_queue, self.t_check):
            t.stop()
        if hasattr(self.source, "close"):
            self.source.close()
        try:
            self.journal.close()
        except Exception:
            pass
        super().closeEvent(e)
