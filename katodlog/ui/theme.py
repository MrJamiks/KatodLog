"""Тёмная тема с жёлтым акцентом."""

BG = "#0f1115"
SIDE = "#15181e"
CARD = "#1a1d24"
CARD2 = "#232731"
BORDER = "#2b303b"
TEXT = "#eceef2"
MUTED = "#939aa8"
ACCENT = "#ffc400"      # жёлтый (основной акцент)
ACCENT_HI = "#ffd54a"
ON_ACCENT = "#1a1400"   # тёмный текст на жёлтом
GOLD = "#ffc400"        # жёлтый для крупных цифр
OK = "#3dbe7a"
WARN = "#f08a24"
ERR = "#ff5a4d"
OFF = "#5f6675"

STATE_COLOR = {"ok": OK, "warn": WARN, "err": ERR, "off": OFF}

QSS = f"""
* {{ font-family: "Segoe UI", "Microsoft YaHei UI", "Microsoft YaHei", "Noto Sans", "Noto Sans CJK SC", "DejaVu Sans", sans-serif; font-size: 13px; color: {TEXT}; }}
QMainWindow, QDialog, QWidget#root {{ background: {BG}; }}
QFrame#card {{ background: {CARD}; border: 1px solid {BORDER}; border-radius: 16px; }}
QFrame#hero {{ border: 1px solid #5a4a12; border-radius: 20px;
  background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #2b2410, stop:0.55 {CARD}, stop:1 {CARD}); }}
QFrame#sidebar {{ background: {SIDE}; border: none; border-right: 1px solid {BORDER}; }}
QFrame#statusrow QLabel {{ font-size: 12px; }}
QFrame#statusrow {{ background: {CARD}; border: 1px solid {BORDER}; border-radius: 12px; }}
QLabel#brand {{ font-size: 20px; font-weight: 700; letter-spacing: 0.5px; }}
QLabel#tagline {{ color: {MUTED}; font-size: 11px; }}
QLabel#credits {{ color: {MUTED}; font-size: 11px; }}
QLabel#bigcount {{ font-size: 30px; font-weight: 700; }}
QLabel#sectionTitle {{ color: {MUTED}; font-size: 10px; font-weight: 700; letter-spacing: 2px; }}
QPushButton#nav {{ text-align: left; padding: 8px 14px; background: transparent; border: 1px solid transparent; font-weight: 600; }}
QPushButton#nav:hover {{ background: {CARD2}; }}
QPushButton#nav:checked {{ background: {CARD2}; border-color: {ACCENT}; color: {ACCENT}; }}
QCalendarWidget QWidget {{ background: {CARD}; color: {TEXT}; }}
QCalendarWidget QToolButton {{ background: transparent; color: {TEXT}; border: none; padding: 6px 10px; font-weight: 600; }}
QCalendarWidget QToolButton:hover {{ background: {CARD2}; border-radius: 8px; }}
QCalendarWidget QMenu {{ background: {CARD2}; }}
QCalendarWidget QSpinBox {{ background: {CARD2}; }}
QCalendarWidget QAbstractItemView {{ alternate-background-color: {CARD}; background: {CARD}; selection-background-color: #3a3f4c; selection-color: {TEXT};
  outline: 0; font-size: 13px; }}
QCalendarWidget QAbstractItemView:disabled {{ color: {OFF}; }}
QPushButton#side {{ text-align: left; padding: 6px 14px; background: transparent; border: 1px solid transparent; }}
QPushButton#side:hover {{ background: {CARD2}; border-color: {BORDER}; }}
QLabel {{ background: transparent; }}
QLabel#muted {{ color: {MUTED}; }}
QLabel#h1 {{ font-size: 22px; font-weight: 600; }}
QLabel#cardTitle {{ color: {MUTED}; font-size: 11px; font-weight: 600; letter-spacing: 1px; }}
QLabel#bigkg {{ font-size: 84px; font-weight: 700; color: {GOLD}; }}
QLabel#bigunit {{ font-size: 20px; color: {MUTED}; }}
QLabel#badge {{ border-radius: 9px; padding: 3px 10px; font-weight: 600; font-size: 12px; }}
QLabel#banner {{ border-radius: 10px; padding: 10px 14px; font-weight: 600; }}
QPushButton {{ background: {CARD2}; border: 1px solid {BORDER}; border-radius: 10px; padding: 9px 16px; }}
QPushButton:hover {{ border-color: {ACCENT}; }}
QPushButton:pressed {{ background: {BORDER}; }}
QPushButton:disabled {{ color: {OFF}; }}
QPushButton#primary {{ background: {ACCENT}; color: {ON_ACCENT}; border: none; font-weight: 600; }}
QPushButton#primary:hover {{ background: {ACCENT_HI}; }}
QPushButton#danger {{ background: transparent; border: 1px solid {ERR}; color: {ERR}; }}
QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit {{
  background: {CARD2}; border: 1px solid {BORDER}; border-radius: 7px; padding: 6px 8px; min-height: 20px; }}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus, QDateEdit:focus {{ border-color: {ACCENT}; }}
QComboBox QAbstractItemView {{ background: {CARD2}; selection-background-color: {ACCENT}; selection-color: {ON_ACCENT}; }}
QCheckBox {{ spacing: 8px; }}
QCheckBox::indicator {{ width: 16px; height: 16px; border: 1px solid {MUTED}; border-radius: 4px; background: {CARD2}; }}
QCheckBox::indicator:checked {{ background: {ACCENT}; border-color: {ACCENT}; }}
QProgressBar {{ background: {CARD2}; border: none; border-radius: 7px; height: 12px; max-height: 12px; text-align: center; font-size: 11px; }}
QProgressBar::chunk {{ background: {ACCENT}; border-radius: 7px; }}
QTabWidget::pane {{ border: 1px solid {BORDER}; border-radius: 10px; background: {CARD}; top: -1px; }}
QTabBar::tab {{ background: transparent; color: {MUTED}; padding: 8px 16px; margin-right: 2px; border-bottom: 2px solid transparent; }}
QTabBar::tab:selected {{ color: {TEXT}; border-bottom: 2px solid {ACCENT}; }}
QTableWidget {{ background: {CARD}; alternate-background-color: #21242c; gridline-color: transparent; border: none;
  selection-background-color: #3a3f4c; }}
QHeaderView::section {{ text-align: left;  background: {CARD}; color: {MUTED}; border: none; border-bottom: 1px solid {BORDER}; padding: 6px 8px; font-weight: 600; }}
QListWidget {{ background: {CARD}; border: none; }}
QListWidget::item {{ padding: 3px 6px; }}
QScrollBar:vertical {{ background: transparent; width: 10px; }}
QScrollBar::handle:vertical {{ background: {BORDER}; border-radius: 5px; min-height: 24px; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; }}
QScrollBar::handle:horizontal {{ background: {BORDER}; border-radius: 5px; min-width: 24px; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; width: 0; }}
QToolTip {{ background: {CARD2}; color: {TEXT}; border: 1px solid {BORDER}; }}
QMenu {{ background: {CARD2}; border: 1px solid {BORDER}; padding: 4px; }}
QMenu::item {{ padding: 6px 18px; border-radius: 6px; }}
QMenu::item:selected {{ background: {ACCENT}; color: {ON_ACCENT}; }}
QMessageBox {{ background: {BG}; }}
"""


def badge_style(color: str, fg: str = "#14100b") -> str:
    return f"background: {color}; color: {fg};"


def banner_style(kind: str) -> str:
    colors = {"ok": (OK, "#0e2a1b"), "warn": (WARN, "#2d1a05"), "err": (ERR, "#2e0f0d"),
              "info": (CARD2, TEXT)}
    bg, fg = colors[kind]
    return f"background: {bg}; color: {fg};"
