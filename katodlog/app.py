from __future__ import annotations

import logging
import sys

from PySide6.QtCore import QTimer
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication, QMessageBox

from .config import Config
from .journal import Journal
from .logging_setup import setup_logging
from .paths import app_dir, resource
from .ui.main_window import MainWindow
from .ui.theme import QSS


def main() -> int:
    cfg_path = app_dir() / "config.json"
    first_run = not cfg_path.exists()
    cfg = Config.load(cfg_path)
    log_path = setup_logging(cfg.log_dir)
    log = logging.getLogger("katodlog")
    log.info("Запуск, config=%s", cfg_path)

    if sys.platform.startswith("win"):
        try:  # отдельная иконка в панели задач
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("katodlog.app")
        except Exception:
            pass

    app = QApplication(sys.argv)
    app.setStyleSheet(QSS)
    icon = resource("assets/icon.png")
    if icon.exists():
        app.setWindowIcon(QIcon(str(icon)))

    def hook(t, v, tb):
        log.error("Необработанная ошибка", exc_info=(t, v, tb))
        try:
            QMessageBox.critical(None, "Ошибка", f"{t.__name__}: {v}\n\nПодробности в логе:\n{log_path}")
        except Exception:
            pass
    sys.excepthook = hook

    journal = Journal(cfg.journal_path)
    win = MainWindow(cfg, cfg_path, journal, log_path)
    win.show()
    if first_run or not cfg.excel_path:
        QTimer.singleShot(400, win.on_settings)
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
