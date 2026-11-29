"""Принтеры Windows и тестовая печать ZPL (RAW). Работает только на Windows с pywin32."""
from __future__ import annotations

import re
from datetime import datetime

from .config import Config


def available() -> bool:
    try:
        import win32print  # noqa: F401
        return True
    except ImportError:
        return False


def list_printers_safe() -> tuple[list[str], str | None]:
    """(принтеры, текст ошибки). Не бросает исключений: если служба печати не работает
    (например, ошибка 1722 «сервер RPC недоступен»), вернёт пустой список и причину."""
    try:
        import win32print
    except ImportError:
        return [], "pywin32 не установлен"
    try:
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        return [p[2] for p in win32print.EnumPrinters(flags)], None
    except Exception as e:
        args = getattr(e, "args", ())
        code = args[0] if args and isinstance(args[0], int) else None
        if code == 1722:
            return [], ("Служба «Диспетчер печати» (Print Spooler) не запущена, ошибка 1722. "
                        "Запустите её в services.msc")
        return [], f"Не удалось получить список принтеров: {e}"


def list_printers() -> list[str]:
    return list_printers_safe()[0]


def default_printer() -> str:
    try:
        import win32print
        return win32print.GetDefaultPrinter()
    except Exception:
        return ""


def _ascii(s: str) -> str:
    return re.sub(r"[^\x20-\x7e]", "?", s).replace("^", " ").replace("~", " ")


def test_label_zpl(cfg: Config, printer: str) -> bytes:
    w, h = cfg.label_width_mm * 8, cfg.label_height_mm * 8   # 203 dpi, около 8 точек на мм
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    zpl = (
        "^XA^CI28"
        f"^PW{w}^LL{h}"
        "^FO20,20^A0N,36,36^FDKATODLOG^FS"
        "^FO20,70^A0N,28,28^FDTEST PRINT OK^FS"
        f"^FO20,110^A0N,24,24^FD{now}^FS"
        f"^FO20,150^A0N,22,22^FD{_ascii(printer)[:32]}^FS"
        f"^FO20,190^A0N,22,22^FD{cfg.label_width_mm}x{cfg.label_height_mm} mm^FS"
        f"^FO{max(w - 150, 220)},20^BQN,2,5^FDQA,TEST^FS"
        f"^FO2,2^GB{w - 4},{h - 4},2^FS"
        "^XZ"
    )
    return zpl.encode("utf-8")


def send_raw(printer: str, data: bytes, doc: str = "KatodLog test") -> None:
    import win32print
    h = win32print.OpenPrinter(printer)
    try:
        win32print.StartDocPrinter(h, 1, (doc, None, "RAW"))
        try:
            win32print.StartPagePrinter(h)
            win32print.WritePrinter(h, data)
            win32print.EndPagePrinter(h)
        finally:
            win32print.EndDocPrinter(h)
    finally:
        win32print.ClosePrinter(h)
