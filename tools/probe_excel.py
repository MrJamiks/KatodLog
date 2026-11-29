"""Проверка настоящего journal.xlsx на рабочем ПК. Файл НЕ меняется.

Запуск:  python tools\\probe_excel.py "D:\\путь\\journal.xlsx" --sheet 122025
Результат печатается и сохраняется в probe_report.txt (принеси его в чат).

--try-replace  дополнительно проверяет, даст ли Windows подменить файл, пока он
               открыт в WPS. Подменяется ТОЛЬКО на точную копию самого себя.
"""
import argparse
import io
import os
import platform
import shutil
import sys
import tempfile
import zipfile
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import load_workbook  # noqa: E402

from katodlog import __version__  # noqa: E402
from katodlog.config import Config  # noqa: E402
from katodlog.excel_sheet import (ExcelError, XlsxFileBackend, find_target,  # noqa: E402
                                      is_empty, lock_files, read_rows, to_date, to_int)
from katodlog.models import Weighing  # noqa: E402
from katodlog.xlsx_patch import find_sheet_part, sheet_names  # noqa: E402

out = []


def say(s=""):
    print(s)
    out.append(s)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx", nargs="?")
    ap.add_argument("--sheet")
    ap.add_argument("--first-row", type=int, default=2)
    ap.add_argument("--try-replace", action="store_true")
    a = ap.parse_args()

    interactive = not a.xlsx or not a.sheet
    if not a.xlsx:
        print("Проверка файла journal.xlsx (сам файл не меняется).")
        print("Совет: путь можно перетащить мышкой из проводника в это окно.")
        a.xlsx = input("Путь к файлу journal.xlsx: ").strip().strip('"')
    path = Path(a.xlsx)
    if not a.sheet:
        try:
            with zipfile.ZipFile(path) as z:
                print("Листы в файле:", ", ".join(sheet_names(z)))
        except Exception as e:
            print(f"Не могу открыть файл: {e}")
            return finish()
        a.sheet = input("Имя листа (например 122025): ").strip()
        ans = input("Файл сейчас открыт в WPS и нужна проверка подмены? (д/н): ").strip().lower()
        a.try_replace = ans in ("д", "y", "да", "yes")

    say(f"katodlog {__version__}, Python {platform.python_version()}, {platform.platform()}")
    say(f"Файл: {path}")
    if not path.exists():
        say("ОШИБКА: файл не найден")
        return finish()
    say(f"Размер: {path.stat().st_size} байт")

    # 1. листы и структура
    try:
        with zipfile.ZipFile(path) as z:
            say(f"Листы: {sheet_names(z)}")
            part = find_sheet_part(z, a.sheet)
            xml = z.read(part)
        say(f"XML листа: {part}, {len(xml)} байт, есть <row>: {b'<row ' in xml}, "
            f"префикс пространства имён x: {b'<x:row' in xml}")
    except Exception as e:
        say(f"ОШИБКА структуры xlsx: {e}")
        return finish()

    # 2. блокировки
    locks = lock_files(path)
    say(f"Служебные файлы блокировки рядом: {[p.name for p in locks] or 'нет'}")
    try:
        with open(path, "r+b"):
            say("Открытие на запись: разрешено (файл НЕ заблокирован для записи)")
    except PermissionError:
        say("Открытие на запись: ЗАПРЕЩЕНО (файл занят программой)")
    except OSError as e:
        say(f"Открытие на запись: ошибка {e}")

    # 3. данные
    cfg = Config(excel_path=str(path), sheet_name=a.sheet, first_data_row=a.first_row, dry_run=False)
    cfg.base_dir = Path(tempfile.mkdtemp())
    data = path.read_bytes()
    try:
        rows = read_rows(data, cfg)
    except ExcelError as e:
        say(f"ОШИБКА чтения: {e}")
        return finish()
    last = max([r.row for r in rows if not is_empty(r.c)], default=0)
    say(f"Всего строк в диапазоне: {len(rows)}, последняя строка с весом в C: {last}")
    say("Строки вокруг (A | B | C | D, тип значения):")
    for r in rows:
        if last - 2 <= r.row <= last + 4:
            say(f"  {r.row}: {r.a!r} | {r.b!r} | {r.c!r} | {r.d!r}   "
                f"({type(r.a).__name__}, {type(r.b).__name__}, {type(r.c).__name__}, {type(r.d).__name__})")

    # формулы в A-D возле конца (data_only=True их скрывает)
    wb = load_workbook(io.BytesIO(data), read_only=True)
    ws = wb[a.sheet]
    ws.reset_dimensions()
    forms = []
    for i, vals in enumerate(ws.iter_rows(min_row=a.first_row, max_col=4, values_only=True)):
        rn = a.first_row + i
        if rn >= last - 2:
            for ci, v in enumerate(vals):
                if isinstance(v, str) and v.startswith("="):
                    forms.append(f"{'ABCD'[ci]}{rn}: {v}")
    say(f"Формулы в A-D возле конца: {forms or 'нет'}")
    wb.close()

    # 4. пробная запись на КОПИИ
    nxt = next((r for r in rows if r.row > last and not all(is_empty(x) for x in (r.a, r.b, r.c, r.d))), None)
    if nxt is None:
        say("Пробная запись: нет заготовленной строки после последней с весом")
    else:
        pack, sheets, day = to_int(nxt.b), to_int(nxt.d), to_date(nxt.a) or date.today()
        say(f"Следующая строка: {nxt.row}, ожидается пачка {pack}, листов {sheets}, дата {day}")
        if pack and sheets:
            tmp = Path(tempfile.mkdtemp())
            copy = tmp / path.name
            shutil.copy2(path, copy)
            c2 = Config(excel_path=str(copy), sheet_name=a.sheet, first_data_row=a.first_row, dry_run=False)
            c2.base_dir = tmp
            w = Weighing("PROBE0001", day, pack, sheets, 2700.0)
            try:
                res = XlsxFileBackend(c2).write(w)
                say(f"Пробная запись в КОПИЮ: OK, {res.describe()}")
                for wn in res.warnings:
                    say(f"  предупреждение: {wn}")
            except ExcelError as e:
                say(f"Пробная запись в копию: ОШИБКА: {e}")
            shutil.rmtree(tmp, ignore_errors=True)

    # 5. подмена файла (по желанию)
    if a.try_replace:
        tmp = path.with_name(path.name + ".probe.tmp")
        try:
            tmp.write_bytes(data)
            os.replace(tmp, path)
            say("Подмена файла точной копией: РАЗРЕШЕНА (Windows даёт заменить открытый файл). "
                "Если файл открыт в WPS, он может спросить про обновление файла.")
        except PermissionError:
            say("Подмена файла: ЗАПРЕЩЕНА (файл держит программа). Это нормально: запись пойдёт в очередь.")
        except OSError as e:
            say(f"Подмена файла: ошибка {e}")
        finally:
            try:
                tmp.unlink()
            except OSError:
                pass
    finish()


def finish():
    Path("probe_report.txt").write_text("\n".join(out), encoding="utf-8")
    print(f"\nОтчёт сохранён: {Path('probe_report.txt').resolve()}")
    if getattr(sys, "frozen", False):  # запущено как exe двойным кликом
        input("\nНажми Enter, чтобы закрыть окно...")


if __name__ == "__main__":
    main()
