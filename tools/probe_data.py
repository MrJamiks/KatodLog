"""Проверка файла Data китайской программы. Файл НЕ меняется (читается копия).

Запуск:  python tools\\probe_data.py "D:\\scale_app\\Data"
Или двойной клик по exe: программа спросит путь. Отчёт: probe_data_report.txt.
"""
import math
import platform
import re
import shutil
import sqlite3
import sys
import tempfile
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from katodlog import __version__  # noqa: E402
from katodlog.sources_chinese import (SQLITE_MAGIC, detect_mapping, mapping_ok,  # noqa: E402
                                          row_to_weighing)

out = []
SAMPLE = "01202611190002"      # пример 流水号 из программы; можно передать свой вторым аргументом


def say(s=""):
    print(s)
    out.append(str(s))


def entropy(b: bytes) -> float:
    if not b:
        return 0.0
    n = len(b)
    return -sum(c / n * math.log2(c / n) for c in Counter(b).values())


def search_text(data: bytes, needle: str):
    forms = {"ascii": needle.encode("ascii", "ignore"), "utf-16": needle.encode("utf-16-le")}
    try:
        forms["gbk"] = needle.encode("gbk")
    except UnicodeEncodeError:
        pass
    res = {}
    for name, nb in forms.items():
        pos = [m.start() for m in re.finditer(re.escape(nb), data)][:5]
        if pos:
            res[name] = pos
    return res


def main():
    path = Path(sys.argv[1].strip('"')) if len(sys.argv) > 1 else None
    if path is None:
        print("Проверка файла Data (сам файл не меняется).")
        print("Совет: файл можно перетащить мышкой в это окно.")
        path = Path(input("Путь к файлу Data: ").strip().strip('"'))
    sample = sys.argv[2] if len(sys.argv) > 2 else SAMPLE

    say(f"katodlog {__version__}, Python {platform.python_version()}, {platform.platform()}")
    say(f"Файл: {path}")
    if not path.is_file():
        say("ОШИБКА: файл не найден")
        return finish()
    siblings = sorted(p.name for p in path.parent.iterdir() if p.is_file())[:60]
    say(f"Файлы рядом: {siblings}")
    tmp = Path(tempfile.mkdtemp(prefix="probe_data_"))
    for suffix in ("", "-wal", "-shm", "-journal"):
        s = Path(str(path) + suffix)
        if s.exists():
            shutil.copyfile(s, tmp / ("Data" + suffix))
            say(f"Скопирован {s.name}: {s.stat().st_size} байт")
    db = tmp / "Data"
    raw = db.read_bytes()
    say(f"Размер: {len(raw)} байт, первые 32 байта: {raw[:32].hex(' ')}")
    say(f"Энтропия данных: {entropy(raw[:200000]):.2f} из 8.00 (близко к 8 значит шифрование/сжатие)")
    is_sqlite = raw[:16] == SQLITE_MAGIC
    say(f"Заголовок SQLite format 3: {'ДА' if is_sqlite else 'НЕТ'}")

    hits = search_text(raw, sample)
    say(f"Поиск «{sample}» открытым текстом (позиции): {hits or 'не найден'}")
    for word in ("PROD-1", "GRADE-1", "admin"):
        h = search_text(raw, word)
        say(f"Поиск «{word}»: {h or 'не найден'}")

    if not is_sqlite:
        say("")
        say("Это не обычный SQLite. Пришлите этот отчёт, выберем другой источник (перехват печати или окно).")
        return finish()

    try:
        con = sqlite3.connect(str(db))
        con.row_factory = sqlite3.Row
        tables = [r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")]
    except sqlite3.Error as e:
        say(f"ОШИБКА открытия SQLite: {e} (возможно, зашифрована)")
        return finish()
    say(f"Таблицы: {tables}")
    for t in tables:
        cols = [r[1] for r in con.execute(f'PRAGMA table_info("{t}")')]
        n = con.execute(f'SELECT COUNT(*) FROM "{t}"').fetchone()[0]
        say("")
        say(f"== Таблица {t}: строк {n}, колонки: {cols}")
        m = detect_mapping(cols)
        say(f"   Автоопределение колонок: {m}  (достаточно для работы: {mapping_ok(m)})")
        for r in con.execute(f'SELECT rowid AS _rid, * FROM "{t}" ORDER BY rowid DESC LIMIT 4'):
            d = {k: r[k] for k in r.keys()}
            say("   " + " | ".join(f"{k}={str(v)[:40]!r}" for k, v in d.items()))
            if mapping_ok(m):
                try:
                    w = row_to_weighing(d, m)
                    say(f"   -> разобрано: 流水号 {w.serial}, день {w.day}, пачка {w.pack_no}, листов {w.sheets}, "
                        f"нетто {w.net_kg}, время {w.weighed_at}")
                except Exception as e:
                    say(f"   -> НЕ разобрано: {e}")
    finish()


def finish():
    p = Path("probe_data_report.txt").resolve()
    p.write_text("\n".join(out), encoding="utf-8")
    print(f"\nОтчёт сохранён: {p}")
    if getattr(sys, "frozen", False):
        input("\nНажми Enter, чтобы закрыть окно...")


if __name__ == "__main__":
    main()
