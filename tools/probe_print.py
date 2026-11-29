"""Что уходит на принтер при нажатии «保存» в китайской программе. Ничего не меняет.

Запуск: двойной клик по probe_print.exe, выбрать принтер ZT211, потом сделать одно
взвешивание в китайской программе и нажать «保存». Программа 3 минуты следит за очередью
печати и сохраняет задание. Отчёт: probe_print_report.txt, файлы: probe_job_*.spl.

Совет: если задание успевает исчезнуть до чтения, поставьте очередь принтера на паузу
(Устройства и принтеры -> ZT211 -> «Просмотр очереди» -> Принтер -> «Приостановить печать»),
сделайте «保存», запустите probe_print заново и после отчёта снимите паузу.
"""
import os
import platform
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from katodlog import __version__  # noqa: E402
from katodlog.printing import list_printers_safe  # noqa: E402
from katodlog.spool import analyze_spool  # noqa: E402

out = []


def say(s=""):
    print(s)
    out.append(str(s))


def finish():
    p = Path("probe_print_report.txt").resolve()
    p.write_text("\n".join(out), encoding="utf-8")
    print(f"\nОтчёт сохранён: {p}")
    if getattr(sys, "frozen", False):
        input("\nНажми Enter, чтобы закрыть окно...")


def main():
    say(f"katodlog {__version__}, Python {platform.python_version()}, {platform.platform()}")
    try:
        import win32print
    except ImportError:
        say("pywin32 не установлен, работает только на Windows")
        return finish()
    names, err = list_printers_safe()
    if err:
        say(err)
        return finish()
    say("Принтеры: " + "; ".join(f"{i}) {n}" for i, n in enumerate(names, 1)))
    guess = next((i for i, n in enumerate(names, 1) if "ZT" in n.upper() or "ZEBRA" in n.upper()
                  or "ZDESIGNER" in n.upper()), None)
    ans = input(f"Номер принтера с этикетками [{guess or ''}]: ").strip()
    idx = int(ans) if ans.isdigit() else guess
    if not idx or not (1 <= idx <= len(names)):
        say("Принтер не выбран")
        return finish()
    name = names[idx - 1]
    say(f"Слежу за очередью: {name}")
    say("Сделайте взвешивание и нажмите «保存» в китайской программе. Жду 3 минуты…")

    h = win32print.OpenPrinter(name)
    spool_dir = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "spool" / "PRINTERS"
    jobs = {}         # JobId -> {"data": bytes, "info": dict, "alive": bool}
    denied = False
    end = time.time() + 180
    while time.time() < end:
        try:
            listed = win32print.EnumJobs(h, 0, 50, 2)
        except Exception as e:
            say(f"Не удалось читать очередь: {e}")
            break
        alive = set()
        for j in listed:
            jid = j["JobId"]
            alive.add(jid)
            st = jobs.setdefault(jid, {"data": b"", "info": j, "alive": True})
            if not st["data"] or st["alive"]:
                if jid not in jobs or not st.get("announced"):
                    st["announced"] = True
                    say(f"Задание {jid}: документ={j.get('pDocument')!r}, тип данных={j.get('pDatatype')!r}, "
                        f"размер={j.get('Size')}, страниц={j.get('TotalPages')}, статус={j.get('Status')}")
            f = spool_dir / f"{jid:05d}.SPL"
            try:
                data = f.read_bytes()
                if len(data) >= len(st["data"]):
                    st["data"] = data
            except PermissionError:
                if not denied:
                    denied = True
                    say("Нет прав читать файл очереди. Запустите probe_print.exe от имени администратора "
                        "(правый клик -> Запуск от имени администратора).")
            except FileNotFoundError:
                pass
        for jid, st in jobs.items():
            if jid not in alive and st["alive"]:
                st["alive"] = False
        time.sleep(0.15)
        if jobs and all(not s["alive"] for s in jobs.values()) and time.time() > end - 150:
            break
    win32print.ClosePrinter(h)

    if not jobs:
        say("За 3 минуты заданий печати не появилось. Этикетка печаталась? Возможно, печать идёт не через очередь Windows.")
    for jid, st in jobs.items():
        say("")
        say(f"=== Задание {jid} ===")
        if st["data"]:
            p = Path(f"probe_job_{jid}.spl").resolve()
            p.write_bytes(st["data"])
            say(f"Сохранено: {p}")
            for line in analyze_spool(st["data"]):
                say(line)
        else:
            say("Содержимое прочитать не удалось (задание успело исчезнуть или нет прав).")
    finish()


if __name__ == "__main__":
    main()
