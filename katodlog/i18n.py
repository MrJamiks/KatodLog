"""Тексты интерфейса на трёх языках: ru, en, zh.

Переведено окно, история, диалоги и настройки. Сообщения движка (причины отказа записи,
самопроверка, журнал событий) пока только на русском.
Китайский текст написан не носителем: его должен проверить китайскоговорящий коллега.
"""
from __future__ import annotations

LANGS = {"ru": "Русский", "en": "English", "zh": "中文"}
_lang = "ru"

# ключ: (ru, en, zh)
S: dict[str, tuple[str, str, str]] = {
    # --- общее
    "tagline": ("автозапись в Excel", "auto-entry into Excel", "自动录入Excel"),
    "developer": ("Разработчик", "Developer", "开发者"),
    "version": ("версия", "version", "版本"),
    "ok": ("Сохранить", "Save", "保存"),
    "cancel": ("Отмена", "Cancel", "取消"),
    "kg": ("кг", "kg", "公斤"),
    "today": ("Сегодня", "Today", "今天"),
    "history": ("История", "History", "历史"),
    # --- боковая панель
    "state": ("СОСТОЯНИЕ", "STATUS", "状态"),
    "card_source": ("Источник", "Source", "数据源"),
    "card_excel": ("Excel", "Excel", "Excel"),
    "card_printer": ("Принтер", "Printer", "打印机"),
    "card_journal": ("Журнал", "Journal", "日志"),
    "btn_manual": ("Ручной ввод", "Manual entry", "手动录入"),
    "btn_demo": ("Демо", "Demo", "演示"),
    "btn_queue": ("Повторить очередь", "Retry queue", "重试队列"),
    "btn_print": ("Тест печати", "Test print", "测试打印"),
    "btn_report": ("Собрать отчёт", "Make report", "生成报告"),
    "btn_settings": ("Настройки", "Settings", "设置"),
    "mode_dry": ("СУХОЙ ПРОГОН", "DRY RUN", "试运行"),
    "mode_live": ("ЗАПИСЬ В EXCEL ВКЛЮЧЕНА", "WRITING TO EXCEL IS ON", "已开启写入Excel"),
    "demo_allow": ("Разрешить демо писать в Excel (только тестовый файл)",
                   "Allow demo to write to Excel (test file only)", "允许演示写入Excel（仅限测试文件）"),
    # --- экран «Сегодня»
    "last_weighing": ("ПОСЛЕДНЕЕ ВЗВЕШИВАНИЕ", "LAST WEIGHING", "最近一次称重"),
    "wait_first": ("Ожидание первого взвешивания", "Waiting for the first weighing", "等待第一次称重"),
    "day_title": ("ДЕНЬ", "DAY", "当天"),
    "day_count": ("{n} из {total} пачек", "{n} of {total} packs", "{n}/{total} 扎"),
    "day_sum": ("Сумма: {v} кг", "Total: {v} kg", "合计：{v} 公斤"),
    "day_avg": ("Среднее: {v} кг", "Average: {v} kg", "平均：{v} 公斤"),
    "day_avg_none": ("Среднее: —", "Average: —", "平均：—"),
    "tab_weighings": ("Взвешивания", "Weighings", "称重记录"),
    "tab_events": ("Журнал событий", "Event log", "事件日志"),
    "th_time": ("Время", "Time", "时间"),
    "th_pack": ("Пачка", "Pack", "扎号"),
    "th_sheets": ("Листов", "Sheets", "块数"),
    "th_net": ("Нетто, кг", "Net, kg", "净重(公斤)"),
    "th_status": ("Статус", "Status", "状态"),
    "th_row": ("Строка", "Row", "行"),
    "pack_info": ("Пачка {pack} · {sheets} листов · {dt}", "Pack {pack} · {sheets} sheets · {dt}",
                  "第{pack}扎 · {sheets}块 · {dt}"),
    "pause_wait": ("Пауза: следующее взвешивание не раньше чем через {n} с",
                   "Pause: next weighing no sooner than in {n} s", "间隔：{n}秒后才能进行下一次称重"),
    "pause_ok": ("Можно взвешивать следующую пачку", "Ready for the next pack", "可以称下一扎"),
    # --- статусы
    "st_received": ("в очереди", "queued", "排队中"),
    "st_waiting": ("ждёт Excel", "waiting for Excel", "等待Excel"),
    "st_written": ("записано", "written", "已写入"),
    "st_error": ("ошибка", "error", "错误"),
    "st_confirm": ("подтвердить", "confirm", "待确认"),
    "st_skipped": ("пропущено", "skipped", "已跳过"),
    "st_amended": ("исправлено", "edited", "已修改"),
    # --- плашка у последнего веса
    "chip_written": ("Записано в строку {row}", "Written to row {row}", "已写入第{row}行"),
    "chip_dry": ("Сухой прогон: записал бы в строку {row}", "Dry run: would write to row {row}", "试运行：将写入第{row}行"),
    "chip_waiting": ("Ждёт Excel, ничего не потеряно", "Waiting for Excel, nothing is lost", "等待Excel，数据未丢失"),
    "chip_blocked": ("В очереди после проблемной записи", "Queued behind a problem record", "排在问题记录之后"),
    "chip_confirm": ("Нужно подтверждение", "Needs confirmation", "需要确认"),
    "chip_error": ("Ошибка, в Excel не записано", "Error, not written to Excel", "错误，未写入Excel"),
    "chip_dry_error": ("Сухой прогон: записать нельзя", "Dry run: cannot be written", "试运行：无法写入"),
    "chip_dry_confirm": ("Сухой прогон: понадобилось бы подтверждение", "Dry run: would need confirmation", "试运行：需要确认"),
    # --- решения
    "issue_title": ("Требуется решение:", "Decision needed:", "需要处理："),
    "btn_retry": ("Повторить", "Retry", "重试"),
    "btn_confirm": ("Подтвердить запись", "Confirm entry", "确认写入"),
    "btn_skip": ("Пропустить", "Skip", "跳过"),
    "skip_title": ("Пропустить запись", "Skip record", "跳过记录"),
    "skip_text": ("Пропустить взвешивание {serial} (пачка {pack}, {kg} кг)?\n\nВ Excel оно НЕ будет записано. "
                  "Строку нужно будет заполнить вручную, иначе следующие пачки не пройдут сверку.",
                  "Skip weighing {serial} (pack {pack}, {kg} kg)?\n\nIt will NOT be written to Excel. "
                  "You will have to fill that row by hand, otherwise the next packs will fail the check.",
                  "跳过称重 {serial}（第{pack}扎，{kg}公斤）？\n\n不会写入Excel。该行需要手工填写，否则后面的扎无法通过核对。"),
    # --- баннеры
    "ban_stopped": ("Запись остановлена, чтобы не перепутать строки. Решите вопрос ниже.",
                    "Writing is stopped so rows do not get mixed up. Resolve the issue below.",
                    "为避免行错位，已停止写入。请先处理下面的问题。"),
    "ban_queue": ("В очереди {n} записей: Excel сейчас недоступен. Ничего не потеряно, запись повторится автоматически.",
                  "{n} records are queued: Excel is unavailable. Nothing is lost, it will retry automatically.",
                  "队列中有{n}条记录：Excel暂时不可用。数据未丢失，将自动重试。"),
    "ban_done": ("День завершён: {n} пачек, {sum} кг, среднее {avg} кг.",
                 "Day complete: {n} packs, {sum} kg, average {avg} kg.",
                 "当天完成：{n}扎，{sum}公斤，平均{avg}公斤。"),
    "ban_dry": ("Сухой прогон: программа только показывает, что записала бы. В Excel ничего не пишется.",
                "Dry run: the program only shows what it would write. Nothing is written to Excel.",
                "试运行：程序只显示将要写入的内容，不会写入Excel。"),
    # --- история
    "hist_title": ("История взвешиваний", "Weighing history", "称重历史"),
    "hist_search": ("Поиск: номер пачки или 流水号", "Search: pack number or serial", "搜索：扎号或流水号"),
    "hist_all": ("Все статусы", "All statuses", "全部状态"),
    "hist_written_only": ("Только записанные", "Written only", "仅已写入"),
    "hist_problems": ("Проблемные", "Problems only", "仅有问题"),
    "hist_edit": ("Изменить пачку…", "Edit pack…", "修改此扎…"),
    "hist_export": ("Экспорт в CSV", "Export to CSV", "导出CSV"),
    "hist_today": ("Сегодня", "Today", "今天"),
    "hist_hour": ("{h}:00 — {n} шт., {kg} кг", "{h}:00 — {n} pcs, {kg} kg", "{h}:00 — {n}条，{kg}公斤"),
    "hist_day_total": ("{day}: {n} пачек, {kg} кг, среднее {avg} кг", "{day}: {n} packs, {kg} kg, average {avg} kg",
                       "{day}：{n}扎，{kg}公斤，平均{avg}公斤"),
    "hist_empty": ("В этот день взвешиваний нет", "No weighings on this day", "这一天没有称重记录"),
    "hist_pick": ("Выберите строку в таблице, чтобы изменить вес или листы",
                  "Select a row to edit its weight or sheets", "选择一行以修改重量或块数"),
    "hist_saved_csv": ("Сохранено: {p}", "Saved: {p}", "已保存：{p}"),
    "hist_csv_title": ("Сохранить историю", "Save history", "保存历史"),
    # --- исправление
    "edit_title": ("Изменить уже записанную пачку", "Edit an already written pack", "修改已写入的扎"),
    "edit_hint": ("Пачка {pack}, строка {row} в Excel. Изменения попадут и в Excel, и в историю. "
                  "Перед правкой программа сделает копию файла.",
                  "Pack {pack}, Excel row {row}. Changes go to both Excel and history. "
                  "The program makes a copy of the file first.",
                  "第{pack}扎，Excel第{row}行。修改会同时写入Excel和历史记录，修改前会先备份文件。"),
    "edit_kg": ("Нетто, кг", "Net, kg", "净重(公斤)"),
    "edit_sheets": ("Листов", "Sheets", "块数"),
    "edit_save": ("Изменить в Excel", "Change in Excel", "写入修改"),
    "edit_only_written": ("Править можно только пачку, уже записанную в Excel.",
                          "Only a pack already written to Excel can be edited.", "只能修改已写入Excel的扎。"),
    "edit_done": ("Исправлено: {msg}", "Edited: {msg}", "已修改：{msg}"),
    "edit_fail": ("Не удалось изменить:\n{e}", "Could not change:\n{e}", "无法修改：\n{e}"),
    "edit_confirm": ("Заменить в Excel вес {old} → {new} кг, листов {so} → {sn}?\n\nСтрока {row}, пачка {pack}.",
                     "Replace in Excel: weight {old} → {new} kg, sheets {so} → {sn}?\n\nRow {row}, pack {pack}.",
                     "在Excel中改为：重量 {old} → {new} 公斤，块数 {so} → {sn}？\n\n第{row}行，第{pack}扎。"),
    # --- настройки
    "set_title": ("Настройки", "Settings", "设置"),
    "set_language": ("Язык", "Language", "语言"),
    "set_lang_note": ("Язык применяется сразу после сохранения.", "The language applies right after saving.",
                      "语言在保存后立即生效。"),
    "set_excel": ("Файл Excel", "Excel file", "Excel文件"),
    "set_browse": ("Выбрать…", "Browse…", "选择…"),
    "set_sheet": ("Лист", "Sheet", "工作表"),
    "set_refresh": ("Обновить", "Refresh", "刷新"),
    "set_group": ("Профиль дня", "Day profile", "日程方案"),
    "set_packs_day": ("пачек в день:", "packs per day:", "每天扎数："),
    "set_source": ("Источник данных", "Data source", "数据来源"),
    "set_src_demo": ("Демо (имитация, для проверки)", "Demo (simulation, for testing)", "演示（模拟，用于测试）"),
    "set_src_none": ("Нет (только ручной ввод)", "None (manual entry only)", "无（仅手动录入）"),
    "set_src_chinese": ("Китайская программа (файл Data)", "Chinese program (Data file)", "称重软件（Data文件）"),
    "set_data_file": ("Файл Data", "Data file", "Data文件"),
    "set_mode": ("Режим", "Mode", "模式"),
    "set_dry": ("Сухой прогон (ничего не писать в Excel)", "Dry run (write nothing to Excel)", "试运行（不写入Excel）"),
    "set_lock": ("Ждать в очереди, если файл открыт в WPS/Excel", "Queue records while the file is open in WPS/Excel",
                 "文件在WPS/Excel中打开时排队等待"),
    "set_autofill": ("Сама заполнять дату, пачку, листы (22/23)", "Auto-fill date, pack, sheets (22/23)",
                     "自动填写日期、扎号、块数（22/23）"),
    "set_filldate": ("Проставлять дату в A, если она пустая", "Fill the date in A when it is empty", "A列日期为空时自动填写"),
    "set_dev": ("Предупреждать при отклонении", "Warn on deviation", "偏差提醒"),
    "set_interval": ("Пауза между взвешиваниями", "Pause between weighings", "称重间隔"),
    "set_off": ("выключено", "off", "关闭"),
    "set_range": ("Допустимый вес пачки", "Allowed pack weight", "允许的重量范围"),
    "set_to": ("до", "to", "至"),
    "set_printer": ("Принтер", "Printer", "打印机"),
    "set_no_printer": ("— не выбран —", "— none —", "— 未选择 —"),
    "set_print_on": ("Печатать этикетку этой программой (обычно выключено)",
                     "Print the label from this program (normally off)", "由本程序打印标签（通常关闭）"),
    "set_label": ("Размер этикетки", "Label size", "标签尺寸"),
    "set_mm": (" мм", " mm", " 毫米"),
    "set_file_missing": ("Такого файла сейчас нет (возможно, это рабочий ПК, а вы настраиваете дома).\nСохранить настройки всё равно?",
                         "That file does not exist right now (maybe you are setting up at home).\nSave the settings anyway?",
                         "目前找不到该文件（可能在家里设置）。\n仍要保存设置吗？"),
    "set_file_missing_t": ("Файл не найден", "File not found", "找不到文件"),
    "set_weight_err": ("Минимальный вес должен быть меньше максимального.",
                       "The minimum weight must be lower than the maximum.", "最小重量必须小于最大重量。"),
    # --- ручной ввод
    "man_title": ("Ручной ввод", "Manual entry", "手动录入"),
    "man_hint": ("Значения подставлены из следующей строки Excel. Проверьте и введите вес с экрана весов.",
                 "Values are taken from the next Excel row. Check them and enter the weight from the scale display.",
                 "数值取自Excel的下一行。请核对，并输入秤上显示的重量。"),
    "man_date": ("Дата", "Date", "日期"),
    "man_pack": ("Пачка (扎号)", "Pack (扎号)", "扎号"),
    "man_sheets": ("Листов (块号)", "Sheets (块号)", "块号"),
    "man_net": ("Нетто (净重)", "Net (净重)", "净重"),
    "man_serial_ph": ("пусто = создать автоматически", "empty = create automatically", "留空则自动生成"),
    "man_write": ("Записать", "Write", "写入"),
    "man_need_kg": ("Введите вес пачки.", "Enter the pack weight.", "请输入重量。"),
    # --- печать, отчёт
    "tp_title": ("Тест печати", "Test print", "测试打印"),
    "tp_only_win": ("Печать работает только на Windows с установленным pywin32.\nПроверьте это на рабочем ПК.",
                    "Printing works only on Windows with pywin32 installed.\nCheck this on the work PC.",
                    "打印仅在安装了pywin32的Windows上可用。\n请在工作电脑上测试。"),
    "tp_no_printer": ("Принтер не выбран. Выберите его в настройках.", "No printer selected. Choose one in the settings.",
                      "未选择打印机，请在设置中选择。"),
    "tp_ask": ("Напечатать одну тестовую этикетку на «{name}»?\nРазмер {w}×{h} мм (203 dpi, ZPL).",
               "Print one test label on “{name}”?\nSize {w}×{h} mm (203 dpi, ZPL).",
               "在“{name}”上打印一张测试标签？\n尺寸 {w}×{h} 毫米（203 dpi，ZPL）。"),
    "rep_title": ("Отчёт готов", "Report ready", "报告已生成"),
    "rep_text": ("Файл:\n{p}\n\nПринесите его для разбора.", "File:\n{p}\n\nBring it for analysis.", "文件：\n{p}\n\n请带来以便分析。"),
}


def set_lang(code: str) -> None:
    global _lang
    _lang = code if code in LANGS else "ru"


def get_lang() -> str:
    return _lang


def t(key: str, **kw) -> str:
    row = S.get(key)
    if row is None:
        return key
    text = row[{"ru": 0, "en": 1, "zh": 2}[_lang]]
    return text.format(**kw) if kw else text
