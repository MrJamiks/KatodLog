from __future__ import annotations

import json
import os
from dataclasses import asdict, dataclass, field, fields
from pathlib import Path


@dataclass
class Config:
    # Excel
    excel_path: str = ""
    sheet_name: str = ""
    col_date: str = "A"
    col_pack: str = "B"
    col_net: str = "C"
    col_sheets: str = "D"
    first_data_row: int = 2
    fill_empty_date: bool = True       # если A пустая, проставить дату
    auto_fill_cells: bool = True       # программа сама ставит дату A, пачку B и листы D (22 нечётная / 23 чётная), если пусто
    respect_lock_files: bool = True    # файл открыт в WPS/Excel (есть ~$ файл) -> ждать
    language: str = "ru"               # ru / en / zh
    # режим и контроль
    dry_run: bool = True               # по умолчанию ничего не пишем
    packs_per_day: int = 12            # 12 или 14, выбирается профилем дня
    day_profile: str = ""
    net_min_kg: float = 500.0
    net_max_kg: float = 6000.0
    deviation_warn_pct: float = 8.0    # отклонение от среднего за день, %
    deviation_min_count: int = 3       # с какой по счёту пачки сравнивать
    min_interval_sec: int = 30         # минимум между взвешиваниями (груз качается), 0 = выключено
    # папки (относительные считаются от папки config.json)
    data_dir: str = "data"
    backup_dir: str = "backup"
    # источник данных: demo (имитация) или none (только ручной ввод).
    # Позже добавится chinese (чтение базы китайской программы).
    source_kind: str = "none"
    # источник «chinese»: файл Data китайской программы (читается копия, только чтение)
    chinese_db_path: str = ""
    chinese_table: str = ""            # пусто = определить автоматически
    chinese_columns: dict = field(default_factory=dict)   # переопределение: {"net": "имя колонки", ...}
    chinese_net_multiplier: float = 1.0   # если вес в базе не в кг (например 0.001 для граммов)
    chinese_start_mode: str = "new"    # new: только новые после запуска; today: подхватить сегодняшние
    # печать (по умолчанию выключена, этикетку печатает китайская программа)
    printer_name: str = ""
    print_enabled: bool = False
    label_width_mm: int = 60
    label_height_mm: int = 40

    # служебное, в файл не пишется
    base_dir: Path = Path(".")

    def path(self, name: str) -> Path:
        p = Path(name)
        return p if p.is_absolute() else self.base_dir / p

    @property
    def journal_path(self) -> Path:
        return self.path(self.data_dir) / "journal.db"

    @property
    def log_dir(self) -> Path:
        return self.path(self.data_dir) / "logs"

    @staticmethod
    def load(path: str | Path) -> "Config":
        path = Path(path)
        cfg = Config()
        if path.exists():
            raw = json.loads(path.read_text(encoding="utf-8"))
            known = {f.name for f in fields(Config)} - {"base_dir"}
            for k, v in raw.items():
                if k in known:
                    setattr(cfg, k, v)
        cfg.base_dir = path.resolve().parent
        return cfg

    def save(self, path: str | Path) -> None:
        path = Path(path)
        d = asdict(self)
        d.pop("base_dir", None)
        tmp = path.with_suffix(".json.tmp")
        tmp.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, path)
