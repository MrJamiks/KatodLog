from __future__ import annotations

import json
from dataclasses import asdict, dataclass
from datetime import date, datetime


@dataclass(frozen=True)
class Weighing:
    """Одно взвешивание пачки. serial это 流水号, уникальный ключ."""

    serial: str
    day: date              # производственная дата (из данных, не по часам ПК)
    pack_no: int           # 扎号, номер пачки за день
    sheets: int            # 块号, число листов в пачке
    net_kg: float          # 净重
    weighed_at: datetime | None = None
    gross_kg: float | None = None
    tare_kg: float | None = None
    batch: str = ""        # 记录批号
    product: str = ""      # 货品名称
    operator: str = ""     # 称重人

    def to_json(self) -> str:
        d = asdict(self)
        d["day"] = self.day.isoformat()
        d["weighed_at"] = self.weighed_at.isoformat() if self.weighed_at else None
        return json.dumps(d, ensure_ascii=False)

    @staticmethod
    def from_json(s: str) -> "Weighing":
        d = json.loads(s)
        d["day"] = date.fromisoformat(d["day"])
        if d.get("weighed_at"):
            d["weighed_at"] = datetime.fromisoformat(d["weighed_at"])
        return Weighing(**d)
