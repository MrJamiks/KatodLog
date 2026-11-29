"""Точечная правка ячеек в xlsx без пересборки файла.

openpyxl при сохранении теряет часть оформления (картинки, расширенное условное
форматирование, часть стилей WPS). Поэтому здесь файл не пересобирается:
меняется только XML нужного листа и только нужные ячейки. Все остальные
части архива копируются байт в байт.

Защита на этом уровне: ячейку, в которой уже что-то есть (значение, формула,
текст), модуль не трогает и бросает PatchError.
"""
from __future__ import annotations

import io
import posixpath
import re
import zipfile
from xml.etree import ElementTree as ET

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


class PatchError(Exception):
    """Файл устроен не так, как ожидалось, или ячейка не пустая. Ничего не записано."""


def col_to_idx(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def sheet_names(zf: zipfile.ZipFile) -> list[str]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    return [s.get("name") for s in wb.iter(f"{{{NS_MAIN}}}sheet")]


def find_sheet_part(zf: zipfile.ZipFile, sheet_name: str) -> str:
    """Путь к XML листа внутри архива, например xl/worksheets/sheet3.xml."""
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rid = None
    for s in wb.iter(f"{{{NS_MAIN}}}sheet"):
        if s.get("name") == sheet_name:
            rid = s.get(f"{{{NS_REL}}}id")
    if rid is None:
        raise PatchError(
            f"Лист «{sheet_name}» не найден. Есть листы: {', '.join(sheet_names(zf))}"
        )
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    for r in rels.iter(f"{{{NS_PKG_REL}}}Relationship"):
        if r.get("Id") == rid:
            target = r.get("Target")
            if target.startswith("/"):
                return target.lstrip("/")
            return posixpath.normpath(posixpath.join("xl", target))
    raise PatchError(f"Не нашёл файл листа «{sheet_name}» в связях книги")


_ROW_OPEN = re.compile(r"<row\b[^>]*>")
_CELL = re.compile(r"<c\b(?P<attrs>[^>/]*)(?:/>|>(?P<body>.*?)</c>)", re.S)
_ATTR = re.compile(r'([\w:]+)="([^"]*)"')
_NONEMPTY = re.compile(r"<v>[^<]+</v>|<f\b|<is\b", re.S)


def _decode(xml: bytes) -> tuple[str, str]:
    m = re.match(rb'<\?xml[^>]*encoding="([^"]+)"', xml)
    enc = m.group(1).decode("ascii") if m else "utf-8"
    return xml.decode(enc), enc


def _find_row(text: str, row: int):
    for m in _ROW_OPEN.finditer(text):
        rm = re.search(r'\sr="(\d+)"', m.group(0))
        if rm and int(rm.group(1)) == row:
            return m
    return None


def _style_above(text: str, col: str, row: int) -> str | None:
    """Стиль (s=) ближайшей ячейки выше в том же столбце. Нужен, если ячейки
    в строке не было вовсе и она создаётся заново."""
    best_row, best_s = 0, None
    for m in _CELL.finditer(text):
        attrs = dict(_ATTR.findall(m.group("attrs")))
        ref = attrs.get("r", "")
        mm = re.fullmatch(rf"{col}(\d+)", ref)
        if mm and "s" in attrs:
            n = int(mm.group(1))
            if best_row < n < row:
                best_row, best_s = n, attrs["s"]
    return best_s


def _new_cell(ref: str, attrs: dict, value: str) -> str:
    keep = [f'{k}="{v}"' for k, v in attrs.items() if k not in ("r", "t")]
    return f'<c r="{ref}"' + ("".join(" " + a for a in keep)) + f"><v>{value}</v></c>"


def patch_sheet_xml(xml: bytes, row: int, edits: dict[str, str],
                    overwrite: frozenset[str] | set[str] = frozenset()) -> bytes:
    """Записать числовые значения в ячейки строки row.

    edits: {"C": "2726", "A": "46345"}. Значения только числовые (строкой).
    По умолчанию ячейка должна быть пустой. Столбцы из overwrite можно перезаписать,
    но только если там простое число (формулы и текст не трогаем никогда).
    Если строки row в листе нет совсем, она создаётся на своём месте.
    """
    text, enc = _decode(xml)
    for col, value in edits.items():
        if not re.fullmatch(r"-?\d+(\.\d+)?", value):
            raise PatchError(f"Недопустимое числовое значение: {value!r}")
        text = _patch_one(text, row, col, value, col in overwrite)
    return text.encode(enc)


def _ensure_row(text: str, row: int) -> str:
    """Создать пустую строку row в sheetData, если её нет (на правильном месте по порядку)."""
    if _find_row(text, row) is not None:
        return text
    sd = re.search(r"<sheetData\s*/>", text)
    if sd:
        return text[: sd.start()] + f'<sheetData><row r="{row}"></row></sheetData>' + text[sd.end():]
    end = text.find("</sheetData>")
    if end < 0:
        raise PatchError("В XML листа нет sheetData")
    before_attrs, insert_at = "", end
    best = 0
    for m in _ROW_OPEN.finditer(text):
        rm = re.search(r'\sr="(\d+)"', m.group(0))
        if not rm:
            continue
        n = int(rm.group(1))
        if n > row:
            insert_at = m.start()
            break
        if n > best:
            best = n
            keep = [f'{k}="{v}"' for k, v in _ATTR.findall(m.group(0))
                    if k in ("ht", "customHeight", "s", "customFormat")]
            before_attrs = "".join(" " + a for a in keep)
    return text[:insert_at] + f'<row r="{row}"{before_attrs}></row>' + text[insert_at:]


def _patch_one(text: str, row: int, col: str, value: str, overwrite: bool = False) -> str:
    ref = f"{col}{row}"
    text = _ensure_row(text, row)
    rm = _find_row(text, row)
    if rm is None:
        raise PatchError(f"В XML листа нет строки {row} (или файл с нестандартным форматом)")
    tag = rm.group(0)
    if tag.endswith("/>"):  # пустая строка вида <row r="5"/>
        opened = tag[:-2].rstrip() + ">"
        text = text[: rm.start()] + opened + "</row>" + text[rm.end():]
        body_start = body_end = rm.start() + len(opened)
    else:
        body_start = rm.end()
        body_end = text.find("</row>", body_start)
        if body_end < 0:
            raise PatchError(f"Строка {row}: не найден конец строки в XML")
    body = text[body_start:body_end]

    cells = list(_CELL.finditer(body))
    for m in cells:
        attrs = dict(_ATTR.findall(m.group("attrs")))
        if attrs.get("r") == ref:
            if m.group("body") and _NONEMPTY.search(m.group("body")):
                b = m.group("body")
                plain = (overwrite and re.search(r"<v>[^<]+</v>", b) and "<f" not in b
                         and "<is" not in b and attrs.get("t") in (None, "n"))
                if not plain:
                    raise PatchError(f"Ячейка {ref} не пустая, перезаписывать нельзя")
            new = _new_cell(ref, attrs, value)
            body = body[: m.start()] + new + body[m.end():]
            return text[:body_start] + body + text[body_end:]

    # ячейки нет: вставляем в правильное место по порядку столбцов
    attrs = {}
    s = _style_above(text, col, row)
    if s is not None:
        attrs["s"] = s
    new = _new_cell(ref, attrs, value)
    pos = len(body)
    for m in cells:
        r = dict(_ATTR.findall(m.group("attrs"))).get("r", "")
        cm = re.match(r"([A-Z]+)", r)
        if cm and col_to_idx(cm.group(1)) > col_to_idx(col):
            pos = m.start()
            break
    body = body[:pos] + new + body[pos:]
    return text[:body_start] + body + text[body_end:]


def rewrite_part(data: bytes, part: str, new_bytes: bytes) -> bytes:
    """Новый zip: все части те же байт в байт, кроме part."""
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            content = new_bytes if info.filename == part else src.read(info.filename)
            dst.writestr(info, content, compress_type=info.compress_type)
    return out.getvalue()
