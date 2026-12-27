"""Read the report outline. Paths are relative to the file, never to the shell."""
from datetime import date
import math
from pathlib import Path
import re

import yaml
from docx.image.image import Image
from docx.image.exceptions import (
    UnrecognizedImageError, UnexpectedEndOfFileError, InvalidImageStreamError,
)

from .blocks import REFERENCE
from .covers import REPORT_FIELDS, field_name, field_value


class Loader(yaml.SafeLoader):
    def construct_mapping(self, node, deep=False):
        result = {}
        for k, v in node.value:
            key = self.construct_object(k, deep=True)
            if not isinstance(key, str) or key in result:
                raise ValueError(f"Строка {k.start_mark.line + 1}. Неверный или повторный ключ {key!r}")
            result[key] = self.construct_object(v, deep=deep)
        return result


_BLOCKS = {
    "code": {"text", "language"},
    "list": {"items", "ordered", "start"},
    "heading": {"level", "text"},
    "h1": {"text"}, "h2": {"text"}, "h3": {"text"}, "p": {"text", "style"},
    "conclusion": {"text"}, "equation": {"text", "latex", "id"},
    "table": {"caption", "headers", "rows", "id", "mention"},
    "figure": {"caption", "path", "width_cm", "id", "mention"},
}


def text(value, field):
    if not isinstance(value, str) or not value.strip() or re.search(r"[\x00-\x08\x0b-\x1f]", value):
        raise ValueError(f"Поле {field} должно содержать текст")
    return value.strip()


def _block(entry, base):
    if isinstance(entry, str):
        entry = {"p": entry}
    if not isinstance(entry, dict):
        raise ValueError("Ожидается текст или объект блока")
    data = entry.copy()
    if "type" in data:
        kind = data.pop("type")
    elif len(data) == 1:
        kind, payload = data.popitem()
        data = payload.copy() if isinstance(payload, dict) else {"text": payload}
    else:
        raise ValueError("Укажите тип блока одним ключом")
    if not isinstance(kind, str) or kind not in _BLOCKS:
        raise ValueError(f"Неизвестный тип блока {kind!r}. Доступны {', '.join(_BLOCKS)}")
    extra = set(data) - _BLOCKS[kind]
    if extra:
        raise ValueError(f"Лишние поля у {kind} — {', '.join(sorted(extra))}")
    if kind == "heading":
        level = data.pop("level", None)
        if type(level) is not int or not 1 <= level <= 9:
            raise ValueError("Для heading укажите целое число level от 1 до 9")
        kind = f"h{level}"
    if "id" in data and not re.fullmatch(r"[a-zA-Z][a-zA-Z0-9_-]*", text(data["id"], "id")):
        raise ValueError("В id допустимы латинские буквы, цифры, дефис и подчёркивание")
    if "id" in data:
        data["id"] = data["id"].strip()
    if not isinstance(data.get("mention", True), bool):
        raise ValueError("Для mention задайте true или false")
    if kind == "equation" and "latex" in data:
        if "text" in data:
            raise ValueError("Для equation выберите одно поле text или latex")
        data["latex"] = text(data["latex"], "latex")
        return {"type": kind, **data}
    if kind == "code":
        source = data.get("text")
        # Validate controls like text(), but keep indentation and final newlines.
        text(source.replace("\r\n", "\n") if isinstance(source, str) else source, "text")
        if "language" in data:
            data["language"] = text(data["language"], "language")
        return {"type": kind, **data, "text": source.replace("\r\n", "\n")}
    if kind == "list":
        items = data.get("items")
        if not isinstance(items, list) or not items:
            raise ValueError("Для list нужен непустой список items")
        ordered = data.get("ordered", False)
        if not isinstance(ordered, bool):
            raise ValueError("Для ordered задайте true или false")
        start = data.get("start", 1)
        if type(start) is not int or start < 1 or ("start" in data and not ordered):
            raise ValueError("Для start задайте целое число от 1 и ordered: true")
        items = [text(x, "items") for x in items]
        if any("{{" in item or "}}" in item for item in items):
            raise ValueError("Поместите ссылку в текстовый абзац")
        return dict(type=kind, items=items, ordered=ordered, start=start)
    field = "caption" if kind in {"figure", "table"} else "text"
    data[field] = text(data.get(field), field)
    if "style" in data:
        data["style"] = text(data["style"], "style")
    if kind != "p" and ("{{" in data[field] or "}}" in data[field]):
        raise ValueError("Поместите ссылку в текстовый абзац")
    if kind == "figure":
        data["path"] = text(data.get("path"), "path")
        path = base / data["path"]
        if not path.is_file():
            raise ValueError(f"Нет изображения {path}")
        try:
            picture = Image.from_file(str(path))
            if picture.width <= 0 or picture.height <= 0:
                raise ValueError("Пустое изображение")
        except (UnrecognizedImageError, UnexpectedEndOfFileError,
                InvalidImageStreamError, ZeroDivisionError, OSError) as exc:
            raise ValueError(f"Не удалось прочитать изображение {path}. Используйте PNG или JPEG") from exc
        w = data.get("width_cm", 1)
        if type(w) not in (int, float) or not math.isfinite(w) or w <= 0:
            raise ValueError("width_cm должен быть положительным числом")
    if kind == "table":
        cols = data.get("headers")
        rows = data.get("rows")
        if not isinstance(cols, list) or not 1 <= len(cols) <= 63:
            raise ValueError("Для таблицы задайте headers со списком заголовков")
        if not isinstance(rows, list) or not rows:
            raise ValueError("Для таблицы задайте непустой список rows")
        data["headers"] = [text(x, "headers") for x in cols]
        data["rows"] = []
        for i, row in enumerate(rows, 1):
            if not isinstance(row, list) or len(row) != len(cols):
                raise ValueError(f"Строка таблицы {i}. Ожидается {len(cols)} ячеек")
            if any(type(x) not in (str, int, float) and x is not None for x in row):
                raise ValueError(f"Строка таблицы {i}. Нужны строки, числа или null")
            if any(isinstance(x, float) and not math.isfinite(x) for x in row):
                raise ValueError(f"Строка таблицы {i}. Допустимы только конечные числа")
            data["rows"].append(["" if x is None else str(x) for x in row])
        if any("{{" in x or "}}" in x for row in [cols, *data["rows"]] for x in row):
            raise ValueError("Перенесите ссылку из таблицы в текстовый абзац")
    return {"type": kind, **data}


def load_spec(path: Path, profiles: dict) -> dict:
    item = yaml.load(path.read_text(encoding="utf-8-sig"), Loader=Loader)
    if not isinstance(item, dict):
        raise ValueError("Нужен объект с полями profile, number, title и blocks")
    extra = set(item) - {"profile", "number", "title", "year", "blocks", "fields"}
    if extra:
        raise ValueError(f"Неизвестные поля — {', '.join(sorted(extra))}")
    key = text(item.get("profile"), "profile")
    if key not in profiles:
        raise ValueError(f"Неизвестный профиль {key}. Доступны {', '.join(profiles)}")
    fields = item.get("fields", {})
    if not isinstance(fields, dict):
        raise ValueError("Для fields задайте словарь реквизитов")
    for name in fields:
        field_name(name)
        if name in REPORT_FIELDS:
            raise ValueError(f"Поместите {name} в корень отчёта, вне fields")
    fields = {name: field_value(name, value) for name, value in fields.items()}
    number = item.get("number")
    if type(number) is int:
        number = str(number)
    number = text(number, "number")
    if not re.fullmatch(r"\d+(?:[.–-]\d+)*", number):
        raise ValueError("Номер указывается без знака №, например 7 или 6–7")
    title = text(item.get("title"), "title")
    if title.startswith("«") and title.endswith("»"):
        title = text(title[1:-1], "title")
    year = item.get("year", date.today().year)
    if type(year) is not int or not 1000 <= year <= 9999:
        raise ValueError("Укажите четырёхзначный год целым числом без кавычек, например year: 2026")
    if not isinstance(item.get("blocks"), list) or not item["blocks"]:
        raise ValueError("В blocks нужен список блоков")
    blocks, ids, refs = [], set(), set()
    level = 0
    conclusion = False
    for i, entry in enumerate(item["blocks"], 1):
        try:
            block = _block(entry, path.parent)
            kind = block["type"]
            if kind.startswith("h") or kind == "conclusion":
                if conclusion:
                    raise ValueError("После вывода нельзя начинать новый раздел")
                if i > 1 and blocks[-1]["type"].startswith("h") and (kind == "conclusion" or int(kind[1]) <= level):
                    raise ValueError("В предыдущем разделе нет содержимого")
                if kind == "conclusion":
                    conclusion = True
                else:
                    new = int(kind[1])
                    if new > level + 1:
                        raise ValueError("Пропущен уровень заголовка")
                    level = new
            if i == 1 and kind != "h1":
                raise ValueError("Начните с h1")
            if "id" in block:
                if block["id"] in ids:
                    raise ValueError(f"Повтор id {block['id']}")
                ids.add(block["id"])
            if kind == "p":
                refs.update(REFERENCE.findall(block["text"]))
                if "{{" in REFERENCE.sub("", block["text"]) or "}}" in REFERENCE.sub("", block["text"]):
                    raise ValueError("Проверьте ссылку {{id}}")
            blocks.append(block)
        except ValueError as exc:
            raise ValueError(f"Блок {i}. {exc}") from exc
    if blocks[-1]["type"].startswith("h") or blocks[-1]["type"] == "conclusion":
        raise ValueError("Последний раздел пуст")
    if refs - ids:
        raise ValueError(f"Нет блоков для ссылок {', '.join(sorted(refs - ids))}")
    return dict(profile_name=key, profile=profiles[key], number=number, title=title,
                year=year, blocks=blocks, fields=fields)
