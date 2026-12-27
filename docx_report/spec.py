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

from .blocks import REFERENCE, _HEADINGS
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
    "section": {"paper", "orientation", "margins_cm"},
    "include": {"path"},
    "page_break": set(),
    "appendix": {"text"},
    "citation": {"id"},
    "bibliography": {"title", "items"},
    "code": {"text", "language"},
    "list": {"items", "ordered", "start"},
    "heading": {"level", "text"},
    "h1": {"text"}, "h2": {"text"}, "h3": {"text"}, "p": {"text", "style"},
    "conclusion": {"text"}, "equation": {"text", "latex", "id"},
    "table": {"caption", "headers", "rows", "id", "mention", "widths", "merges", "repeat_header"},
    "figure": {"caption", "path", "width_cm", "id", "mention"},
    "figure_group": {"caption", "images", "id", "mention"},
    "chart": {"caption", "categories", "series", "kind", "id", "mention"},
}


def text(value, field):
    if not isinstance(value, str) or not value.strip() or re.search(r"[\x00-\x08\x0b-\x1f]", value):
        raise ValueError(f"Поле {field} должно содержать текст")
    return value.strip()


def _validate_table_layout(data, rows, cols):
    repeated = data.get("repeat_header", True)
    if not isinstance(repeated, bool):
        raise ValueError("Для repeat_header задайте true или false")
    if "widths" in data:
        weights = data["widths"]
        if (not isinstance(weights, list) or len(weights) != cols or
                any(type(x) not in (int, float) or not 0 < x <= 1e9 for x in weights)):
            raise ValueError(f"В widths нужны {cols} положительных весов до 10⁹")
    merges = data.get("merges", [])
    if not isinstance(merges, list):
        raise ValueError("В merges нужен список диапазонов")
    occupied = set()
    for cell_range in merges:
        if (not isinstance(cell_range, list) or len(cell_range) != 4 or
                any(type(x) is not int for x in cell_range)):
            raise ValueError("В merges укажите [строка, столбец, строка, столбец] от 1")
        top, left, bottom, right = cell_range
        if not (1 <= top <= bottom <= rows and 1 <= left <= right <= cols
                and (top, left) != (bottom, right)):
            raise ValueError(f"Некорректный диапазон merges {cell_range}")
        if repeated and top == 1 and bottom > 1:
            raise ValueError("Нельзя объединять повторяемую шапку с данными")
        for r in range(top, bottom + 1):
            for c in range(left, right + 1):
                if (r, c) in occupied:
                    raise ValueError(f"Пересекаются диапазоны merges в ячейке {r}, {c}")
                occupied.add((r, c))


def _chart(data):
    kind = data.get("kind", "line")
    if kind not in ("line", "bar"):
        raise ValueError("Для chart выберите kind: line или bar")
    categories = data.get("categories")
    if not isinstance(categories, list) or not categories:
        raise ValueError("Для chart задайте непустой список categories")
    labels = []
    for item in categories:
        if type(item) in (float, int) and math.isfinite(item):
            item = str(item)
        labels.append(text(item, "categories"))
    series = data.get("series")
    if not isinstance(series, list) or not series:
        raise ValueError("Для chart задайте непустой список series")
    lines = []
    for item in series:
        if not isinstance(item, dict) or set(item) != {"name", "values"}:
            raise ValueError("Для ряда chart задайте name и values")
        values = item["values"]
        if (not isinstance(values, list) or len(values) != len(labels)
                or any(type(v) not in (int, float) or not math.isfinite(v) for v in values)):
            raise ValueError(f"В values должно быть {len(labels)} конечных чисел")
        lines.append(dict(name=text(item["name"], "name"), values=values))
    options = {k: data[k] for k in ("caption", "id", "mention") if k in data}
    return dict(type="figure", chart=dict(kind=kind, categories=labels, series=lines), **options)


def _identifier(value):
    value = text(value, "id")
    if not re.fullmatch(r"[a-zA-Z][a-zA-Z0-9_-]*", value):
        raise ValueError("В id допустимы латинские буквы, цифры, дефис и подчёркивание")
    return value


def _bibliography(data):
    title = text(data.get("title", "Список литературы"), "title")
    items = data.get("items")
    if not isinstance(items, list) or not items:
        raise ValueError("Для bibliography задайте непустой список items")
    sources = []
    for item in items:
        if not isinstance(item, dict) or set(item) != {"id", "text"}:
            raise ValueError("Для каждого источника укажите id и text")
        sources.append(dict(type="source", id=_identifier(item["id"]), text=text(item["text"], "text")))
    if any("{{" in value or "}}" in value for value in [title, *(s["text"] for s in sources)]):
        raise ValueError("Поместите ссылку в текстовый абзац")
    return dict(type="bibliography", text=title, items=sources)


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
        field = "path" if kind == "include" else "text"
        data = payload.copy() if isinstance(payload, dict) else {field: payload}
    else:
        raise ValueError("Укажите тип блока одним ключом")
    if not isinstance(kind, str) or kind not in _BLOCKS:
        raise ValueError(f"Неизвестный тип блока {kind!r}. Доступны {', '.join(_BLOCKS)}")
    if kind == "page_break" and set(data) == {"text"} and data["text"] is True:
        data.clear()
    extra = set(data) - _BLOCKS[kind]
    if extra:
        raise ValueError(f"Лишние поля у {kind} — {', '.join(sorted(extra))}")
    if kind == "include":
        return dict(type=kind, path=text(data.get("path"), "path"))
    if kind == "section":
        return {"type": kind, **data}
    if kind == "page_break":
        return {"type": kind}
    if kind == "heading":
        level = data.pop("level", None)
        if type(level) is not int or not 1 <= level <= 9:
            raise ValueError("Для heading укажите целое число level от 1 до 9")
        kind = f"h{level}"
    if "id" in data:
        data["id"] = _identifier(data["id"])
    if kind == "bibliography":
        return _bibliography(data)
    if kind == "citation":
        if "id" not in data:
            raise ValueError("Для citation укажите id источника")
        return dict(type=kind, source=data["id"])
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
    field = "caption" if kind in {"figure", "figure_group", "chart", "table"} else "text"
    data[field] = text(data.get(field), field)
    if "style" in data:
        data["style"] = text(data["style"], "style")
    if kind != "p" and ("{{" in data[field] or "}}" in data[field]):
        raise ValueError("Поместите ссылку в текстовый абзац")
    if kind == "chart":
        return _chart(data)
    if kind == "figure_group":
        images = data.get("images")
        if not isinstance(images, list) or len(images) < 2:
            raise ValueError("Для figure_group укажите не менее двух путей images")
        data["images"] = [_block({"figure": {"path": image, "caption": data["caption"]}},
                                 base)["path"] for image in images]
        # Groups and individual pictures use the same reference sequence.
        return {"type": "figure", **data}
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
        _validate_table_layout(data, len(rows) + 1, len(cols))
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


def _expand(entries, path, ancestors=()):
    """Keep local paths and block numbers in errors while sharing one reference scope."""
    location = path.resolve()
    if location in ancestors:
        raise ValueError("Цикл include. " + " → ".join(p.name for p in (*ancestors, location)))
    if len(ancestors) >= 64:
        raise ValueError("Слишком глубокая вложенность include (максимум 64 файла)")
    for i, entry in enumerate(entries, 1):
        try:
            block = _block(entry, path.parent)
            if block["type"] == "include":
                source = path.parent / block["path"]
                if source.suffix.lower() not in (".yaml", ".yml", ".json"):
                    raise ValueError("Для include укажите файл YAML или JSON")
                nested = yaml.load(source.read_text(encoding="utf-8-sig"), Loader=Loader)
                if isinstance(nested, dict) and set(nested) == {"blocks"}:
                    nested = nested["blocks"]
                if not isinstance(nested, list) or not nested:
                    raise ValueError(f"{source}. Для include нужен непустой список блоков")
                yield from _expand(nested, source, (*ancestors, location))
            else:
                if ancestors and block["type"] == "figure":
                    if "path" in block:
                        block["path"] = str(path.parent.absolute() / block["path"])
                    if "images" in block:
                        block["images"] = [str(path.parent.absolute() / p) for p in block["images"]]
                yield block
        except (OSError, ValueError, yaml.YAMLError) as exc:
            raise ValueError(f"{path.name}. Блок {i}. {exc}") from exc


def load_spec(path: Path, profiles: dict) -> dict:
    item = yaml.load(path.read_text(encoding="utf-8-sig"), Loader=Loader)
    if not isinstance(item, dict):
        raise ValueError("Нужен объект с полями profile, number, title и blocks")
    if "$schema" in item:
        text(item.pop("$schema"), "$schema")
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
    sources = set()
    citations = set()
    level = 0
    conclusion = False
    for i, block in enumerate(_expand(item["blocks"], path), 1):
        try:
            kind = block["type"]
            breaks = {"section", "page_break"}
            if kind in breaks and blocks and blocks[-1]["type"] in breaks:
                raise ValueError("Повтор page_break или section создаст пустую страницу")
            if kind in _HEADINGS and blocks and blocks[-1]["type"] in _HEADINGS:
                previous = blocks[-1]["type"]
                if not previous.startswith("h") or _HEADINGS[kind] <= _HEADINGS[previous]:
                    raise ValueError("В предыдущем разделе нет содержимого")
            if kind == "bibliography":
                if sources:
                    raise ValueError("Повтор блока bibliography")
                for source in block["items"]:
                    if source["id"] in ids:
                        raise ValueError(f"Повтор id {source['id']}")
                    ids.add(source["id"])
                    sources.add(source["id"])
            if kind.startswith("h") or kind == "conclusion":
                if conclusion:
                    raise ValueError("После вывода нельзя начинать новый раздел")
                if kind == "conclusion":
                    conclusion = True
                else:
                    new = int(kind[1])
                    if new > level + 1:
                        raise ValueError("Пропущен уровень заголовка")
                    level = new
            if i == 1 and kind != "h1":
                raise ValueError("Начните с h1")
            if kind == "citation":
                citations.add(block["source"])
                block = {"type": "p", "text": "[{{" + block["source"] + "}}]"}
            if "id" in block:
                if block["id"] in ids:
                    raise ValueError(f"Повтор id {block['id']}")
                ids.add(block["id"])
            if kind == "p":
                refs.update(REFERENCE.findall(block["text"]))
                if "{{" in REFERENCE.sub("", block["text"]) or "}}" in REFERENCE.sub("", block["text"]):
                    raise ValueError("Проверьте ссылку {{id}}")
            items = block.pop("items") if kind == "bibliography" else []
            blocks.append(block)
            blocks.extend(items)
        except ValueError as exc:
            raise ValueError(f"Блок {i}. {exc}") from exc
    if blocks[-1]["type"] in {"page_break", "section"}:
        raise ValueError("После page_break или section нужен блок с содержимым")
    if blocks[-1]["type"] in _HEADINGS:
        raise ValueError("Последний раздел пуст")
    if citations - sources:
        raise ValueError(f"Нет источников bibliography для citation {', '.join(sorted(citations - sources))}")
    if refs - ids:
        raise ValueError(f"Нет блоков для ссылок {', '.join(sorted(refs - ids))}")
    return dict(profile_name=key, profile=profiles[key], number=number, title=title,
                year=year, blocks=blocks, fields=fields)
