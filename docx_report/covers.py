"""Fill a local cover and import the report styles from a Word template."""

import json
import math
import re
from pathlib import Path
from textwrap import wrap
from zipfile import BadZipFile, ZipFile

from docx import Document as open_document
from docx.document import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from lxml.etree import XMLSyntaxError


_ASSETS = Path(__file__).with_name("assets")
_DEFAULTS = {
    "institution": "Университет",
    "department": "Кафедра",
    "city": "Москва",
    "student": "Студент",
    "group": "А-01",
    "reviewer_label": "Работу проверил:",
}
_REPORT_STYLES = (
    "Заголовок 1", "Заголовок 2", "Заголовок 3+", "Заголовок не в содержании",
    "3_обычный", "Основной текст", "6_рисунок", "Иллюстрации",
    "Надпись таблицы", "Содержание таблицы", "Table Grid2", "toc 1", "toc 2", "toc 3",
)


PROFILE_FIELDS = frozenset({"discipline", "teacher", *_DEFAULTS})
REPORT_FIELDS = frozenset({"number", "title", "year"})


def field_name(name):
    if (not isinstance(name, str) or not re.fullmatch(r"[^\W\d][\w.-]*", name)
            or name in {"theme", "cover"}):
        raise ValueError(f"Недопустимое имя реквизита {name!r}")


def field_value(key, value):
    if isinstance(value, list):
        if not value or any(isinstance(item, list) for item in value):
            raise ValueError(f"Поле {key}. Нужен непустой список строк или чисел")
        return [field_value(key, item) for item in value]
    if type(value) is int or (type(value) is float and math.isfinite(value)):
        return str(value)
    if isinstance(value, str) and value.strip() and not re.search(r"[\x00-\x08\x0b-\x1f]", value):
        return value
    raise ValueError(f"Заполните поле {key}. Нужна строка или число")


def load_registry(path: Path | None = None, overrides=None, *, extra_fields=(),
                  custom_profiles=()) -> dict[str, dict]:
    """Additional profiles replace built-in profiles with the same key."""
    registry = json.loads((_ASSETS / "registry.json").read_text(encoding="utf-8"))
    if path is not None:
        extra = json.loads(path.read_text(encoding="utf-8-sig"))
        if not isinstance(extra, dict):
            raise ValueError(f"{path}: нужен JSON-объект с профилями по ключам")
        registry.update(extra)

    registry.update(overrides or {})
    for key, profile in registry.items():
        if not key.strip() or not isinstance(profile, dict):
            raise ValueError(f"Некорректный профиль титула {key!r}")
        unknown = set(profile) - PROFILE_FIELDS - set(extra_fields)
        if unknown:
            raise ValueError(f"Профиль {key!r}: неизвестные поля {', '.join(sorted(unknown))}")
        if key not in custom_profiles:
            profile = _DEFAULTS | profile
            for field in ("discipline", "teacher"):
                if field not in profile:
                    raise ValueError(f"Профиль {key!r}: заполните поле {field}")
        registry[key] = {
            field: field_value(f"{key}.{field}", value)
            for field, value in profile.items()
        }
    return registry


def _import_styles(doc: Document, path: Path) -> None:
    try:
        with ZipFile(path) as template:
            source = parse_xml(template.read("word/styles.xml"))
    except (BadZipFile, KeyError, XMLSyntaxError) as error:
        raise ValueError(f"Не удалось прочитать стили Word из {path}") from error
    if source.tag != qn("w:styles"):
        raise ValueError(f"В {path} нет таблицы стилей Word")

    incoming = {s.name_val: s for s in source.style_lst}
    target = {s.name_val: s for s in doc.styles.element.style_lst}
    missing = [name for name in _REPORT_STYLES if name not in incoming]
    if missing:
        raise ValueError(f"В {path} нет стилей: {', '.join(missing)}")

    # IDs are local to the package. Bind dependencies by name, and keep the
    # native multilevel lists already associated with the corresponding styles.
    ids = {s.styleId: target[name].styleId for name, s in incoming.items() if name in target}
    lists = {"0": "0"}
    for name in _REPORT_STYLES:
        original = incoming[name].xpath("./w:pPr/w:numPr/w:numId/@w:val")
        native = target[name].xpath("./w:pPr/w:numPr/w:numId/@w:val")
        if native and native[0] != "0":
            if not original or original[0] == "0":
                raise ValueError(f"В {path} нет нумерации у стиля «{name}»")
            lists[original[0]] = native[0]

    for name in _REPORT_STYLES:
        style, local = incoming[name], target[name]
        if style.type != local.type:
            raise ValueError(f"В {path} изменён тип стиля «{name}»")
        style.styleId = local.styleId
        for ref in style.xpath("./w:basedOn | ./w:link | ./w:next | .//w:numId"):
            mapping = lists if ref.tag == qn("w:numId") else ids
            value = ref.get(qn("w:val"))
            if value not in mapping:
                raise ValueError(f"Не найдена зависимость {value!r} стиля «{name}» в {path}")
            ref.set(qn("w:val"), mapping[value])
        for tag in style.xpath("./w:rsid | ./w:rPr/w:lang"):
            tag.getparent().remove(tag)
        # Preserve the local language before Word's extension tags (e.g. ligatures).
        for lang in local.xpath("./w:rPr/w:lang"):
            style.get_or_add_rPr().insert(lang.getparent().index(lang), lang)
        doc.styles.element.replace(local, style)


def _fit_title(paragraph, title: str) -> None:
    # PR8 trades one empty line below the title for a second line of text.
    # Let Word wrap the title itself. Estimate only how many spacers to keep.
    lines = sum(len(wrap(line, width=64)) or 1 for line in title.split("\n"))
    spacers = paragraph._p.xpath(
        "following-sibling::w:p[position() <= 2 and not(w:r) and not(w:pPr/w:sectPr)]"
    )
    for spacer in spacers[::-1][:lines - 1]:
        spacer.getparent().remove(spacer)


def make_document(profile: dict, number: str, title: str, year: int, styles: Path,
                  cover: Path | None = None, mapping: dict | None = None,
                  patterns: dict | None = None, fields: dict | None = None) -> Document:
    """Return a fresh document ready for content in its second section."""
    from .placeholders import fill_cover
    if cover and cover != _ASSETS / "cover.docx":
        from .title_template import open_cover
        doc = open_cover(cover)
    else:
        doc = open_document(_ASSETS / "cover.docx")
    if mapping is None:
        if styles != _ASSETS / "cover.docx":
            _import_styles(doc, styles)
    else:
        from .mapping import apply_map
        apply_map(doc, styles, mapping)
    values = _DEFAULTS.copy()
    if cover and cover != _ASSETS / "cover.docx":
        # Old title sheets rely on these two implicit labels. Never invent
        # an institution or person, or silently satisfy a declared rule.
        values = {key: _DEFAULTS[key] for key in ("city", "reviewer_label")
                  if key not in (patterns or {})}
    values.update(profile, number=number, title=title, year=year)
    if fields:
        values.update(fields)
        # An explicit report override must have a target, even without a named rule.
        patterns = {key: "{" + key + "}" for key in fields} | (patterns or {})
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if run.text == "{title}":
                _fit_title(paragraph, title)
    fill_cover(doc, values, patterns)
    return doc
