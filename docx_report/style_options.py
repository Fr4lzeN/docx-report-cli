"""Translate report-level style overrides into Word paragraph and font settings."""
import math
import re

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor

from .mapping import STYLE_NAMES


HEADING_ROLES = {"h1", "h2", "h3"}
_ALIGN = {"left": WD_ALIGN_PARAGRAPH.LEFT, "right": WD_ALIGN_PARAGRAPH.RIGHT,
          "center": WD_ALIGN_PARAGRAPH.CENTER, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}
_LENGTHS = {
    "left_cm": ("left_indent", Cm, 0, 100),
    "right_cm": ("right_indent", Cm, 0, 100),
    "first_line_cm": ("first_line_indent", Cm, -100, 100),
    "space_before_pt": ("space_before", Pt, 0, 1584),
    "space_after_pt": ("space_after", Pt, 0, 1584),
}


def _number(value, key, low, high):
    if type(value) not in (int, float) or not low <= value <= high or not math.isfinite(value):
        raise ValueError(f"{key} должен быть числом от {low} до {high}")
    return value


def _set_option(style, key, value):
    font = style.font
    paragraph = style.paragraph_format
    if key in ("italic", "bold", "all_caps", "underline", "page_break_before", "keep_with_next"):
        if type(value) is not bool:
            raise ValueError(f"Для {key} задайте true или false")
        owner = paragraph if key in ("page_break_before", "keep_with_next") else font
        setattr(owner, key, value)
    elif key == "font":
        if not isinstance(value, str) or not value.strip():
            raise ValueError("Укажите имя шрифта в font")
        font.name = value.strip()
    elif key == "size":
        number = _number(value, key, 1, 1638)
        if number * 2 % 1:
            raise ValueError("Шаг размера шрифта size составляет 0,5 пт")
        font.size = Pt(number)
    elif key == "color":
        if not isinstance(value, str) or not re.fullmatch(r"#?[0-9a-fA-F]{6}", value):
            raise ValueError("Укажите color в формате RRGGBB")
        font.color.rgb = RGBColor.from_string(value.lstrip("#"))
    elif key == "align":
        if not isinstance(value, str) or value not in _ALIGN:
            raise ValueError(f"Для align доступны {', '.join(_ALIGN)}")
        paragraph.alignment = _ALIGN[value]
    elif key == "line_spacing":
        # python-docx interprets an integer as an absolute length in EMUs.
        paragraph.line_spacing = float(_number(value, key, 0.1, 100))
    elif key in _LENGTHS:
        attr, unit, low, high = _LENGTHS[key]
        setattr(paragraph, attr, unit(_number(value, key, low, high)))
    else:
        raise ValueError(f"Неизвестный параметр {key}")


def role_style(role):
    return STYLE_NAMES.get(role, "Report role " + role)


def declare_roles(doc, overrides):
    if not isinstance(overrides, dict):
        raise ValueError("styles.overrides должен содержать словарь ролей")
    roles = STYLE_NAMES.copy()
    for role, options in overrides.items():
        if not isinstance(options, dict) or not re.fullmatch(r"[^\W\d][\w-]{0,80}", role):
            raise ValueError(f"Укажите роль и параметры в styles.overrides.{role}")
        if role not in STYLE_NAMES:
            name = role_style(role)
            if name in doc.styles:
                raise ValueError(f"В документе уже есть стиль «{name}» для роли {role}")
            custom = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            custom.base_style = doc.styles[STYLE_NAMES["p"]]
            roles[role] = name
    return roles


def apply_overrides(doc, overrides, roles):
    linked = {}
    for role, options in overrides.items():
        style = doc.styles[roles[role]]
        for key, value in options.items():
            if key == "based_on":
                if not isinstance(value, str) or value not in roles:
                    raise ValueError(f"Неизвестная роль {value!r} в styles.overrides.{role}.based_on")
                parent = doc.styles[roles[value]]
                if parent.type != style.type:
                    raise ValueError(f"Разные типы у ролей {role} и {value} в based_on")
                style.base_style = parent
                if value in HEADING_ROLES and role not in HEADING_ROLES:
                    # Descendants may reuse heading typography without becoming PDF bookmarks.
                    props = style.element.get_or_add_pPr()
                    props.get_or_add_outlineLvl().val = 9
                    props.get_or_add_numPr().get_or_add_numId().val = 0
                    if "page_break_before" not in options:
                        style.paragraph_format.page_break_before = False
                linked[role] = style
                continue
            try:
                _set_option(style, key, value)
            except ValueError as exc:
                raise ValueError(f"styles.overrides.{role}. {exc}") from exc
    for role, style in linked.items():
        seen = set()
        while style is not None:
            if style.style_id in seen:
                raise ValueError(f"Цикл наследования в styles.overrides.{role}.based_on")
            seen.add(style.style_id)
            style = style.base_style
