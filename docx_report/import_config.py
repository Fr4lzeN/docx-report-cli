"""Draft a portable configuration from a document, without copying its author's data."""
import os
import re
from pathlib import Path

from .covers import PROFILE_FIELDS, REPORT_FIELDS, field_name
from .inspect_word import inspect_document, inspect_styles
from .mapping import STYLE_NAMES
from .placeholders import _MARKER, inspect_cover


def _relative(source, output):
    try:
        return Path(os.path.relpath(source.absolute(), output.parent.absolute())).as_posix()
    except ValueError:  # Different Windows drive letters are not relative to each other.
        return str(source.absolute())


def _match_style(role, name, observed, available, warnings):
    kind = "table" if role == "table" else "paragraph"
    candidates = [s for s in available if s["type"] == kind]
    named = [s for s in candidates if s["name"].casefold() == name.casefold()]
    if len(named) == 1:
        return named[0]["name"]
    # A renamed style can still be recognized by a distinctive font and size or color.
    signature = {key: val for key, val in observed.items() if key in ("font", "size", "color")}
    if len(signature) >= 2:
        matches = [s for s in candidates
                   if all(s["properties"].get(key) == val for key, val in signature.items())]
        if len(matches) == 1:
            candidate = matches[0]["name"]
            warnings.append(f"Проверьте {role}. По оформлению предложен стиль «{candidate}»")
            return candidate
    warnings.append(f"Для {role} не найдено однозначное соответствие стилю «{name}»")
    return None


def _styles(info, source, output, warnings):
    available = inspect_styles(source)
    observed = {s["name"]: s["properties"] for s in info["styles"]}
    mapping, overrides = {}, {}
    for role, name in info["roles"].items():
        if role not in STYLE_NAMES:
            warnings.append(f"Роль {role} не поддерживает перенос стиля")
            continue
        direct = info["direct"].get(role, {})
        selected = _match_style(role, name, observed.get(name, {}) | direct, available, warnings)
        if selected:
            mapping[role] = selected
        values = {key: val for key, val in direct.items()
                  if key not in {"line_spacing_pt", "line_rule", "outline_level", "borders"}}
        if "color" in values and not re.fullmatch(r"[a-fA-F0-9]{6}", values["color"]):
            del values["color"]
        if values.get("align") not in {"left", "center", "right", "justify"}:
            values.pop("align", None)
        if values:
            overrides[role] = values
    options = {}
    if mapping:
        # Reusing a complete native style set preserves local base styles, including
        # pagination inherited by the TOC title and the table's implicit font size.
        native = set(STYLE_NAMES.values()) <= {s["name"] for s in available}
        mode = "merge" if native and all(STYLE_NAMES[k] == v for k, v in mapping.items()) else "replace"
        options.update(source=_relative(source, output), mode=mode, map=mapping)
    if overrides:
        options["overrides"] = overrides
    return options


_CONTEXT = {
    "number": r"(?:работа\s*)?№|номер|number",
    "discipline": r"дисциплин[аеы]|предмет|course",
    "student": r"выполнил|студент|автор|student",
    "teacher": r"проверил|преподаватель|руководитель|teacher",
    "title": r"тема|название|title",
    "group": r"группа|group",
    "variant": r"вариант|variant",
    "year": r"год|year",
}


def _bindings(cover, warnings):
    info = inspect_cover(cover)
    warnings.extend(info["ambiguities"])
    fields = {}
    for i, line in enumerate(info["paragraphs"], 1):
        matches = list(_MARKER.finditer(line))
        for match in matches:
            marker = match.group()
            if marker in {"%s", "[%s]"}:
                # Keep the label around an anonymous slot, never the rest of the line.
                prefix = line[:match.start()]
                labels = [(key, label.group()) for key, expr in _CONTEXT.items()
                          if (label := re.search(rf"(?:{expr})[\s:«\"–—-]*$", prefix, re.I))]
                if len(labels) != 1 or len(matches) != 1:
                    warnings.append(f"Уточните поле для {marker} во фрагменте титула {i}")
                    continue
                key, label = labels[0]
                pattern = label + marker
            else:
                key, pattern = marker.strip("{}[]"), marker
            try:
                field_name(key)
            except ValueError:
                warnings.append(f"Задайте имя для метки {marker} во фрагменте титула {i}")
                continue
            if key in fields and fields[key] != pattern:
                warnings.append(f"Несколько образцов для {key}. Уточните соответствие")
                continue
            fields[key] = pattern
    if not fields:
        warnings.append("На титуле не определены метки. Задайте find и replace для старых значений")
    if info["sections"] != 1:
        warnings.append("Проверьте разделы титула. Для стороннего шаблона нужен один раздел")
    return fields


def import_config(sample: Path, styles: Path | None, cover: Path | None, output: Path,
                  profile: str = "lab") -> dict:
    from .settings_commands import write_config

    if not profile.strip():
        raise ValueError("Укажите непустое имя профиля")
    info = inspect_document(sample)
    warnings = list(info["ambiguities"])
    if not info["headings"]:
        warnings.append("Не определены заголовки. Проверьте уровни и сопоставление ролей")
    layout = info["sections"][-1].copy() if info["sections"] else {}
    layout.pop("dimensions_cm", None)
    if not layout.get("paper"):
        warnings.append("Уточните формат бумаги в layout.paper")
    if len(info["sections"]) > 2:
        warnings.append("В образце несколько разделов. Для layout взят последний")
    draft = {"version": 1, "engine": "auto", "layout": layout, "toc": info["toc"],
             "captions": info["captions"]}
    style_options = _styles(info, styles or sample, output, warnings)
    if style_options:
        draft["styles"] = style_options
    values = {}
    if cover:
        rules = _bindings(cover, warnings)
        draft["covers"] = {"imported": {"file": _relative(cover, output), "fields": rules}}
        values["cover"] = "imported"
        required = sorted(set(rules) - REPORT_FIELDS)
        warnings.append("Сверьте реквизиты титула и замените старые значения через find и replace")
    else:
        required = sorted(PROFILE_FIELDS - {"reviewer_label"})
        warnings.append("Нет отдельного титула. Будет использован встроенный бланк")
    if required:
        warnings.append(f"До проверки заполните поля профиля {profile}: {', '.join(required)}")
    values.update(dict.fromkeys(required, ""))
    draft["profiles"] = {profile: values}
    return {**write_config(draft, output), "ambiguities": warnings, "missing_fields": required}
