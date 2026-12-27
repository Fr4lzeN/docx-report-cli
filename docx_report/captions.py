"""Caption templates keep native references and sequence fields editable."""
from .layout import check_keys


_DEFAULTS = {
    "figure": {
        "format": "Рисунок {number} — {caption}",
        "reference": "См. рисунок {number}.",
        "position": "below",
        "numbering": "continuous",
    },
    "table": {
        "format": "Таблица {number} — {caption}",
        "reference": "См. таблицу {number}.",
        "position": "above",
        "numbering": "continuous",
    },
}


def _validate(pattern, path, markers):
    remaining = pattern
    for token in markers:
        if not isinstance(remaining, str) or remaining.count(token) != 1:
            raise ValueError(f"{path}. Укажите ровно одну метку {token}")
        remaining = remaining.replace(token, "")
    if "{" in remaining or "}" in remaining:
        raise ValueError(f"{path}. Доступные метки {', '.join(markers)}")


def caption_formats(options):
    check_keys(options, set(_DEFAULTS), "captions")
    result = {}
    for kind, defaults in _DEFAULTS.items():
        custom = options.get(kind, {})
        check_keys(custom, set(defaults), f"captions.{kind}")
        rule = defaults | custom
        _validate(rule["format"], f"captions.{kind}.format", ["{number}", "{caption}"])
        _validate(rule["reference"], f"captions.{kind}.reference", ["{number}"])
        if rule["position"] not in ("above", "below"):
            raise ValueError(f"В captions.{kind}.position укажите above или below")
        if rule["numbering"] not in ("chapter", "continuous"):
            raise ValueError(f"В captions.{kind}.numbering укажите chapter или continuous")
        result[kind] = rule
    return result
