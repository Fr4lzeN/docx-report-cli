"""Resolve profiles, Word templates and mappings relative to their configuration."""
import os
from pathlib import Path

import yaml

from .covers import PROFILE_FIELDS, REPORT_FIELDS, _DEFAULTS, field_value, load_registry
from .placeholders import validate_patterns
from .spec import Loader

BUILTIN = Path(__file__).with_name("assets") / "cover.docx"
HOME = Path.home() / ".config" / "docx-report"


def mapping_file(path):
    data = yaml.load(path.read_text(encoding="utf-8-sig"), Loader=Loader)
    if not isinstance(data, dict):
        raise ValueError(f"{path} должен содержать объект YAML или JSON")
    return data


def _only(data, keys, label):
    if not isinstance(data, dict):
        raise ValueError(f"{label} должен быть словарём")
    if extra := set(data) - set(keys):
        raise ValueError(f"{label}. Неизвестные ключи {', '.join(sorted(extra))}. "
                         f"Допустимы {', '.join(sorted(keys))}")


def _path(base, text):
    if not isinstance(text, str) or not text.strip():
        raise ValueError("Укажите путь к файлу шаблона или реестра")
    return base / Path(text).expanduser()


def resource_path(source: Path, output: Path) -> str:
    """Prefer portable paths, falling back to absolute names across Windows drives."""
    source = source.absolute()
    try:
        return Path(os.path.relpath(source, output.parent.absolute())).as_posix()
    except ValueError:
        return str(source)


def _config_path(explicit):
    chosen = explicit or os.environ.get("DOCX_REPORT_CONFIG")
    if chosen:
        return None if str(chosen) == "-" else Path(chosen).expanduser()
    return next((HOME / name for name in ("config.yaml", "config.yml", "config.json")
                 if (HOME / name).is_file()), None)


class Settings:
    def __init__(self, path=None, registry=None):
        self.path = _config_path(path)
        root = self.path.parent if self.path else Path.cwd()
        raw = mapping_file(self.path) if self.path else {}
        if "$schema" in raw:
            from .spec import text
            text(raw.pop("$schema"), "$schema")
        self.data = raw
        self.version = raw.get("version", 1)
        if type(self.version) is not int or self.version != 1:
            raise ValueError(f"Неизвестная версия конфигурации {self.version!r}. Поддерживается version: 1")
        _only(raw, ("version", "profiles", "registry", "themes", "covers", "engine", "defaults",
                    "styles", "layout", "toc", "captions"),
              "Конфигурация")
        self.captions = raw.get("captions", {})
        if not isinstance(self.captions, dict):
            raise ValueError("captions должен содержать словарь")
        self.toc = raw.get("toc", {})
        if not isinstance(self.toc, dict):
            raise ValueError("toc должен содержать словарь")
        self.layout = raw.get("layout", {})
        if not isinstance(self.layout, dict):
            raise ValueError("layout должен содержать словарь")
        style = raw.get("styles", {})
        _only(style, ("source", "map", "mode", "overrides"), "styles")
        if "map" in style and (not isinstance(style["map"], dict) or not style["map"]):
            raise ValueError("styles.map должен быть непустым словарём")
        self.style_source = _path(root, style["source"]) if "source" in style else BUILTIN
        self.style_map = style.get("map")
        self.style_options = {None: style}
        self.engine = raw.get("engine", "auto")
        if self.engine not in ("auto", "libreoffice", "word"):
            raise ValueError("engine должен быть auto, libreoffice или word")
        self.themes = {}
        self.covers = {}
        for collection, options, target in [
            ("themes", ("file", "map", "mode", "overrides"), self.themes),
            ("covers", ("file", "fields"), self.covers),
        ]:
            entries = raw.get(collection, {})
            if not isinstance(entries, dict):
                raise ValueError(f"{collection} должен быть словарём")
            for key, entry in entries.items():
                _only(entry, options, key)
                if collection == "themes":
                    self.style_options[key] = entry
                template = _path(root, entry["file"]) if "file" in entry else BUILTIN
                rules = entry.get(options[1])
                if rules is not None and not isinstance(rules, dict):
                    raise ValueError(f"Для {key} задайте словарь {options[1]}")
                target[key] = (template, rules)
        for name, options in self.style_options.items():
            if not isinstance(options.get("overrides", {}), dict):
                raise ValueError(f"{name or 'styles'}.overrides должен содержать словарь")
            if options.get("mode", "merge") not in ("merge", "replace"):
                raise ValueError(f"{name or 'styles'}.mode должен быть merge или replace")
        self.registry = registry
        if not registry and raw.get("registry") is not None:
            self.registry = _path(root, raw["registry"])
        defaults = raw.get("defaults", {})
        profiles = raw.get("profiles", {})
        if not isinstance(defaults, dict) or not isinstance(profiles, dict):
            raise ValueError("В defaults и profiles нужны словари")
        # A declaration allows a custom key without accepting silent typos in profiles.
        declared = {name for _, rules in self.covers.values() for name in (rules or {})}
        for _, rules in self.covers.values():
            if rules is not None:
                validate_patterns(rules)
        extra = declared - PROFILE_FIELDS - REPORT_FIELDS
        _only(defaults, (*PROFILE_FIELDS, *extra, "theme", "cover"), "defaults")
        for name, value in defaults.items():
            if name not in {"theme", "cover"}:
                field_value(name, value)
        self.links = {}
        fields = {}
        for key, value in profiles.items():
            if not isinstance(value, dict):
                raise ValueError(f"Задайте поля профиля {key}")
            params = defaults | value
            theme = params.pop("theme", None)
            cover = params.pop("cover", None)
            for name, group in [(theme, self.themes), (cover, self.covers)]:
                if name is not None and (not isinstance(name, str) or name not in group):
                    raise ValueError(f"Профиль {key}. Нет шаблона {name}")
            self.links[key] = (theme, cover)
            fields[key] = params
        custom = {key for key, (_, cover) in self.links.items()
                  if cover and self.covers[cover][0] != BUILTIN}
        self.profiles = load_registry(self.registry, fields, extra_fields=extra,
                                      custom_profiles=custom)
        for key in self.profiles.keys() - fields.keys():
            for field in (*_DEFAULTS, *extra):
                if field in defaults:
                    self.profiles[key][field] = field_value(field, defaults[field])
        self.defaults = defaults

    def templates(self, profile):
        theme, cover = self.links.get(profile, (None, None))

        def resolve(name, key, group):
            chosen = name or self.defaults.get(key)
            if chosen is None:
                return BUILTIN, None
            if not isinstance(chosen, str) or chosen not in group:
                raise ValueError(f"Не найден {key} с именем {chosen}")
            return group[chosen]
        theme = theme or self.defaults.get("theme")
        if theme is None:
            styles, mapping = self.style_source, self.style_map
        else:
            styles, mapping = resolve(theme, "theme", self.themes)
        template, patterns = resolve(cover, "cover", self.covers)
        return dict(styles=styles, mapping=mapping, cover=template, patterns=patterns,
                    layout=self.layout, toc=self.toc, captions=self.captions,
                    style_mode=self.style_options[theme].get("mode", "merge"),
                    overrides=self.style_options[theme].get("overrides", {}))
