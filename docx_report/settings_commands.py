"""Operations on portable configuration files."""
import json
from pathlib import Path
import yaml

from .config import Settings


def write_config(data, path, schema=None):
    if path.suffix.lower() not in {".yaml", ".yml", ".json"}:
        raise ValueError("Укажите расширение .yaml, .yml или .json")
    if schema and (not schema.strip() or len(schema.splitlines()) != 1 or "\n" in schema or "\r" in schema):
        raise ValueError("Укажите ссылку на схему в одну строку")
    if path.suffix.lower() == ".json":
        if schema:
            data = {"$schema": schema, **data}
        text = json.dumps(data, ensure_ascii=False, indent=2) + "\n"
    else:
        text = yaml.safe_dump(data, sort_keys=False, allow_unicode=True)
        if schema:
            text = f"# yaml-language-server: $schema={schema}\n" + text
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("x", encoding="utf-8") as file:
        file.write(text)
    return {"config": path.absolute()}


def register(commands):
    config = commands.add_parser("config", help="создать и проверить конфигурацию")
    actions = config.add_subparsers(dest="operation", required=True)
    draft = actions.add_parser("import", help="получить черновик настроек из образца DOCX")
    draft.add_argument("--sample", required=True, type=Path)
    draft.add_argument("--cover", type=Path)
    draft.add_argument("--styles", type=Path)
    draft.add_argument("--profile", default="lab")
    draft.add_argument("-o", "--output", required=True, type=Path)
    migrate = actions.add_parser("migrate", help="обновить копию старой конфигурации")
    migrate.add_argument("path", type=Path)
    migrate.add_argument("-o", "--output", required=True, type=Path)
    validate = actions.add_parser("validate", help="проверить профили и файлы без редактора")
    validate.add_argument("path", type=Path, nargs="?")
    show = actions.add_parser("show", help="показать итоговые параметры профиля")
    show.add_argument("--profile", required=True)
    init = actions.add_parser("init", help="сохранить минимальную конфигурацию")
    init.add_argument("path", nargs="?", type=Path, default=Path("config.yaml"))
    init.add_argument("--profile", default="lab")
    init.add_argument("--schema", help="ссылка на JSON Schema относительно файла")


def execute(args):
    if args.operation == "import":
        from .import_config import import_config
        return import_config(args.sample, args.styles, args.cover, args.output, args.profile)
    if args.operation == "migrate":
        return migrate_config(args.path, args.output)
    if args.operation == "validate":
        return validate_config(Settings(args.path or args.config))
    if args.operation == "show":
        settings = Settings(args.config)
        if args.profile not in settings.profiles:
            raise ValueError(f"Выберите профиль из списка: {', '.join(settings.profiles)}")
        return {"config": settings.path, "version": settings.version, "engine": settings.engine,
                "profile": args.profile, "values": settings.profiles[args.profile],
                "templates": settings.templates(args.profile)}
    if args.operation == "init":
        if not args.profile.strip():
            raise ValueError("Укажите непустое имя профиля")
        return write_config({
            "version": 1, "engine": "auto",
            "defaults": {"institution": "Университет", "department": "Кафедра",
                         "student": "Анна Тестова", "group": "А-01", "city": "Казань"},
            "profiles": {args.profile: {"discipline": "Оптика", "teacher": "П. А. Тестов"}},
        }, args.path, args.schema)


def migrate_config(source, output):
    import os
    data = Settings(source).data
    data["version"] = 1

    def rebase(container, key):
        if key in container and not Path(container[key]).expanduser().is_absolute():
            container[key] = Path(os.path.relpath(
                source.parent / container[key], output.parent)).as_posix()

    rebase(data, "registry")
    for group, key in [("themes", "file"), ("covers", "file")]:
        for entry in data.get(group, {}).values():
            rebase(entry, key)
    rebase(data.get("styles", {}), "source")
    return write_config(data, output)


def validate_config(settings):
    from .placeholders import validate_cover
    from .covers import load_registry
    from .render import compose

    for key in settings.profiles:
        settings.templates(key)  # includes the default theme and cover bindings
    for name, (path, rules) in settings.covers.items():
        try:
            validate_cover(path, rules)
        except (ValueError, OSError) as exc:
            raise ValueError(f"covers.{name}. {exc}") from exc
    # Probe styles separately from student data and as-yet unknown report fields.
    probe = dict(profile=load_registry()["navigation"], number="1", title="Тест",
                 year=2026, blocks=[{"type": "h1", "text": "Тест"}])
    from copy import copy
    for theme in [None, *settings.themes]:
        clone = copy(settings)
        clone.defaults = {}
        clone.links = {"probe": (theme, None)}
        try:
            compose(probe, Path.cwd(), **clone.templates("probe"))
        except (ValueError, OSError) as exc:
            raise ValueError(f"themes.{theme or 'default'}. {exc}") from exc
    return {"valid": True, "config": settings.path, "profiles": list(settings.profiles),
            "themes": list(settings.themes), "covers": list(settings.covers)}
