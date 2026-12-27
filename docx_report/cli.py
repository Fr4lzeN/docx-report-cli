"""Build a university report from a YAML or JSON outline."""
import argparse
import json
from pathlib import Path
import subprocess
import sys
import tempfile
from zipfile import ZipFile, BadZipFile
from docx.oxml import parse_xml
from lxml.etree import XMLSyntaxError

import yaml
from pypdf.errors import PdfReadError

from . import __version__
from .config import Settings, mapping_file
from .render import compose, publish
from .spec import load_spec


def _emit(args, data, message=None):
    if args.json or message is None:
        print(json.dumps(data, ensure_ascii=False, default=str, indent=2))
    else:
        print(message)


class _Parser(argparse.ArgumentParser):
    def error(self, message):
        raise ValueError(f"{self.prog}. {message}. См. {self.prog} --help")


def parser():
    cli = _Parser(prog="docx-report", description="Сборка отчёта Word по блокам",
                  epilog="Для первого отчёта выгрузите примеры командой docx-report examples init demo, "
                         "затем выполните docx-report --config demo/university.yaml check demo/integrator.yaml")
    cli.add_argument("--json", action="store_true", help="вывод JSON для автоматизации")
    cli.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    cli.add_argument("--config", help="файл YAML/JSON, дефис отключает личные настройки")
    cmds = cli.add_subparsers(dest="action", required=True)
    cmds.add_parser("doctor", help="показать найденные редакторы и окружение")
    examples = cmds.add_parser("examples", help="выгрузить примеры без клонирования репозитория")
    examples.add_argument("operation", choices=["init"])
    examples.add_argument("directory", type=Path)
    skill = cmds.add_parser("skill", help="установить инструкции для агента")
    skill.add_argument("operation", choices=["install"])
    skill.add_argument("--dest", type=Path, help="новый каталог навыка")
    from . import settings_commands
    settings_commands.register(cmds)
    inspect = cmds.add_parser("inspect", help="прочитать оформление и метки шаблона Word")
    inspect.add_argument("kind", choices=["cover", "document", "styles"])
    inspect.add_argument("path", type=Path)
    schema = cmds.add_parser("schema", help="вывести JSON Schema для YAML и JSON")
    schema.add_argument("kind", choices=["config", "report"])
    schema.add_argument("-o", "--output", type=Path, help="новый файл .json для редактора")
    compare = cmds.add_parser("compare", help="сравнить оформление двух DOCX")
    compare.add_argument("before", type=Path)
    compare.add_argument("after", type=Path)
    styles = cmds.add_parser("styles", help="показать имена и ID стилей в DOTX или DOCX")
    styles.add_argument("template", type=Path)
    preview = cmds.add_parser("preview", help="показать стили профиля в пробных DOCX и PDF")
    preview.add_argument("--profile", help="по умолчанию первый из конфигурации или navigation")
    preview.add_argument("--fields", type=Path, help="YAML или JSON с реквизитами титула")
    preview.set_defaults(pdf=True, force=False, registry=None, style_map=None, styles=None)
    preview.add_argument("-o", "--output", type=Path, default=Path("preview.docx"))
    preview.add_argument("--engine", choices=["auto", "word", "libreoffice"])
    for name, help_text in [
        ("profiles", "показать реестр титульников"),
        ("init", "создать заготовку YAML или JSON"),
        ("check", "проверить блоки, ссылки, стили и файлы без открытия Word"),
        ("build", "собрать DOCX с оглавлением и при необходимости PDF"),
    ]:
        sub = cmds.add_parser(name, help=help_text, description=help_text)
        if name != "profiles":
            sub.add_argument("input", type=Path, help="путь к описанию отчёта")
        sub.add_argument("--registry", type=Path, help="дополнительные профили титулов в JSON")
        if name == "init":
            sub.add_argument("--profile", required=True, help="код из profiles")
            sub.add_argument("--number", required=True, help="номер работы без знака №")
            sub.add_argument("--title", required=True, help="тема работы")
            sub.add_argument("--schema", help="ссылка на JSON Schema относительно файла")
        if name in {"build", "check"}:
            sub.add_argument("--styles", type=Path, help="путь к DOTX или DOCX")
            sub.add_argument("--style-map", type=Path, help="имена стилей по ролям в YAML/JSON")
        if name == "build":
            sub.add_argument("-o", "--output", type=Path, help="путь к DOCX")
            sub.add_argument("--engine", choices=["auto", "word", "libreoffice"], default=None,
                             help="по возможности использовать LibreOffice без окон")
            sub.add_argument("--pdf", action="store_true", help="сохранить также PDF")
            sub.add_argument("--force", action="store_true", help="заменить существующие результаты")
    return cli


def _init(args, profiles):
    draft = dict(profile=args.profile, number=args.number, title=args.title, blocks=[
        {"h1": "Выполнение работы"}, {"h2": "Цель работы"}, "Укажите цель работы.",
        {"h2": "Результаты"}, "Опишите полученные результаты.",
        {"conclusion": "Вывод"}, "Сформулируйте вывод по результатам.",
    ])
    content = yaml.safe_dump(draft, allow_unicode=True, sort_keys=False, width=100)
    with tempfile.TemporaryDirectory() as temp:
        path = Path(temp) / "draft.yaml"
        path.write_text(content, encoding="utf-8")
        load_spec(path, profiles)
    from .settings_commands import write_config
    write_config(draft, args.input, args.schema)
    _emit(args, {"path": args.input.absolute()}, args.input.absolute())


def _execute(args):
    if args.action == "doctor":
        from .environment import doctor
        return _emit(args, doctor())
    if args.action == "examples":
        from .bundle import export_examples
        return _emit(args, export_examples(args.directory))
    if args.action == "skill":
        from .bundle import install_skill
        return _emit(args, install_skill(args.dest))
    if args.action == "config":
        from . import settings_commands
        return _emit(args, settings_commands.execute(args))
    if args.action == "inspect":
        from .placeholders import inspect_cover
        from .inspect_word import inspect_document, inspect_styles
        reader = {"cover": inspect_cover, "document": inspect_document, "styles": inspect_styles}
        return _emit(args, reader[args.kind](args.path))
    if args.action == "schema":
        from .schema import schema
        data = schema(args.kind)
        if args.output:
            if args.output.suffix.lower() != ".json":
                raise ValueError("Для схемы укажите расширение .json")
            from .settings_commands import write_config
            write_config(data, args.output)
            return _emit(args, {"path": args.output.absolute()}, args.output.absolute())
        return _emit(args, data)
    if args.action == "compare":
        from .inspect_word import compare
        return _emit(args, compare(args.before, args.after))
    if args.action == "styles":
        with ZipFile(args.template) as archive:
            root = parse_xml(archive.read("word/styles.xml"))
            if not hasattr(root, "style_lst"):
                raise ValueError("Шаблон не содержит списка стилей")
            rows = [{"id": s.styleId, "name": s.name_val, "type": s.get(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type")}
                    for s in root.style_lst if s.name_val]
            _emit(args, rows, "\n".join(f"{r['id']}\t{r['name']}" for r in rows))
        return
    settings = Settings(args.config, args.registry)
    profiles = settings.profiles
    if args.action == "profiles":
        rows = {k: {field: profile.get(field, "") for field in ("discipline", "teacher")}
                for k, profile in profiles.items()}
        _emit(args, rows, "\n".join(
            f"{k:14} {v['discipline']} — {v['teacher']}" for k, v in rows.items()))
        return
    if args.action == "init":
        _init(args, profiles)
        return
    if args.action == "preview":
        from .bundle import bundled
        from .mapping import STYLE_NAMES
        profile = args.profile or next(iter(settings.links), "navigation")
        if profile not in profiles:
            raise ValueError(f"Выберите профиль из списка: {', '.join(profiles)}")
        args.input = bundled("examples") / "integrator.yaml"
        spec = load_spec(args.input, profiles)
        spec.update(profile_name=profile, profile=profiles[profile], title="Предпросмотр оформления")
        templates = settings.templates(profile)
        if args.fields:
            from .covers import REPORT_FIELDS, field_name, field_value
            for key, value in mapping_file(args.fields).items():
                field_name(key)
                if key in REPORT_FIELDS:
                    raise ValueError(f"Не указывайте {key} в --fields")
                spec["fields"][key] = field_value(key, value)
        for role in templates["overrides"]:
            if role not in STYLE_NAMES:
                spec["blocks"].insert(-2, dict(type="p", style=role, text=f"Образец абзаца «{role}»."))
    else:
        spec = load_spec(args.input, profiles)
        templates = settings.templates(spec["profile_name"])
    if args.styles:
        templates["styles"] = args.styles
        templates["mapping"] = None
    if args.style_map:
        templates["mapping"] = mapping_file(args.style_map)
    doc, entries = compose(spec, args.input.parent, **templates)
    if args.action == "check":
        _emit(args, {"blocks": len(spec["blocks"]), "headings": entries.total},
              f"Проверено блоков {len(spec['blocks'])}, заголовков {entries.total}")
        return
    dest = args.output or args.input.with_suffix(".docx")
    inputs = [args.input, settings.path, settings.registry, args.style_map,
              settings.style_source, templates["styles"], templates["cover"]]
    for group in (settings.themes, settings.covers):
        inputs.extend(path for path, _ in group.values())
    for block in spec["blocks"]:
        if block["type"] == "figure":
            paths = [block["path"]] if "path" in block else block.get("images", [])
            inputs.extend(args.input.parent / path for path in paths)
    targets = [dest, dest.with_suffix(".pdf")] if args.pdf else [dest]
    for target in targets:
        for source in filter(None, inputs):
            if (target.resolve() == source.resolve() or
                    (target.exists() and source.exists() and target.samefile(source))):
                raise ValueError("Путь к отчёту совпадает с исходным файлом")
    engine, total, pages = publish(doc, entries, dest, args.pdf, args.engine or settings.engine, args.force)
    paths = {"docx": dest.absolute()}
    if args.pdf:
        paths["pdf"] = dest.with_suffix(".pdf").absolute()
    _emit(args, dict(engine=engine, pages=total, sections=pages, **paths),
          f"{engine} · страниц {total} · заголовков в оглавлении {len(pages)}\n" +
          "\n".join(map(str, paths.values())))


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    try:
        # Recognize the same global options before or after nested commands.
        global_args = _Parser(add_help=False, allow_abbrev=False)
        global_args.add_argument("--config")
        global_args.add_argument("--json", action="store_true")
        opts, remaining = global_args.parse_known_args(argv)
        args = parser().parse_args(remaining, namespace=opts)
        _execute(args)
    except (OSError, ValueError, KeyError, BadZipFile, XMLSyntaxError, yaml.YAMLError,
            PdfReadError, subprocess.TimeoutExpired) as exc:
        print(json.dumps({"error": str(exc)}, ensure_ascii=False) if "--json" in argv
              else f"Ошибка. {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
