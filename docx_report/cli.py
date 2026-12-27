"""Build a university report from a YAML or JSON outline."""
import argparse
from pathlib import Path
import subprocess
import sys
import tempfile
from zipfile import ZipFile, BadZipFile
from docx.oxml import parse_xml
from lxml.etree import XMLSyntaxError

import yaml
from pypdf.errors import PdfReadError

from .config import Settings, mapping_file
from .render import compose, publish
from .spec import load_spec


def parser():
    cli = argparse.ArgumentParser(prog="docx-report", description="Сборка отчёта Word по блокам")
    cli.add_argument("--version", action="version", version="%(prog)s 0.1.0")
    cli.add_argument("--config", help="файл YAML/JSON, дефис отключает личные настройки")
    cmds = cli.add_subparsers(dest="action", required=True)
    styles = cmds.add_parser("styles", help="показать имена и ID стилей в DOTX или DOCX")
    styles.add_argument("template", type=Path)
    for name, help_text in [
        ("profiles", "показать реестр титульников"),
        ("init", "создать заготовку YAML"),
        ("check", "проверить блоки, ссылки, стили и файлы без открытия Word"),
        ("build", "собрать DOCX с оглавлением и при необходимости PDF"),
    ]:
        sub = cmds.add_parser(name, help=help_text, description=help_text)
        sub.add_argument("--config", default=argparse.SUPPRESS, help="конфигурация YAML/JSON или -")
        if name != "profiles":
            sub.add_argument("input", type=Path, help="путь к описанию отчёта")
        sub.add_argument("--registry", type=Path, help="дополнительные профили титулов в JSON")
        if name == "init":
            sub.add_argument("--profile", required=True, help="код из profiles")
            sub.add_argument("--number", required=True, help="номер работы без знака №")
            sub.add_argument("--title", required=True, help="тема работы")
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
    if args.input.suffix.lower() not in {".yaml", ".yml"}:
        raise ValueError("Для заготовки укажите расширение .yaml или .yml")
    args.input.parent.mkdir(parents=True, exist_ok=True)
    with args.input.open("x", encoding="utf-8") as file:
        file.write(content)
    print(args.input.absolute())


def _execute(args):
    if args.action == "styles":
        with ZipFile(args.template) as archive:
            root = parse_xml(archive.read("word/styles.xml"))
            if not hasattr(root, "style_lst"):
                raise ValueError("Шаблон не содержит списка стилей")
            for style in root.style_lst:
                if style.name_val:
                    print(f"{style.styleId}\t{style.name_val}")
        return
    settings = Settings(args.config, args.registry)
    profiles = settings.profiles
    if args.action == "profiles":
        for key, profile in profiles.items():
            print(f"{key:14} {profile['discipline']} — {profile['teacher']}")
        return
    if args.action == "init":
        _init(args, profiles)
        return
    spec = load_spec(args.input, profiles)
    templates = settings.templates(spec["profile_name"])
    if args.styles:
        templates["styles"] = args.styles
        templates["mapping"] = None
    if args.style_map:
        templates["mapping"] = mapping_file(args.style_map)
    doc, entries = compose(spec, args.input.parent, **templates)
    if args.action == "check":
        print(f"Проверено блоков {len(spec['blocks'])}, заголовков {len(entries)}")
        return
    dest = args.output or args.input.with_suffix(".docx")
    inputs = [args.input, settings.path, settings.registry, args.style_map,
              templates["styles"], templates["cover"]]
    if dest.resolve() in (p.resolve() for p in inputs if p):
        raise ValueError("Путь к отчёту совпадает с исходным файлом")
    engine, total, pages = publish(doc, entries, dest, args.pdf, args.engine or settings.engine, args.force)
    print(f"{engine} · страниц {total} · содержание обновлено · разделов {len(pages)}")
    print(dest.absolute())
    if args.pdf:
        print(dest.with_suffix(".pdf").absolute())


def main(argv=None):
    args = parser().parse_args(argv)
    try:
        _execute(args)
    except (OSError, ValueError, KeyError, BadZipFile, XMLSyntaxError, yaml.YAMLError,
            PdfReadError, subprocess.TimeoutExpired) as exc:
        print(f"Ошибка. {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
