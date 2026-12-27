"""Functional counterparts to the twelve independent agent tasks.

These are CLI and artifact checks, not scores for an agent. The render suite
requires DOCX_REPORT_RENDER=1 and a working LibreOffice executable.
"""
import json
import os
from io import BytesIO
from zipfile import ZipFile

import pytest
import yaml
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt
from pypdf import PdfReader

from docx_report.cli import main
from docx_report.config import Settings
from docx_report.environment import soffice
from docx_report.render import compose
from docx_report.spec import load_spec


@pytest.fixture
def cli(capsys, monkeypatch, tmp_path):
    monkeypatch.setenv("DOCX_REPORT_CONFIG", "-")
    monkeypatch.chdir(tmp_path)

    def invoke(*args, status=0):
        result = main(["--json", *map(str, args)])
        output = capsys.readouterr()
        assert result == status, output.err or output.out
        if status:
            return json.loads(output.err)["error"]
        return json.loads(output.out)

    return invoke


def save(path, data):
    path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")
    return path


def read(path):
    return yaml.safe_load(path.read_text(encoding="utf-8"))


def materialize(cli, config, path):
    """Run the actual check command and inspect a serialized, reopened DOCX without an editor."""
    cli("--config", config, "check", path)
    settings = Settings(config)
    spec = load_spec(path, settings.profiles)
    doc, _ = compose(spec, path.parent, **settings.templates(spec["profile_name"]))
    buf = BytesIO()
    doc.save(buf)
    return Document(buf)


def report(path, **fields):
    return save(path, {"profile": "lab", "number": 7, "title": "Свет", "year": 2031,
                       "blocks": [{"h1": "Раздел"}, "Текст работы."], **fields})


def test_01_first_start_without_access_to_local_profiles(cli, tmp_path):
    config = tmp_path / "config.yaml"
    cli("config", "init", "--profile", "optics")
    settings = read(config)
    settings["defaults"].update(student="Студент Тестовый", group="ПР-2")
    save(config, settings)
    assert cli("config", "validate", config)["valid"]
    profile = cli("--config", config, "config", "show", "--profile", "optics")
    assert profile["values"]["student"] == "Студент Тестовый"
    path = tmp_path / "report.yaml"
    cli("--config", config, "init", path, "--profile", "optics", "--number", "5", "--title", "Линза")
    source = read(path)
    assert source["title"] == "Линза"
    assert source["number"] == "5"
    assert cli("--config", config, "check", path)["blocks"] == len(source["blocks"])
    assert "optics" not in cli("profiles")


def test_02_ready_profile_needs_only_number_title_and_content(cli, tmp_path):
    config = tmp_path / "course.yaml"
    cli("config", "init", config, "--profile", "lab")
    values = cli("--config", config, "config", "show", "--profile", "lab")["values"]
    before = config.read_bytes()
    for number, title in [(1, "Цвет"), (2, "Отражение")]:
        path = report(tmp_path / f"report-{number}.yaml", number=number, title=title)
        doc = materialize(cli, config, path)
        paragraphs = "\n".join(p.text for p in doc.paragraphs)
        for field in ("student", "teacher", "discipline", "institution"):
            assert values[field] in paragraphs
        assert title in paragraphs and f"№ {number}" in paragraphs
    assert config.read_bytes() == before


@pytest.fixture
def department(tmp_path):
    styles = {"Тема опыта": 19, "Условие задачи": 12, "Название таблицы": 11, "Ячейка": 10}
    doc = Document()
    for name, size in styles.items():
        style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.font.name = "Arial"
        style.font.size = Pt(size)
    buf = BytesIO()
    doc.save(buf)
    path = tmp_path / "Кафедра.dotx"
    with ZipFile(buf) as src, ZipFile(path, "w") as dst:
        for item in src.infolist():
            data = src.read(item)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"wordprocessingml.document.main+xml",
                                    b"wordprocessingml.template.main+xml")
            dst.writestr(item, data)
    return path


def test_03_external_dotx_maps_four_distinct_roles(cli, tmp_path, department):
    names = {row["name"] for row in cli("styles", department)}
    roles = {"h1": "Тема опыта", "p": "Условие задачи",
             "table_caption": "Название таблицы", "cell": "Ячейка"}
    assert set(roles.values()) <= names
    config = save(tmp_path / "config.yaml", {
        "styles": {"source": department.name, "mode": "replace", "map": roles},
    })
    path = report(tmp_path / "task.yaml", profile="navigation", blocks=[
        {"h1": "Описание"}, "План эксперимента.",
        {"table": {"caption": "План", "headers": ["Этап"], "rows": [["Замер"]]}},
    ])
    doc = materialize(cli, config, path)
    elements = [*doc.paragraphs[-4:-2], doc.paragraphs[-1], doc.tables[-1].cell(1, 0).paragraphs[0]]
    assert [p.style.font.size.pt for p in elements] == [19, 12, 11, 10]
    assert all(p.style.font.name == "Arial" for p in elements)
    assert not elements[0].style.font.all_caps


def cover_profile(tmp_path, fields, **values):
    return save(tmp_path / "config.yaml", {
        "covers": {"practical": {"file": "cover.docx", "fields": fields}},
        "profiles": {"lab": {"cover": "practical", **values}},
    })


def test_04_filled_cover_replaces_split_names_and_table_values(cli, tmp_path):
    doc = Document()
    p = doc.add_paragraph("Выполнила Анна ")
    p.add_run("Тестова").bold = True
    doc.add_paragraph("Лабораторная №[%s]")
    cell = doc.add_table(rows=1, cols=1).cell(0, 0)
    cell.text = "Проверил П. А. Примеров"
    template = tmp_path / "cover.docx"
    doc.save(template)
    original = template.read_bytes()
    config = cover_profile(tmp_path, {
        "student": {"find": "Анна Тестова", "replace": "%s"},
        "teacher": {"find": "Проверил П. А. Примеров", "replace": "Проверил %s"},
        "number": "Лабораторная №[%s]",
    }, student="Мария Тестова", teacher="А. Б. Образцов")
    info = cli("inspect", "cover", template)
    assert cell.text in info["paragraphs"]
    doc = materialize(cli, config, report(tmp_path / "task.yaml"))
    assert doc.paragraphs[0].text == "Выполнила Мария Тестова"
    assert doc.paragraphs[1].text == "Лабораторная №7"
    assert doc.tables[0].cell(0, 0).text == "Проверил А. Б. Образцов"
    assert template.read_bytes() == original


@pytest.mark.parametrize("fields,expected", [
    ({}, "Физика / II / 7 / 2031"),
    ({"course": "III", "variant": "07"}, "Физика / III / 07 / 2031"),
    ({"faculty": "Оптика", "variant": 0}, "Оптика / II / 0 / 2031"),
])
def test_05_custom_fields_keep_defaults_and_formatted_values(cli, tmp_path, fields, expected):
    doc = Document()
    doc.add_paragraph("{faculty} / {course} / {variant} / {year}")
    doc.save(tmp_path / "cover.docx")
    config = cover_profile(tmp_path, {
        "faculty": {"required": True}, "course": {"default": "II"}, "variant": "{variant}",
    }, faculty="Физика", variant=7)
    assert cli("config", "validate", config)["valid"]
    task = report(tmp_path / "task.yaml", fields=fields)
    assert materialize(cli, config, task).paragraphs[0].text == expected


def test_06_same_report_accepts_independent_university_policies(cli, tmp_path):
    task = report(tmp_path / "task.yaml")
    original = task.read_bytes()
    for name, font, margin in [("Университет А", 13, 3.2), ("Университет Б", 15, 2.4)]:
        path = tmp_path / name
        path.mkdir()
        template = Document()
        template.add_paragraph(name + " • {title}")
        template.save(path / "cover.docx")
        config = cover_profile(path, {})
        settings = read(config)
        settings.update(styles={"overrides": {"p": {"size": font}}},
                        layout={"margins_cm": {"left": margin}})
        save(config, settings)
        doc = materialize(cli, config, task)
        assert doc.paragraphs[0].text == name + " • Свет"
        assert doc.paragraphs[-1].style.font.size == Pt(font)
        assert doc.sections[-1].left_margin.cm == pytest.approx(margin, abs=0.01)
        assert task.read_bytes() == original


def test_07_recover_a_finished_report_without_copying_the_author(cli, tmp_path):
    examples = tmp_path / "example"
    cli("examples", "init", examples)
    sample = tmp_path / "sample.docx"
    original_config = examples / "university.yaml"
    original_task = examples / "integrator.yaml"
    materialize(cli, original_config, original_task).save(sample)
    before = sample.read_bytes()
    observed = cli("inspect", "document", sample)
    config = tmp_path / "new.yaml"
    details = cli("config", "import", "--sample", sample, "--cover", examples / "title.docx",
                  "--profile", "lab", "-o", config)
    draft = read(config)
    assert "student" in details["missing_fields"]
    assert read(original_config)["defaults"]["student"] not in str(draft)
    assert draft["toc"] == observed["toc"]
    assert draft["captions"] == observed["captions"]
    profile = draft["profiles"]["lab"]
    for field in details["missing_fields"]:
        assert not profile.get(field)
        profile[field] = "Новые данные"
    save(config, draft)
    assert cli("config", "validate", config)["valid"]
    task = save(examples / "updated.yaml", {**read(original_task), "profile": "lab", "number": 2})
    rebuilt = tmp_path / "rebuilt.docx"
    doc = materialize(cli, config, task)
    doc.save(rebuilt)
    assert "Новые данные" in "\n".join(p.text for p in doc.paragraphs)
    comparison = cli("compare", sample, rebuilt)
    # Word's defaults for a table and the TOC title can become explicit in replace mode.
    different = {row["path"] for row in comparison["differences"]}
    assert different <= {"roles.table.size", "roles.toc_title.keep_with_next"}
    # Preserve the built-in page flow for this sample originally authored in merge mode.
    draft["styles"]["mode"] = "merge"
    save(config, draft)
    materialize(cli, config, task).save(rebuilt)
    comparison = cli("compare", sample, rebuilt)
    assert comparison["equal"], comparison["differences"]
    assert sample.read_bytes() == before


@pytest.mark.parametrize("typo,correct", [("profiels", "profiles"), ("themse", "themes")])
def test_08_invalid_config_provides_enough_context_to_repair(cli, tmp_path, typo, correct):
    config = tmp_path / "course.yaml"
    cli("config", "init", config)
    setup = read(config)
    setup[typo] = setup.pop(correct, {})
    save(config, setup)
    original = config.read_bytes()
    error = cli("config", "validate", config, status=2)
    assert typo in error and correct in error
    assert config.read_bytes() == original
    setup[correct] = setup.pop(typo)
    save(config, setup)
    assert cli("config", "validate", config)["valid"]
    assert cli("--config", config, "check", report(tmp_path / "outline.yaml"))["headings"] == 1


@pytest.mark.parametrize("required", ["teacher", "student", "faculty"])
def test_09_missing_identity_blocks_publication_until_provided(cli, tmp_path, required):
    template = Document()
    template.add_paragraph("Реквизит {" + required + "}")
    template.save(tmp_path / "cover.docx")
    config = cover_profile(tmp_path, {required: {"required": True}})
    task = report(tmp_path / "task.yaml")
    before = task.read_bytes()
    error = cli("--config", config, "check", task, status=2)
    assert required in error
    assert required in cli("--config", config, "build", task, "--pdf", "--engine", "libreoffice", status=2)
    assert task.read_bytes() == before
    for extension in (".pdf", ".docx"):
        assert not task.with_suffix(extension).exists()
    save(task, {**read(task), "fields": {required: "Введённое значение"}})
    assert materialize(cli, config, task).paragraphs[0].text == "Реквизит Введённое значение"


render_only = pytest.mark.skipif(
    os.environ.get("DOCX_REPORT_RENDER") != "1" or not soffice(),
    reason="Requires DOCX_REPORT_RENDER=1 and LibreOffice",
)


@pytest.mark.parametrize("render", [False, pytest.param(True, marks=render_only)])
def test_10_long_report_preserves_links_and_cached_page_numbers(cli, tmp_path, render):
    config = tmp_path / "course.yaml"
    cli("config", "init", config)
    blocks = []
    chapters = range(1, 49)
    for i in chapters:
        blocks.extend([
            {"h1": f"Chapter {i:03d}"},
            f"Sample {i:03d}, table {{{{result{i}}}}}.",
            {"table": {"id": f"result{i}", "caption": "Readings",
                       "headers": ["Value"], "rows": [[i]]}},
        ])
    task = report(tmp_path / "outline.yaml", blocks=blocks)
    if render:
        output = cli("--config", config, "build", task, "--pdf", "--engine", "libreoffice")
        doc = Document(output["docx"])
        pages = output["sections"]
        pdf = PdfReader(output["pdf"])
        assert len(pdf.pages) == output["pages"]
        assert len(pages) == len(chapters)
        assert pages == sorted(pages) and pages[0] > 3  # multiple TOC pages
        for i, page in zip(chapters, pages):
            text = "".join(pdf.pages[page - 1].extract_text().split()).lower()
            assert f"sample{i:03d}," in text
    else:
        doc = materialize(cli, config, task)
    marks = doc.element.xpath(".//w:bookmarkStart/@w:name")
    assert len(set(marks)) == len(marks)
    for operation in ("REF", "PAGEREF"):
        targets = [code.split()[1] for code in doc.element.xpath(".//w:instrText/text()")
                   if code.strip().startswith(operation + " ")]
        assert len(targets) == len(set(targets)) == len(chapters)
        assert set(targets) <= set(marks)
    assert [p.text for p in doc.paragraphs if p.text.startswith("Sample")] == [
        f"Sample {i:03d}, table {i}." for i in chapters
    ]
    if render:
        cached = [p.text.rsplit("\t", 1)[-1] for p in doc.paragraphs if p.style.name == "toc 1"]
        assert cached == list(map(str, pages))


@pytest.mark.parametrize("collision", ["docx", "pdf", pytest.param("both", marks=render_only)])
def test_11_repeat_build_preserves_originals_and_does_not_publish_half_a_pair(cli, tmp_path, collision):
    template = tmp_path / "cover.docx"
    doc = Document()
    doc.add_paragraph("Работа {number}")
    doc.save(template)
    config = cover_profile(tmp_path, {})
    task = report(tmp_path / "task.yaml")
    command = ("--config", config, "build", task, "--pdf", "--engine", "libreoffice")
    if collision == "both":
        cli(*command)
    else:
        task.with_suffix("." + collision).write_bytes(b"previous output")
    originals = {p: p.read_bytes() for p in tmp_path.iterdir() if p.is_file()}
    assert "--force" in cli(*command, status=2)
    assert "исходным файлом" in cli(*command, "-o", template, "--force", status=2)
    assert {p: p.read_bytes() for p in tmp_path.iterdir() if p.is_file()} == originals
    if collision == "both":
        dest = tmp_path / "copy.docx"
        cli(*command, "-o", dest)
        assert Document(dest).paragraphs[0].text == "Работа 7"
        assert PdfReader(dest.with_suffix(".pdf")).pages
        assert all(p.read_bytes() == contents for p, contents in originals.items())


def test_12_profile_moves_with_templates_images_and_report(cli, tmp_path, monkeypatch):
    source = tmp_path / "source"
    cli("examples", "init", source)
    destination = tmp_path / "Другой компьютер" / "Проект 2"
    destination.parent.mkdir()
    source.rename(destination)
    config = destination / "university.yaml"
    task = destination / "integrator.yaml"
    # Run outside the moved directory with no path to the old configuration.
    monkeypatch.setenv("DOCX_REPORT_CONFIG", str(config))
    assert cli("config", "validate")["valid"]
    profile = cli("config", "show", "--profile", "navigation")
    assert profile["templates"]["styles"] == str(destination / "department.dotx")
    assert profile["templates"]["cover"] == str(destination / "title.docx")
    assert cli("check", task)["blocks"] == len(read(task)["blocks"])
    doc = materialize(cli, config, task)
    assert profile["values"]["student"] in "\n".join(p.text for p in doc.paragraphs)
    image = (destination / "scope.png").read_bytes()
    assert any(part.blob == image for part in doc.part.package.image_parts)
