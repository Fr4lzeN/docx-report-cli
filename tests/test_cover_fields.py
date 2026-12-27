from pathlib import Path

import pytest
import yaml
from docx import Document

from docx_report.config import Settings
from docx_report.covers import make_document


def setup_cover(folder: Path, text: str, rules: dict, profile=None, defaults=None):
    doc = Document()
    doc.add_paragraph(text)
    doc.save(folder / "title.docx")
    config = {
        "covers": {"new": {"file": "title.docx", "fields": rules}},
        "defaults": defaults or {},
        "profiles": {"lab": {"cover": "new", **(profile or {})}},
    }
    path = folder / "test.yaml"
    path.write_text(yaml.safe_dump(config, allow_unicode=True), encoding="utf-8")
    return Settings(path)


def fill(settings):
    params = settings.templates("lab")
    return make_document(settings.profiles["lab"], "7", "Проверка", 2030,
                         params["styles"], params["cover"], params["mapping"],
                         params["patterns"]).paragraphs[0].text


def test_declared_fields_support_flat_values_and_override_defaults(tmp_path):
    settings = setup_cover(tmp_path, "Вариант %s • {курс} • {title}",
                           {"variant": "Вариант %s", "курс": "{курс}"},
                           {"variant": 0}, {"курс": 3, "variant": 6})
    assert fill(settings) == "Вариант 0 • 3 • Проверка"
    assert "student" not in settings.profiles["lab"]


@pytest.mark.parametrize("value", ["", False, float("inf"), {}, "\x00"])
def test_invalid_profile_value(tmp_path, value):
    with pytest.raises(ValueError, match="variant"):
        setup_cover(tmp_path, "{variant}", {"variant": "{variant}"}, {"variant": value})


def test_undeclared_profile_keys_catch_typos(tmp_path):
    with pytest.raises(ValueError, match="varaint"):
        setup_cover(tmp_path, "{variant}", {"variant": "{variant}"}, {"varaint": 5})


def test_required_and_optional_rules(tmp_path):
    rules = {
        "variant": {"pattern": "№[%s]", "required": True},
        "course": {"required": False},
        "room": {"required": False},
    }
    settings = setup_cover(tmp_path, "№[%s] / {course}", rules)
    with pytest.raises(ValueError, match="обязательное.*variant"):
        fill(settings)
    settings.profiles["lab"]["variant"] = "04"
    assert fill(settings) == "№04 / "
    settings.profiles["lab"]["course"] = "III"
    assert fill(settings) == "№04 / III"


def test_explicit_student_required_instead_of_builtin_fallback(tmp_path):
    with pytest.raises(ValueError, match="student"):
        fill(setup_cover(tmp_path, "{student}", {"student": {"required": True}}))


@pytest.mark.parametrize("rule", [
    {"required": "false"}, {"pattern": "%s", "find": "A", "replace": "%s"},
    {"required": True, "unknown": True}, {"find": "A"}, {"pattern": "%s %s"},
])
def test_bad_rule_reported_while_reading_config(tmp_path, rule):
    with pytest.raises(ValueError, match="variant"):
        setup_cover(tmp_path, "{variant}", {"variant": rule})


def test_rule_fallback_used_only_when_profile_and_defaults_omit_value(tmp_path):
    rules = {
        "course": {"default": 2},
        "variant": {"default": 1, "find": "№7", "replace": "№%s"},
        "group": {"pattern": "[группа]", "default": "ИВТ-01"},
    }
    settings = setup_cover(tmp_path, "{course} • №7 • [группа]", rules,
                           {"variant": 4}, {"course": 3})
    assert fill(settings) == "3 • №4 • ИВТ-01"


@pytest.mark.parametrize("value", [None, "", {"variant": 7}, float("nan")])
def test_bad_fallback_rejected(tmp_path, value):
    with pytest.raises(ValueError, match="variant"):
        setup_cover(tmp_path, "{variant}", {"variant": {"default": value}})


def test_multiple_students_and_teachers_keep_order_and_breaks(tmp_path):
    rules = {
        "student": "{student}",
        "teacher": {"separator": ", ", "pattern": "Проверили %s"},
        "group": {"default": ["ПМ-1", "ПМ-2"], "separator": " + "},
    }
    settings = setup_cover(tmp_path, "{student} • Проверили %s • {group}", rules,
                           {"teacher": ["В.", "Г."]}, {"student": ["А.", "Б."]})
    assert fill(settings) == "А.\nБ. • Проверили В., Г. • ПМ-1 + ПМ-2"


@pytest.mark.parametrize("value", [[], ["А.", ""], [["А."]], [None]])
def test_bad_lists_rejected(tmp_path, value):
    with pytest.raises(ValueError, match="student"):
        setup_cover(tmp_path, "{student}", {}, {"student": value})


def report(folder, settings, fields):
    from docx_report.render import compose
    from docx_report.spec import load_spec

    src = folder / "lab.yaml"
    data = {"profile": "lab", "number": 7, "title": "Свет", "fields": fields,
            "blocks": [{"h1": "Раздел"}, "Текст."]}
    src.write_text(yaml.safe_dump(data), encoding="utf-8")
    spec = load_spec(src, settings.profiles)
    doc, _ = compose(spec, folder, **settings.templates("lab"))
    return doc.paragraphs[0].text


def test_per_report_overrides_are_isolated_and_use_actual_rules(tmp_path):
    settings = setup_cover(tmp_path, "№[%s] {student} {course}",
                           {"variant": "№[%s]"}, {"variant": 1, "student": "А."})
    assert report(tmp_path, settings, {"variant": 2, "student": ["Б.", "В."],
                                       "course": "I"}) == "№2 Б.\nВ. I"
    assert report(tmp_path, settings, {"course": "II"}) == "№1 А. II"


@pytest.mark.parametrize("fields", [
    {"number": 1}, {"year": 2031}, {"title": "Тема"}, {"cover": "x"},
    {"theme": "test"}, [], {"studnet": "А."}, {"a": None}, {"a": []},
])
def test_bad_or_unused_report_overrides_rejected(tmp_path, fields):
    settings = setup_cover(tmp_path, "{title}", {})
    with pytest.raises(ValueError):
        report(tmp_path, settings, fields)


def test_unresolved_in_table_and_header_fail_before_any_edits():
    from docx_report.placeholders import fill_cover

    doc = Document()
    p = doc.add_paragraph("{title}")
    cell = doc.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
    cell.add_run("{stud").bold = True
    cell.add_run("net}")
    doc.sections[0].header.paragraphs[0].text = "Вариант {variant}"
    with pytest.raises(ValueError) as error:
        fill_cover(doc, {"title": "Свет", "student": "А."})
    assert "{studnet}" in str(error.value)
    assert "{variant}" in str(error.value)
    assert p.text == "{title}"


@pytest.mark.parametrize("placeholder", [
    "{имя}", "{course.number}", "%s", "[%s]", "[[ФИО студента]]", "{{student}}",
])
def test_unbound_placeholders_on_custom_cover(tmp_path, placeholder):
    settings = setup_cover(tmp_path, "{title} • " + placeholder, {}, {"student": "А."})
    with pytest.raises(ValueError, match="Незаполненные"):
        fill(settings)


def test_literal_braces_in_data_are_not_reparsed(tmp_path):
    settings = setup_cover(tmp_path, "{student}", {}, {"student": "{legal_name} / %s"})
    assert fill(settings) == "{legal_name} / %s"


def test_legacy_city_can_be_required_explicitly(tmp_path):
    assert fill(setup_cover(tmp_path, "{city} {year}", {})) == "Москва 2030"
    with pytest.raises(ValueError, match="city"):
        fill(setup_cover(tmp_path, "{city} {year}", {"city": {"required": True}}))


def test_repeated_anonymous_fields_in_different_cells_are_ambiguous():
    from docx_report.placeholders import fill_cover

    doc = Document()
    table = doc.add_table(rows=2, cols=1)
    for row in table.rows:
        row.cells[0].text = "[%s]"
    with pytest.raises(ValueError, match="Неоднозначная.*student"):
        fill_cover(doc, {"student": "Первый"}, {"student": "[%s]"})
    assert [row.cells[0].text for row in table.rows] == ["[%s]", "[%s]"]


def test_context_disambiguates_slots_and_named_fields_can_repeat(tmp_path):
    rules = {"student": "Автор %s", "teacher": "Руководитель %s"}
    settings = setup_cover(tmp_path, "Автор %s. Руководитель %s. {title} ({title})",
                           rules, {"student": "А", "teacher": "Б"})
    assert fill(settings) == "Автор А. Руководитель Б. Проверка (Проверка)"


def test_duplicate_binding_diagnosed_without_opening_cover(tmp_path):
    with pytest.raises(ValueError, match="Неоднозначная"):
        setup_cover(tmp_path, "[ФИО]", {"student": "[ФИО]", "teacher": "[ФИО]"})


def test_inspect_cover_includes_cells_header_and_ambiguity(tmp_path):
    from docx_report.placeholders import inspect_cover, validate_cover

    doc = Document()
    p = doc.add_paragraph("№[")
    p.add_run("%s]").bold = True
    table = doc.add_table(rows=2, cols=1)
    table.cell(0, 0).text = "Автор %s"
    table.cell(1, 0).text = "Куратор %s"
    doc.sections[0].header.paragraphs[0].text = "{city} {year}"
    path = tmp_path / "title.docx"
    doc.save(path)
    original = path.read_bytes()
    info = inspect_cover(path)
    assert info["sections"] == 1
    assert info["paragraphs"] == ["№[%s]", "Автор %s", "Куратор %s", "{city} {year}"]
    assert info["markers"] == ["[%s]", "%s", "%s", "{city}", "{year}"]
    assert len(info["ambiguities"]) == 1
    assert "2, 3" in info["ambiguities"][0]
    validate_cover(path, {"number": "№[%s]", "student": "Автор %s", "supervisor": "Куратор %s"})
    with pytest.raises(ValueError, match="Незаполненные"):
        validate_cover(path)
    assert path.read_bytes() == original


def test_validate_cover_without_report_checks_rules_not_values(tmp_path):
    from docx_report.placeholders import validate_cover

    setup_cover(tmp_path, "{title} {course}", {})
    path = tmp_path / "title.docx"
    validate_cover(path, {"course": {"required": True}})
    with pytest.raises(ValueError, match="course"):
        validate_cover(path, {"course": "wrong"})
