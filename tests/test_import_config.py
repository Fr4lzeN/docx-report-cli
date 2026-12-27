from pathlib import Path

import pytest
import yaml
from docx import Document
from docx.shared import Cm, Pt

from docx_report.config import Settings
from docx_report.import_config import import_config
from docx_report.placeholders import validate_cover
from docx_report.render import compose
from docx_report.spec import load_spec

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


def sample(path):
    settings = Settings(EXAMPLES / "university.yaml")
    spec = load_spec(EXAMPLES / "integrator.yaml", settings.profiles)
    doc, _ = compose(spec, EXAMPLES, **settings.templates("navigation"))
    doc.save(path)


def test_portable_import_with_renamed_styles_and_slot_bindings(tmp_path):
    original = tmp_path / "example.docx"
    sample(original)
    before = original.read_bytes()
    target = tmp_path / "out" / "draft.yaml"
    result = import_config(original, EXAMPLES / "department.dotx", EXAMPLES / "title.docx",
                           target, "new")
    draft = yaml.safe_load(target.read_text(encoding="utf-8"))
    assert draft["layout"]["paper"] == "A4"
    assert draft["captions"]["table"]["position"] == "above"
    assert draft["toc"] == {"enabled": True, "title": "Содержание", "depth": 3}
    assert draft["styles"]["map"]["h1"] == "Раздел кафедры"
    assert draft["styles"]["map"]["p"] == "Текст курсовой"
    assert (target.parent / draft["styles"]["source"]).resolve() == EXAMPLES / "department.dotx"
    rules = draft["covers"]["imported"]["fields"]
    validate_cover(EXAMPLES / "title.docx", rules)
    assert rules["number"] == "Работа №[%s]"
    assert rules["teacher"] == "Проверил: %s"
    assert set(result["missing_fields"]) == {
        "institution", "department", "discipline", "student", "teacher", "group", "city"}
    assert "Преподаватель" not in target.read_text(encoding="utf-8")
    assert original.read_bytes() == before
    with pytest.raises(FileExistsError):
        import_config(original, None, None, target)


def test_import_without_auxiliary_files_marks_missing_data(tmp_path):
    doc = Document()
    doc.sections[0].left_margin = Cm(2.5)
    doc.add_heading("Section", level=1)
    doc.add_paragraph("Some text").runs[0].font.size = Pt(11)
    doc.save(tmp_path / "source.docx")
    output = tmp_path / "config.json"
    result = import_config(tmp_path / "source.docx", None, None, output)
    data = yaml.safe_load(output.read_text(encoding="utf-8"))
    assert data["styles"]["map"]["h1"] == "heading 1"
    assert data["styles"]["overrides"]["p"]["size"] == 11
    assert data["styles"]["source"] == "source.docx"
    assert data["layout"]["margins_cm"]["left"] == pytest.approx(2.5, abs=.002)
    assert "student" in result["missing_fields"]
    assert data["profiles"]["lab"]["teacher"] == ""
    assert result["ambiguities"]


def test_import_warns_about_ambiguous_template_and_tied_roles(tmp_path):
    doc = Document()
    doc.add_heading("Section", level=1)
    doc.add_paragraph("First")
    doc.add_paragraph("Second", style="Body Text")
    source = tmp_path / "sample.docx"
    doc.save(source)
    sheet = Document()
    sheet.add_paragraph("%s")
    sheet.add_paragraph("%s")
    sheet.add_paragraph("Old Author")
    cover = tmp_path / "title.docx"
    sheet.save(cover)
    target = tmp_path / "config.yaml"
    result = import_config(source, None, cover, target)
    data = target.read_text(encoding="utf-8")
    assert "Old Author" not in data
    assert "p" not in yaml.safe_load(data)["styles"]["map"]
    assert any("роли p" in item for item in result["ambiguities"])
    assert any("повторяется" in item for item in result["ambiguities"])


def test_import_excludes_personal_data_around_anonymous_slot(tmp_path):
    doc = Document()
    doc.add_heading("Section", level=1)
    source = tmp_path / "source.docx"
    doc.save(source)
    sheet = Document()
    sheet.add_paragraph("Old Author, group: %s (Old Place)")
    cover = tmp_path / "cover.docx"
    sheet.save(cover)
    output = tmp_path / "draft.yaml"
    import_config(source, None, cover, output)
    data = output.read_text(encoding="utf-8")
    assert "Old Author" not in data and "Old Place" not in data
    rules = yaml.safe_load(data)["covers"]["imported"]["fields"]
    assert rules == {"group": "group: %s"}
    validate_cover(cover, rules)


def test_reimport_native_styles_preserves_role_formatting(tmp_path):
    from docx_report.inspect_word import compare

    original = tmp_path / "example.docx"
    sample(original)
    target = tmp_path / "draft.yaml"
    result = import_config(original, None, EXAMPLES / "title.docx", target, "navigation")
    draft = yaml.safe_load(target.read_text(encoding="utf-8"))
    draft["profiles"]["navigation"].update(dict.fromkeys(result["missing_fields"], "A"))
    target.write_text(yaml.safe_dump(draft), encoding="utf-8")
    settings = Settings(target)
    spec = load_spec(EXAMPLES / "integrator.yaml", settings.profiles)
    doc, _ = compose(spec, EXAMPLES, **settings.templates("navigation"))
    regenerated = tmp_path / "regenerated.docx"
    doc.save(regenerated)
    assert compare(original, regenerated)["differences"] == []
