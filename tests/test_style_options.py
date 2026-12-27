import json
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt

from docx_report.config import Settings
from docx_report.render import compose
from docx_report.spec import load_spec


EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


def build(tmp_path, **options):
    settings_path = tmp_path / "cfg.json"
    settings_path.write_text(json.dumps(options), encoding="utf-8")
    settings = Settings(settings_path)
    spec = load_spec(EXAMPLES / "integrator.yaml", settings.profiles)
    return compose(spec, EXAMPLES, **settings.templates(spec["profile_name"]))[0]


@pytest.mark.parametrize("filename", ["styles.dotx", "styles.docx"])
def test_standalone_style_source(tmp_path, filename):
    if filename.endswith(".docx"):
        source = Document()
        source.styles.add_style("Текст курсовой", 1).font.size = Pt(13)
        source.save(tmp_path / filename)
    else:
        (tmp_path / filename).write_bytes((EXAMPLES / "department.dotx").read_bytes())
    doc = build(tmp_path, styles={"source": filename, "map": {"p": "Текст курсовой"}})
    assert doc.styles["3_обычный"].font.size == Pt(13)


def test_profile_theme_supersedes_generic_source(tmp_path):
    doc = build(tmp_path, styles={"source": "not-used.dotx"},
                defaults={"theme": "dept"},
                themes={"dept": {"file": str(EXAMPLES / "department.dotx"),
                                 "map": {"h1": "Раздел кафедры"}}})
    assert doc.styles["Заголовок 1"].font.size == Pt(17)


@pytest.mark.parametrize("styles", [{"map": {}}, {"map": True}, {"unknown": 1}, {"mode": "bad"}])
def test_invalid_styles(tmp_path, styles):
    with pytest.raises(ValueError, match="styles"):
        build(tmp_path, styles=styles)


@pytest.mark.parametrize("mode,expected", [("merge", True), ("replace", None)])
def test_replace_drops_local_emphasis_but_keeps_list(tmp_path, mode, expected):
    source = Document()
    source.styles.add_style("Plain", 1).font.size = Pt(19)
    source.save(tmp_path / "source.docx")
    doc = build(tmp_path, styles={"source": "source.docx", "mode": mode, "map": {"h1": "Plain"}})
    h1 = doc.styles["Заголовок 1"]
    assert h1.font.bold is expected
    assert h1.font.all_caps is expected
    assert h1.font.size == Pt(19)
    assert h1.element.pPr.numPr.numId.val > 0
    assert h1.paragraph_format.page_break_before


def test_yaml_overrides_after_import(tmp_path):
    doc = build(tmp_path, styles={
        "source": str(EXAMPLES / "department.dotx"), "map": {"p": "Текст курсовой"},
        "overrides": {"p": {"font": "Georgia", "size": 12.5, "color": "aabbcc", "bold": False,
                            "line_spacing": 2, "left_cm": 2, "space_before_pt": 12,
                            "align": "right", "keep_with_next": False}}})
    style = doc.styles["3_обычный"]
    assert style.font.name == "Georgia"
    assert not style.font.bold
    assert style.font.size.pt == 12.5
    assert str(style.font.color.rgb) == "AABBCC"
    assert style.paragraph_format.line_spacing == 2.0
    assert style.paragraph_format.left_indent.cm == pytest.approx(2, abs=0.001)
    assert style.paragraph_format.space_before.pt == 12


@pytest.mark.parametrize("prop,value", [
    ("unknown", 1), ("size", -1), ("size", 3.1), ("align", []), ("font", ""),
    ("bold", 1), ("color", "blue"), ("line_spacing", float("inf")), ("right_cm", -1),
])
def test_bad_override(tmp_path, prop, value):
    with pytest.raises(ValueError, match="styles.overrides.p"):
        build(tmp_path, styles={"overrides": {"p": {prop: value}}})


def test_native_style_inheritance(tmp_path):
    doc = build(tmp_path, styles={"overrides": {"cell": {"based_on": "p"}, "p": {"italic": True}}})
    assert doc.styles["Содержание таблицы"].base_style.font.italic


@pytest.mark.parametrize("role,base", [
    ("h1", "toc_title"), ("p", "p"), ("p", "table"), ("h1", "missing"),
])
def test_invalid_or_cyclic_parent(tmp_path, role, base):
    with pytest.raises(ValueError, match="based_on"):
        build(tmp_path, styles={"overrides": {role: {"based_on": base}}})


def test_custom_role_by_name_with_foreign_style(tmp_path):
    (tmp_path / "cfg.yaml").write_text(json.dumps({"styles": {
        "source": str(EXAMPLES / "department.dotx"), "map": {"note": "Текст курсовой"},
        "overrides": {"note": {"italic": True, "based_on": "base"}, "base": {"bold": False}},
    }}), encoding="utf-8")
    file = tmp_path / "job.yaml"
    file.write_text("profile: navigation\nnumber: 1\ntitle: T\nblocks:\n"
                    "- h1: Test\n- p: {style: note, text: Important}\n", encoding="utf-8")
    settings = Settings(tmp_path / "cfg.yaml")
    job = load_spec(file, settings.profiles)
    with pytest.raises(ValueError, match="note"):
        compose(job, tmp_path, **Settings("-").templates("navigation"))
    doc, _ = compose(job, tmp_path, **settings.templates("navigation"))
    style = doc.paragraphs[-1].style
    assert style.name == "Report role note"
    assert style.font.italic and style.font.size.pt == 13
    assert style.base_style.name == "Report role base"
    assert not style.base_style.base_style.font.italic
