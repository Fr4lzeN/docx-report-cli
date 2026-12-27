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
