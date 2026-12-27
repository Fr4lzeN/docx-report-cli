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


@pytest.mark.parametrize("styles", [{"map": {}}, {"map": True}, {"unknown": 1}])
def test_invalid_styles(tmp_path, styles):
    with pytest.raises(ValueError, match="styles"):
        build(tmp_path, styles=styles)
