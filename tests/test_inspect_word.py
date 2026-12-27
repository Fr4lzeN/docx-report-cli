import json
from pathlib import Path

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Cm, Pt

from docx_report.inspect_word import inspect_document, inspect_styles


EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


def test_used_styles_resolve_ancestors_without_touching_inputs(tmp_path):
    doc = Document()
    base = doc.styles.add_style("Base", WD_STYLE_TYPE.PARAGRAPH)
    base.font.size = Pt(11.5)
    base.font.bold = True
    paragraph = doc.styles.add_style("Paragraph", WD_STYLE_TYPE.PARAGRAPH)
    paragraph.base_style = base
    paragraph.font.bold = False
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    doc.add_paragraph("Text", style=paragraph)
    doc.add_paragraph("Second", style=paragraph)
    doc.add_paragraph("Third")
    path = tmp_path / "input.docx"
    doc.save(path)
    original = path.read_bytes()
    info = inspect_document(path)
    assert json.dumps(info)
    by_name = {s["name"]: s for s in info["styles"]}
    assert set(by_name) == {"Paragraph", "Normal"}
    props = by_name["Paragraph"]
    assert props["uses"] == 2
    assert props["based_on"] == base.style_id
    assert props["properties"]["size"] == 11.5
    assert props["properties"]["bold"] is False
    assert props["properties"]["first_line_cm"] == pytest.approx(1.25, abs=.002)
    assert path.read_bytes() == original


def test_inspect_dotx_and_invalid_zip(tmp_path):
    styles = {s["name"]: s for s in inspect_styles(EXAMPLES / "department.dotx")}
    assert styles["Раздел кафедры"]["properties"]["size"] == 17
    bad = tmp_path / "file.docx"
    bad.write_text("bad")
    with pytest.raises(ValueError, match="стили"):
        inspect_styles(bad)


def test_extract_body_section_and_page_fields(tmp_path):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document()
    section = doc.add_section()
    section.page_width, section.page_height = Cm(29.7), Cm(21)
    section.left_margin = Cm(2.8)
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p._p.append(OxmlElement("w:fldSimple", {qn("w:instr"): " PAGE "}))
    path = tmp_path / "input.docx"
    doc.save(path)
    sections = inspect_document(path)["sections"]
    assert len(sections) == 2
    assert sections[1]["margins_cm"]["left"] == pytest.approx(2.8, abs=.002)
    assert sections[1]["paper"] == "A4"
    assert sections[1]["orientation"] == "landscape"
    assert sections[1]["page_numbers"] == {"enabled": True, "position": "footer", "align": "right"}
