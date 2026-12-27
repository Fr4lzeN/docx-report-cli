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


def test_custom_headings_direct_alignment_and_body_roles(tmp_path):
    doc = Document()
    doc.add_paragraph("Cover")
    doc.add_heading("Part one", level=1)
    style = doc.styles.add_style("Regular text", WD_STYLE_TYPE.PARAGRAPH)
    para = doc.add_paragraph("A paragraph", style=style)
    para.paragraph_format.first_line_indent = Cm(1.7)
    para.runs[0].font.size = Pt(11)
    doc.add_heading("Details", level=2)
    doc.add_table(rows=1, cols=1, style="Table Grid")
    path = tmp_path / "input.docx"
    doc.save(path)
    info = inspect_document(path)
    assert [h["level"] for h in info["headings"]] == [1, 2]
    assert info["roles"]["p"] == "Regular text"
    assert info["roles"]["table"].lower() == "table grid"
    assert info["direct"]["p"]["size"] == 11
    assert info["direct"]["p"]["first_line_cm"] == pytest.approx(1.7, abs=.002)


def test_extract_caption_position_and_numbering(tmp_path):
    doc = Document()
    doc.add_heading("Part one", level=1)
    doc.add_paragraph("Table 1 describes the following.")
    doc.add_paragraph("Таблица 2.3 — Измерения", style="Caption")
    doc.add_table(rows=2, cols=1)
    doc.add_picture(str(EXAMPLES / "scope.png"))
    doc.add_paragraph("Fig. 1: Curve", style="Caption")
    path = tmp_path / "input.docx"
    doc.save(path)
    info = inspect_document(path)
    assert info["captions"] == {
        "table": {"format": "Таблица {number} — {caption}", "position": "above",
                  "numbering": "chapter"},
        "figure": {"format": "Fig. {number}: {caption}", "position": "below",
                   "numbering": "continuous"},
    }
    assert info["roles"]["table_caption"].casefold() == "caption"
    assert info["roles"]["figure_caption"].casefold() == "caption"


def test_extract_contents_from_word_field_and_ignore_toc_entries_in_body(tmp_path):
    from docx_report.config import Settings
    from docx_report.render import compose
    from docx_report.spec import load_spec

    settings = Settings(EXAMPLES / "university.yaml")
    spec = load_spec(EXAMPLES / "integrator.yaml", settings.profiles)
    doc, _ = compose(spec, EXAMPLES, **settings.templates("navigation"))
    path = tmp_path / "input.docx"
    doc.save(path)
    data = inspect_document(path)
    assert data["toc"] == {"enabled": True, "depth": 3, "title": "Содержание"}
    assert data["roles"]["toc1"] == "toc 1"
    assert data["roles"]["toc_title"] == "Заголовок не в содержании"
    assert data["roles"]["cell"] == "Содержание таблицы"
    assert len(data["headings"]) == 5


def test_toc_outline_depth_without_cached_entries(tmp_path):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    doc = Document()
    p = doc.add_paragraph()
    p._p.append(OxmlElement("w:fldSimple", {qn("w:instr"): r'TOC \o "1-4" \h'}))
    path = tmp_path / "toc.docx"
    doc.save(path)
    assert inspect_document(path)["toc"] == {"enabled": True, "depth": 4}


def test_inspect_cover_reports_evidence_without_copying_identity(tmp_path):
    doc = Document()
    doc.add_paragraph("Old Author")
    doc.add_paragraph("№[%s] {title}")
    doc.add_table(rows=2, cols=1).cell(0, 0).text = "{variant}"
    doc.add_section()
    doc.add_heading("Measurements", level=1)
    path = tmp_path / "input.docx"
    doc.save(path)
    data = inspect_document(path)
    assert data["cover"] == {"detected": True, "boundary": "heading", "separate_section": True,
                             "tables": 1, "paragraphs": 2, "images": 0, "markers": ["[%s]", "{title}", "{variant}"]}
    assert "Old Author" not in json.dumps(data)


def test_compare_ignores_body_text_but_detects_formatting_changes(tmp_path):
    from docx_report.inspect_word import compare

    before, after = tmp_path / "before.docx", tmp_path / "after.docx"
    doc = Document()
    heading = doc.add_heading("Part one", level=1)
    p = doc.add_paragraph("Old text")
    doc.add_paragraph("Table 1 — Before", style="Caption")
    doc.add_table(rows=1, cols=1)
    doc.save(before)
    p.text = "New text"
    heading.text = "Another text"
    doc.save(after)
    assert compare(before, after)["equal"]
    doc.sections[-1].left_margin = Cm(1)
    heading.style.font.size = Pt(19)
    p.paragraph_format.first_line_indent = Cm(1.25)
    doc.paragraphs[2].text = "Table 1.1 — After"
    doc.save(after)
    result = compare(before, after)
    assert not result["equal"]
    assert {d["path"] for d in result["differences"]} >= {
        "roles.h1.size", "roles.p.first_line_cm", "sections.1.margins_cm.left",
        "captions.table.numbering"}
    assert "New text" not in json.dumps(result)
