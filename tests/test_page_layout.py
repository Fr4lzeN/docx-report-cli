import json
from pathlib import Path

import pytest
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH

from docx_report.config import Settings
from docx_report.layout import add_section, page_offset
from docx_report.render import compose
from docx_report.spec import load_spec


def report(tmp_path, *, blocks=None, **config):
    path = tmp_path / "cfg.json"
    path.write_text(json.dumps(config), encoding="utf-8")
    settings = Settings(path)
    source = tmp_path / "spec.yaml"
    source.write_text(json.dumps({
        "profile": "navigation", "number": 7, "title": "Проект", "year": 2026,
        "blocks": blocks or [{"h1": "Раздел"}, "Текст"],
    }), encoding="utf-8")
    return compose(load_spec(source, settings.profiles), tmp_path, **settings.templates("navigation"))


@pytest.mark.parametrize("paper,width,height", [
    ("A3", 42, 29.7), ("A4", 29.7, 21), ("A5", 21, 14.8), ("Letter", 27.94, 21.59),
])
def test_orientation_preserves_cover(tmp_path, paper, width, height):
    doc, _ = report(tmp_path, layout={"paper": paper, "orientation": "landscape"})
    cover, body = doc.sections
    assert cover.orientation == WD_ORIENT.PORTRAIT
    assert body.orientation == WD_ORIENT.LANDSCAPE
    assert body.page_width.cm == pytest.approx(width, abs=.001)
    assert body.page_height.cm == pytest.approx(height, abs=.001)


@pytest.mark.parametrize("layout", [{"paper": "A1"}, {"orientation": 5}, {"typo": 1}, []])
def test_invalid_layout(tmp_path, layout):
    with pytest.raises(ValueError):
        report(tmp_path, layout=layout)


def test_body_margins_and_indent(tmp_path):
    doc, _ = report(tmp_path, layout={"margins_cm": {"left": 4, "right": 1.5, "bottom": 3}},
                    styles={"overrides": {"p": {"first_line_cm": 1}}})
    cover, body = doc.sections
    assert cover.left_margin.cm == pytest.approx(3, abs=.001)
    assert body.left_margin.cm == pytest.approx(4, abs=.001)
    assert body.bottom_margin.cm == pytest.approx(3, abs=.001)
    assert body.right_margin.cm == pytest.approx(1.5, abs=.001)
    assert doc.paragraphs[-1].style.paragraph_format.first_line_indent.cm == pytest.approx(1, abs=.001)


@pytest.mark.parametrize("margins", [
    {"left": -1}, {"right": float("nan")}, {"right": 20}, {"top": 23, "bottom": 5}, {"typo": 0}
])
def test_margins_must_leave_content_space(tmp_path, margins):
    with pytest.raises(ValueError, match="margins_cm"):
        report(tmp_path, layout={"margins_cm": margins})


def test_custom_bands_are_isolated_from_cover(tmp_path):
    doc, _ = report(tmp_path, layout={"header": "Физика", "footer": "Стр. {page}."})
    cover, body = doc.sections
    assert cover.header.paragraphs[0].text == ""
    assert body.header.paragraphs[0].text == "Физика"
    footer = body.footer.paragraphs[0]
    assert footer.text == "Стр. ."
    assert footer._p.xpath(".//w:instrText/text()") == ["PAGE"]
    assert not body.different_first_page_header_footer


@pytest.mark.parametrize("layout", [
    {"header": "{page}", "footer": "{page}"}, {"footer": "{typo}"}, {"header": 42}
])
def test_custom_band_validation(tmp_path, layout):
    with pytest.raises(ValueError, match="page"):
        report(tmp_path, layout=layout)


def test_numbering_starts_on_first_body_page(tmp_path):
    doc, _ = report(tmp_path, layout={"page_numbers": {
        "start": 10, "position": "header", "align": "right"}})
    body = doc.sections[1]
    assert page_offset(doc) == 8
    assert body.header.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert body.header._element.xpath(".//w:instrText/text()") == ["PAGE"]
    assert not body.footer._element.xpath(".//w:instrText")
    doc, _ = report(tmp_path, layout={"page_numbers": {"enabled": False}})
    assert not doc.sections[-1].footer._element.xpath(".//w:instrText")


@pytest.mark.parametrize("numbers", [{"start": True}, {"position": "left"}, {"align": []},
                                    {"enabled": "no"}, {"position": "header"}])
def test_invalid_page_numbers(tmp_path, numbers):
    with pytest.raises(ValueError, match="page_numbers"):
        report(tmp_path, layout={"footer": "{page}", "page_numbers": numbers})


def test_heading_break_rules_and_continuous_page_numbers(tmp_path):
    doc, _ = report(tmp_path, layout={"page_numbers": {"start": 10},
                                     "breaks": {"h1": "none", "h2": "section", "conclusion": "page"}},
                    blocks=[{"h1": "A"}, "1", {"h2": "B"}, "2", {"h1": "C"}, "3",
                            {"conclusion": "D"}, "4"])
    assert len(doc.sections) == 3
    assert not doc.sections[-1]._sectPr.xpath("./w:pgNumType")
    assert page_offset(doc) == 8
    flags = {p.text: p.paragraph_format.page_break_before for p in doc.paragraphs}
    assert flags["A"] and flags["D"]
    assert flags["B"] is False and flags["C"] is False
    section = add_section(doc, {"orientation": "landscape", "margins_cm": {"left": 2}})
    assert section.orientation == WD_ORIENT.LANDSCAPE
    assert section.left_margin.cm == pytest.approx(2, abs=.001)


def test_invalid_break(tmp_path):
    with pytest.raises(ValueError, match="breaks.h1"):
        report(tmp_path, layout={"breaks": {"h1": "unexpected"}})


def test_toc_depth_preserves_original_bookmarks(tmp_path):
    doc, entries = report(tmp_path, toc={"title": "План", "depth": 1},
                          blocks=[{"h1": "A"}, {"h2": "B"}, "step", {"h1": "C"}, "step"])
    assert entries.title == "План"
    assert entries.indexes == [0, 2]
    assert entries.total == 3
    assert doc.element.xpath("//w:hyperlink/@w:anchor") == ["mgh1", "mgh3"]
    assert doc.element.xpath("//w:instrText[contains(text(), 'TOC')]/text()")[0].strip().endswith(
        '"Заголовок 1,1"')
    assert [p.text for p in doc.paragraphs if p.style.name == "toc 1"] == ["1. A\t–", "2. C\t–"]


def test_disable_toc(tmp_path):
    doc, entries = report(tmp_path, toc={"enabled": False})
    assert not entries
    assert not doc.element.xpath("//w:instrText[contains(text(), 'TOC')]")
    assert "Содержание" not in [p.text for p in doc.paragraphs]


@pytest.mark.parametrize("options", [{"enabled": 1}, {"depth": 10}, {"title": ""}, {"bad": "x"}])
def test_invalid_toc(tmp_path, options):
    with pytest.raises(ValueError, match="toc"):
        report(tmp_path, toc=options)


_TABLE = {"table": {"caption": "Данные", "headers": ["x"], "rows": [[1]]}}


def test_caption_and_reference_formats_preserve_fields(tmp_path):
    path = Path(__file__).resolve().parents[1] / "examples" / "scope.png"
    doc, _ = report(tmp_path, captions={
        "table": {"format": "{caption} (№{number})", "reference": "Дано в табл. {number}.",
                  "position": "below"},
        "figure": {"format": "Fig. {number}: {caption}", "position": "above"},
    }, blocks=[{"h1": "Отчёт"}, _TABLE, {"figure": {"path": str(path), "caption": "Scope"}}])
    assert [p.text for p in doc.paragraphs[-5:]] == [
        "Дано в табл. 1.", "Данные (№1)", "См. рисунок 1.", "Fig. 1: Scope", ""]
    assert doc.tables[-1]._tbl.getnext() == doc.paragraphs[-4]._p
    assert doc.paragraphs[-2].paragraph_format.keep_with_next
    assert not doc.paragraphs[-1].paragraph_format.keep_with_next
    assert doc.paragraphs[-5]._p.xpath(".//w:instrText[contains(text(), 'REF mgtable1')]")
    assert doc.paragraphs[-4]._p.xpath(".//w:instrText[contains(text(), 'SEQ Table')]")


@pytest.mark.parametrize("rule", [
    {"format": "{number}"}, {"reference": "{number}{number}"}, {"position": "side"},
    {"format": "{a}{number}{caption}"}, {"reference": 1}, {"typo": 1},
])
def test_invalid_caption(tmp_path, rule):
    with pytest.raises(ValueError, match="captions"):
        report(tmp_path, captions={"figure": rule})


def test_chapter_sequences_and_forward_references(tmp_path):
    final = {"table": {**_TABLE["table"], "id": "final"}}
    doc, _ = report(tmp_path, captions={"table": {"numbering": "chapter"}},
                    blocks=[{"h1": "A"}, "См. {{final}}.", _TABLE, _TABLE,
                            {"h2": "A1"}, "text", {"h1": "B"}, final])
    assert [p.text for p in doc.paragraphs if p.style.name == "Надпись таблицы"] == [
        "Таблица 1.1 — Данные", "Таблица 1.2 — Данные", "Таблица 2.1 — Данные"]
    assert "См. 2.1." in [p.text for p in doc.paragraphs]
    codes = [s.strip() for s in doc.element.xpath("//w:instrText/text()")]
    assert codes.count(r"SEQ Table \r 1 \* ARABIC") == 2
    assert r"REF mgh3 \n \t" in codes
    assert r"REF mgtable3 \h" in codes


def test_invalid_numbering(tmp_path):
    with pytest.raises(ValueError, match="numbering"):
        report(tmp_path, captions={"table": {"numbering": "section"}})
