"""Body formatting must not add headings, TOC rows or blank sections."""
import json
import os

import pytest
from docx.enum.section import WD_ORIENT

from docx_report.config import Settings
from docx_report.environment import soffice
from docx_report.render import _word, compose, publish
from docx_report.spec import load_spec


render_only = pytest.mark.skipif(
    os.environ.get("DOCX_REPORT_RENDER") != "1" or not soffice(),
    reason="Requires DOCX_REPORT_RENDER=1 and LibreOffice",
)


def report(tmp_path, middle, **options):
    settings = Settings("-")
    task = tmp_path / "report.json"
    task.write_text(json.dumps({
        "profile": "navigation", "number": 1, "title": "Experiment",
        "blocks": [{"h1": "First"}, "Body", middle, {"h1": "Second"}, "Results"],
    }), encoding="utf-8")
    return compose(load_spec(task, settings.profiles), tmp_path,
                   **(settings.templates("navigation") | options))


@pytest.mark.parametrize("role", ["h1", "h2", "h3"])
def test_heading_requires_a_heading_block(tmp_path, role):
    with pytest.raises(ValueError, match=f"p.style: {role}"):
        report(tmp_path, {"p": {"style": role, "text": "Hidden heading"}})


@pytest.mark.parametrize("render", [False, pytest.param(True, marks=render_only)])
def test_custom_role_inherits_appearance_without_an_extra_heading(tmp_path, render):
    doc, entries = report(tmp_path, {"p": {"style": "note", "text": "Body note"}},
                          overrides={"note": {"based_on": "callout"},
                                     "callout": {"based_on": "h1", "italic": True}})
    callout = doc.paragraphs[-3].style.base_style
    assert callout.font.italic and callout.base_style.name == "Заголовок 1"
    assert callout.element.pPr.outlineLvl.val == 9
    assert callout.element.pPr.numPr.numId.val == 0
    assert not callout.paragraph_format.page_break_before
    assert [title for title, _ in entries] == ["First", "Second"]
    if render:
        _, count, pages = publish(doc, entries, tmp_path / "body.docx", True, "libreoffice", False)
        assert count == 4 and pages == [3, 4]


@pytest.mark.parametrize("render", [False, pytest.param(True, marks=render_only)])
def test_explicit_section_satisfies_the_following_heading_break(tmp_path, render):
    doc, entries = report(tmp_path, {"section": {"orientation": "landscape"}},
                          layout={"breaks": {"h1": "section"}})
    assert len(doc.sections) == 4  # Cover, contents, first chapter, landscape chapter.
    assert doc.sections[-2].orientation == WD_ORIENT.PORTRAIT
    assert doc.sections[-1].orientation == WD_ORIENT.LANDSCAPE
    assert doc.paragraphs[-2].paragraph_format.page_break_before is False
    if render:
        _, count, pages = publish(doc, entries, tmp_path / "section.docx", True, "libreoffice", False)
        assert count == 4 and pages == [3, 4]


@pytest.mark.parametrize("role", ["toc_title", "toc1", "toc2", "toc3"])
def test_toc_roles_are_reserved_before_word_starts(tmp_path, role):
    with pytest.raises(ValueError, match=rf"{role}.*p\.style"):
        report(tmp_path, {"p": {"style": role, "text": "Not a page number"}})


def test_body_can_reuse_toc_typography_without_corrupting_word_page_readback(tmp_path, monkeypatch):
    doc, entries = report(tmp_path, {"p": {"style": "note", "text": "Not a page number"}},
                          overrides={"note": {"based_on": "toc1"}})
    for page, (_, element) in enumerate(entries, start=3):
        element.text = str(page)
    path = tmp_path / "updated.docx"
    doc.save(path)
    # Simulate the saved result of updating the page numbers without launching Word.
    monkeypatch.setattr("docx_report.render._call", lambda command: None)
    assert _word(path, entries) == [3, 4]
