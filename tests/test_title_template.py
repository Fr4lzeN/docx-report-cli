from base64 import b64decode
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from docx_report.blocks import render_blocks
from docx_report.covers import _REPORT_STYLES, load_registry
from docx_report.placeholders import fill_cover, validate_cover
from docx_report.render import compose
from docx_report.title_template import open_cover
from docx_report.toc import contents


NATIVE = Path(__file__).resolve().parents[1] / "docx_report/assets/cover.docx"
PNG = b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAIAAAAKCAIAAAARhxgeAAAAFUlEQVR4nGP8//8/"
    "AwMDEwMYkEsBAM42AxF21HMhAAAAAElFTkSuQmCC"
)


def save(doc, path):
    raw = BytesIO()
    doc.save(raw)
    with ZipFile(raw) as src, ZipFile(path, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if path.suffix == ".dotx" and name == "[Content_Types].xml":
                data = data.replace(CT.WML_DOCUMENT_MAIN.encode(),
                                    b"application/vnd.openxmlformats-officedocument."
                                    b"wordprocessingml.template.main+xml")
            dst.writestr(name, data)


@pytest.mark.parametrize("ext", [".dotx", ".docx"])
def test_single_sheet_survives_round_trip(tmp_path, ext):
    path = tmp_path / ("Title" + ext)
    doc = Document()
    section = doc.sections[0]
    section.left_margin = Cm(1)
    section.header.paragraphs[0].text = "Институт"
    section.footer.paragraphs[0].text = "Подпись"
    doc.settings.odd_and_even_pages_header_footer = True
    section.even_page_header.paragraphs[0].text = "Только титул"
    doc.add_picture(BytesIO(PNG))
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "{student}"
    doc.add_paragraph("Работа №[%s]")
    save(doc, path)
    original = path.read_bytes()

    result = open_cover(path)
    fill_cover(result, {"number": "5", "student": "Студент"}, {"number": "Работа №[%s]"})
    blocks = [{"type": kind, "text": kind} for kind in ("h1", "h2", "h3", "p")]
    contents(result, blocks)
    render_blocks(result, blocks, tmp_path)
    result.save(tmp_path / "out.docx")
    output = Document(tmp_path / "out.docx")
    assert original == path.read_bytes()
    assert len(output.inline_shapes) == 1
    assert output.tables[0].cell(0, 0).text == "Студент"
    assert output.paragraphs[1].text == "Работа №5"
    assert output.paragraphs[1]._p.xpath("./w:pPr/w:sectPr")
    cover, body = output.sections
    assert cover.left_margin.twips == Cm(1).twips
    assert cover.header.paragraphs[0].text == "Институт"
    assert cover.footer.paragraphs[0].text == "Подпись"
    assert cover.even_page_header.paragraphs[0].text == "Только титул"
    assert body.left_margin.twips == Cm(2.4).twips
    assert body.different_first_page_header_footer
    for part in (body.header, body.first_page_header, body.first_page_footer,
                 body.even_page_header):
        assert part.paragraphs[0].text == ""
    for part in (body.footer, body.even_page_footer):
        assert part._element.xpath(".//w:instrText/text()") == ["PAGE"]
    assert {s.name for s in output.styles} >= set(_REPORT_STYLES)
    assert [p._p.pPr.numPr.ilvl.val for p in output.paragraphs[-4:-1]] == [0, 1, 2]


@pytest.mark.parametrize("has_list", [True, False])
def test_title_style_ids_and_numbering_are_isolated(tmp_path, has_list):
    doc = Document()
    old = doc.styles.add_style("Заголовок 1", WD_STYLE_TYPE.PARAGRAPH)
    old.style_id = "ReportЗаголовок1"
    old.font.size = Pt(27)
    doc.add_paragraph("Шапка", style=old)
    if not has_list:
        del doc.part.rels[next(k for k, r in doc.part.rels.items() if r.reltype == RT.NUMBERING)]
    path = tmp_path / "book.docx"
    doc.save(path)
    loaded = open_cover(path)
    assert loaded.paragraphs[0].style.font.size.pt == 27
    assert loaded.styles["Заголовок 1"].font.size.pt == 16
    assert loaded.styles["Заголовок 1"].style_id != loaded.paragraphs[0].style.style_id
    root = loaded.part.numbering_part.element
    for expr in ("./w:num/@w:numId", "./w:abstractNum/@w:abstractNumId"):
        values = root.xpath(expr)
        assert len(values) == len(set(values))
    n = loaded.styles["Заголовок 1"].element.pPr.numPr.numId.val
    ident = root.num_having_numId(n).abstractNumId.val
    assert root.xpath(f'./w:abstractNum[@w:abstractNumId="{ident}"]/w:lvl/w:lvlText/@w:val') == [
        "%1.", "%1.%2.", "%1.%2.%3.",
    ]


def test_native_template_unchanged():
    source = Document(NATIVE)
    doc = open_cover(NATIVE)
    assert source.element.xml == doc.element.xml
    assert source.styles.element.xml == doc.styles.element.xml


def test_native_template_with_extra_fields_is_still_supported(tmp_path):
    template = Document(NATIVE)
    template.add_paragraph("Вариант {variant}")
    path = tmp_path / "custom.docx"
    template.save(path)
    validate_cover(path, {"variant": "{variant}"})
    assert open_cover(path).paragraphs[-1].text == "Вариант {variant}"


@pytest.mark.parametrize("with_toc", [True, False])
def test_completed_report_cannot_be_reused_as_a_cover(tmp_path, with_toc):
    spec = dict(profile=load_registry()["navigation"], number="1", title="Отчёт", year=2026,
                blocks=[{"type": "h1", "text": "Расчёт"}, {"type": "p", "text": "Результат"}])
    report, _ = compose(spec, tmp_path, NATIVE, toc={"enabled": with_toc})
    assert len(report.sections) == 2
    if with_toc:
        # A Word editor may rename bookmarks, but the TOC still identifies the report.
        for bookmark in report.element.xpath(".//w:bookmarkStart"):
            bookmark.set(qn("w:name"), "edited")
    path = tmp_path / "report.docx"
    report.save(path)
    with pytest.raises(ValueError, match="готовый отчёт"):
        validate_cover(path)
    with pytest.raises(ValueError, match="готовый отчёт"):
        compose(spec, tmp_path, NATIVE, cover=path)


def test_invalid_or_active_cover(tmp_path):
    path = tmp_path / "sample.docx"
    path.write_text("invalid")
    with pytest.raises(ValueError, match="прочитать"):
        open_cover(path)
    doc = Document()
    doc.add_section()
    doc.save(path)
    with pytest.raises(ValueError, match="один раздел"):
        open_cover(path)
    with ZipFile(path, "a") as pkg:
        pkg.writestr("word/vbaProject.bin", b"sample")
    with pytest.raises(ValueError, match="макросы"):
        open_cover(path)
    doc = Document()
    doc.part.relate_to("https://example.invalid/i", RT.IMAGE, is_external=True)
    doc.save(path)
    with pytest.raises(ValueError, match="Внешние ресурсы"):
        open_cover(path)
