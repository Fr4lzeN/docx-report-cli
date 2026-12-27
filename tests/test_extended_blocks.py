import json
from io import BytesIO
from pathlib import Path

import pytest
from docx import Document

from docx_report.config import Settings
from docx_report.render import compose
from docx_report.spec import load_spec


def make_report(tmp_path, *blocks):
    data = {"profile": "navigation", "number": 7, "title": "Проверка",
            "blocks": [{"h1": "Раздел"}, *blocks]}
    path = tmp_path / "input.json"
    path.write_text(json.dumps(data), encoding="utf-8")
    settings = Settings("-")
    spec = load_spec(path, settings.profiles)
    doc, _ = compose(spec, tmp_path, **settings.templates("navigation"))
    buf = BytesIO()
    doc.save(buf)
    return Document(buf)


def test_heading_nine_levels(tmp_path):
    headings = [{"heading": {"level": i, "text": f"Уровень {i}"}} for i in range(2, 10)]
    doc = make_report(tmp_path, *headings, "Текст")
    assert doc.paragraphs[-2]._p.xpath("w:pPr/w:outlineLvl/@w:val") == ["8"]
    assert "1.1.1.1.1.1.1.1.1. Уровень 9" in [p.text.split("\t")[0] for p in doc.paragraphs]
    assert doc.part.numbering_part.element.xpath(
        'w:abstractNum/w:lvl[@w:ilvl="8"]/w:lvlText[@w:val="%1.%2.%3.%4.%5.%6.%7.%8.%9."]'
    )
    with pytest.raises(ValueError, match="level"):
        make_report(tmp_path, {"heading": {"level": 10, "text": "Вне диапазона"}})
    with pytest.raises(ValueError, match="Пропущен"):
        make_report(tmp_path, headings[1], "Текст")


def test_native_lists_restart_and_bullets(tmp_path):
    ordered = {"list": {"ordered": True, "start": 3, "items": ["Пуск", "Стоп"]}}
    doc = make_report(tmp_path, ordered, ordered, {"list": {"items": ["Итог"]}})
    numbers = [p._p.pPr.numPr.numId.val for p in doc.paragraphs[-5:]]
    assert numbers[0] == numbers[1] != numbers[2] == numbers[3] != numbers[4]
    root = doc.part.numbering_part.element
    definitions = [root.num_having_numId(n).abstractNumId.val for n in numbers]
    assert root.xpath(f'w:abstractNum[@w:abstractNumId="{definitions[0]}"]/w:lvl/w:start/@w:val') == ["3"]
    assert root.xpath(f'w:abstractNum[@w:abstractNumId="{definitions[4]}"]/w:lvl/w:numFmt/@w:val') == ["bullet"]
    with pytest.raises(ValueError, match="start"):
        make_report(tmp_path, {"list": {"items": ["Тест"], "start": 0}})


def test_code_keeps_whitespace_and_literal_markers(tmp_path):
    source = "    if a < b:\r\n\tprint('{{name}}')\r\n"
    doc = make_report(tmp_path, {"code": {"language": "Python", "text": source}})
    p = doc.paragraphs[-1]
    assert p.text == "Python\n    if a < b:\n\tprint('{{name}}')\n"
    assert p.runs[-1].font.name == "Courier New"
    with pytest.raises(ValueError, match="text"):
        make_report(tmp_path, {"code": "   "})


def test_latex_is_editable_omml_with_a_reference(tmp_path):
    formula = {"equation": {"id": "fraction", "latex": r"\frac{1}{\sqrt{x^2+y^2}}"}}
    doc = make_report(tmp_path, "См. ({{fraction}}).", formula)
    assert doc.element.xpath(".//m:oMath//m:f/m:den//m:rad//m:sSup")
    assert doc.element.xpath('.//m:rad/m:radPr/m:degHide[@m:val="1"]')
    assert doc.element.xpath('.//m:rad/m:deg')
    indexed = make_report(tmp_path, {"equation": {"latex": r"\sqrt[3]{x}"}})
    assert indexed.element.xpath(".//m:rad/m:deg//m:t/text()") == ["3"]
    assert not indexed.element.xpath(".//m:rad/m:radPr/m:degHide")
    assert doc.tables[-1].cell(0, 2).text == "(1)"
    assert doc.paragraphs[-1].text == "См. (1)."
    for latex in (r"\frac{", r"\misspelled{x}"):
        with pytest.raises(ValueError, match="LaTeX"):
            make_report(tmp_path, {"equation": {"latex": latex}})
    with pytest.raises(ValueError, match="text или latex"):
        make_report(tmp_path, {"equation": {"latex": "x", "text": "x"}})


def test_table_merges_widths_and_header_control(tmp_path):
    table = {"caption": "Данные", "headers": ["Объект", "Масса"], "rows": [["А", 2], [None, 3]],
             "merges": [[2, 1, 3, 1]], "widths": [2, 1], "repeat_header": False}
    result = make_report(tmp_path, {"table": table}).tables[-1]
    assert result.cell(2, 0).text == "А"
    assert result._tbl.xpath('.//w:vMerge[@w:val="restart"]')
    assert not result._tbl.xpath(".//w:tblHeader")
    assert result.columns[0].width / result.columns[1].width == pytest.approx(2, abs=0.001)
    for bad in [{"widths": [1]}, {"widths": [0, 1]}, {"repeat_header": "false"},
                {"merges": [[3, 1, 4, 1]]}, {"merges": [[2, 1, 2, 2], [2, 1, 3, 1]]}]:
        with pytest.raises(ValueError):
            make_report(tmp_path, {"table": table | bad})


def test_figure_group_reuses_figure_numbering(tmp_path):
    image = str(Path(__file__).resolve().parents[1] / "examples/scope.png")
    group = {"caption": "Две кривые", "id": "graphs", "images": [image, image]}
    doc = make_report(tmp_path, {"figure": {"path": image, "caption": "Начало"}},
                      {"figure_group": group}, "См. {{graphs}}.")
    assert len(doc.inline_shapes) == 3
    assert doc.paragraphs[-2].text == "Рисунок 2 — Две кривые"
    assert doc.paragraphs[-1].text == "См. 2."
    assert doc.inline_shapes[1].width < doc.inline_shapes[0].width
    with pytest.raises(ValueError, match="Нет изображения"):
        make_report(tmp_path, {"figure_group": group | {"images": [image, "missing.png"]}})


@pytest.mark.parametrize("kind", ["bar", "line"])
def test_native_chart_has_inline_data_and_no_external_link(tmp_path, kind):
    from docx.opc.constants import CONTENT_TYPE as CT
    from docx.oxml import parse_xml
    from docx.oxml.ns import qn

    chart = {"caption": "Опыт", "kind": kind, "categories": ["A & B", 2],
             "series": [{"name": "Высота", "values": [1.5, 2]}]}
    doc = make_report(tmp_path, {"chart": chart}, {"chart": chart})
    assert doc.paragraphs[-1].text == "Рисунок 2 — Опыт"
    parts = [p for p in doc.part.package.parts if p.content_type == CT.DML_CHART]
    assert len(parts) == 2
    assert len(doc.inline_shapes) == 2
    root = parse_xml(parts[0].blob)
    assert root.find(".//" + qn(f"c:{kind}Chart")) is not None
    expected = ["0", "0"] if kind == "line" else []
    assert [s.get("val") for s in root.iter(qn("c:smooth"))] == expected
    assert list(root.itertext(qn("c:v"))) == ["Высота", "A & B", "2", "1.5", "2"]
    assert not parts[0].rels
    with pytest.raises(ValueError, match="values"):
        make_report(tmp_path, {"chart": chart | {"categories": [1]}})


def test_bibliography_uses_bookmarks_and_can_follow_conclusion(tmp_path):
    sources = [{"id": "a", "text": "Учебник"}, {"id": "b", "text": "Справочник"}]
    bib = {"bibliography": {"items": sources}}
    doc = make_report(tmp_path, "Источник [{{b}}].", {"conclusion": "Вывод"}, "Итог", bib)
    assert [p.text for p in doc.paragraphs[-3:]] == ["Список литературы", "1. Учебник", "2. Справочник"]
    assert "Источник [2]." in [p.text for p in doc.paragraphs]
    assert "Список литературы" in [p.text.split("\t")[0] for p in doc.paragraphs if p.style.name == "toc 1"]
    with pytest.raises(ValueError, match="Повтор id"):
        make_report(tmp_path, "Текст", {"bibliography": {"items": [sources[0]] * 2}})


def test_standalone_citations_resolve_only_bibliographic_sources(tmp_path):
    cite = {"citation": {"id": "book"}}
    bib = {"bibliography": {"items": [{"id": "book", "text": "Руководство"}]}}
    doc = make_report(tmp_path, "Цитата", cite, cite, bib)
    references = [p for p in doc.paragraphs if p.text == "[1]"]
    assert len(references) == 2
    assert all("REF mgsource1" in p._p.xml for p in references)
    with pytest.raises(ValueError, match="citation"):
        make_report(tmp_path, cite, {"equation": {"id": "book", "text": "y=1"}})


def test_appendices_follow_the_conclusion_and_appear_in_contents(tmp_path):
    a = {"appendix": "Приложение А"}
    b = {"appendix": "Приложение Б"}
    doc = make_report(tmp_path, "Текст", {"conclusion": "Вывод"}, "Итог", a, "Таблицы", b, "Данные")
    labels = [p.text.split("\t")[0] for p in doc.paragraphs if p.style.name == "toc 1"]
    assert labels[-2:] == ["Приложение А", "Приложение Б"]
    assert doc.paragraphs[-2]._p.pPr.numPr.numId.val == 0
    with pytest.raises(ValueError, match="нет содержимого"):
        make_report(tmp_path, "Текст", a, b, "Данные")
    with pytest.raises(ValueError, match="пуст"):
        make_report(tmp_path, "Текст", a)


def test_page_break_is_a_native_page_boundary(tmp_path):
    doc = make_report(tmp_path, "До", {"page_break": True}, "После")
    assert doc.paragraphs[-2]._p.xpath('./w:r/w:br[@w:type="page"]')
    with pytest.raises(ValueError, match="page_break"):
        make_report(tmp_path, "Текст", {"page_break": {}})
    with pytest.raises(ValueError, match="page_break"):
        make_report(tmp_path, "Текст", {"page_break": True}, {"type": "page_break"}, "Еще")


def test_include_uses_source_relative_paths_and_document_wide_ids(tmp_path):
    folder = tmp_path / "chapters"
    folder.mkdir()
    (folder / "figure.png").write_bytes((Path(__file__).resolve().parents[1] / "examples/scope.png").read_bytes())
    (folder / "intro.yaml").write_text("blocks:\n- h2: График\n- include: part.json\n", encoding="utf-8")
    part = folder / "part.json"
    part.write_text(json.dumps([{"figure": {"path": "figure.png", "id": "plot", "caption": "Рост"}}]))
    include = {"include": "chapters/intro.yaml"}
    doc = make_report(tmp_path, "На рисунке {{plot}}.", include)
    assert len(doc.inline_shapes) == 1
    assert "На рисунке 1." in [p.text for p in doc.paragraphs]
    with pytest.raises(ValueError, match="Повтор id"):
        make_report(tmp_path, include, include)
    part.write_text(json.dumps([{"type": "include", "path": "intro.yaml"}]))
    with pytest.raises(ValueError, match="Цикл include"):
        make_report(tmp_path, include)
    with pytest.raises(ValueError, match="missing.yaml"):
        make_report(tmp_path, {"include": {"path": "missing.yaml"}})


def test_section_changes_only_following_pages(tmp_path):
    options = {"orientation": "landscape", "paper": "A4", "margins_cm": {"left": 1.5}}
    doc = make_report(tmp_path, "До", {"section": options}, "Альбомная страница",
                      {"section": {"orientation": "portrait"}}, "Книжная страница")
    assert len(doc.sections) == 4
    before, landscape, after = doc.sections[-3:]
    assert before.page_width < before.page_height
    assert landscape.page_width.cm == pytest.approx(29.7, abs=0.01)
    assert landscape.left_margin.cm == pytest.approx(1.5, abs=0.01)
    assert after.page_width < after.page_height
    assert not after._sectPr.xpath("./w:pgNumType")
    with pytest.raises(ValueError, match="orientation"):
        make_report(tmp_path, "Текст", {"section": {"orientation": "bad"}}, "Итог")
