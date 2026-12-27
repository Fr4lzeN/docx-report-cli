from io import BytesIO

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_report.placeholders import fill_cover


def _roundtrip(doc):
    buffer = BytesIO()
    doc.save(buffer)
    return Document(buffer)


def test_literal_context_and_formatting_across_runs():
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("Практическая работа №").italic = True
    p.add_run("[").bold = True
    p.add_run("%")
    p.add_run("s]. ").underline = True
    p.add_run("{tit")
    p.add_run("le}")
    fill_cover(doc, {"number": "08", "title": "Сигнал < 3 & 4"},
               {"number": "работа №[%s]"})
    saved = _roundtrip(doc).paragraphs[0]
    assert saved.text == "Практическая работа №08. Сигнал < 3 & 4"
    assert saved.runs[0].italic and saved.runs[0].text.endswith("№")
    assert saved.runs[1].bold and saved.runs[1].text == "08"
    assert saved.runs[3].underline and saved.runs[3].text == ". "


def test_table_headers_footer_and_two_distinct_percent_slots():
    doc = Document()
    cell = doc.add_table(rows=1, cols=1).cell(0, 0)
    cell.text = "Выполнил: %s. Проверил: %s"
    section = doc.sections[0]
    section.header.paragraphs[0].text = "[[УЧЕНИК]] / [[УЧЕНИК]]"
    section.footer.paragraphs[0].text = "{city} {year}"
    fill_cover(doc, {"student": "А", "teacher": "Б", "short": "В", "city": "Москва", "year": 2031},
               {"student": "Выполнил: %s", "teacher": "Проверил: %s", "short": "[[УЧЕНИК]]"})
    saved = _roundtrip(doc)
    assert saved.tables[0].cell(0, 0).text == "Выполнил: А. Проверил: Б"
    assert saved.sections[0].header.paragraphs[0].text == "В / В"
    assert saved.sections[0].footer.paragraphs[0].text == "Москва 2031"


def test_textbox_matches_once_and_preserves_its_drawing():
    doc = Document()
    p = doc.add_paragraph("Снаружи ")
    drawing = OxmlElement("w:drawing")
    textbox = OxmlElement("w:txbxContent")
    nested = OxmlElement("w:p")
    for part in ("{stu", "dent}"):
        run = OxmlElement("w:r")
        node = OxmlElement("w:t")
        node.text = part
        run.append(node)
        nested.append(run)
    textbox.append(nested)
    drawing.append(textbox)
    p.add_run()._r.append(drawing)
    p.add_run("{student}")
    fill_cover(doc, {"student": "Иванов"})
    saved = _roundtrip(doc)
    assert saved.paragraphs[0].text == "Снаружи Иванов"
    assert saved.element.xpath("//w:drawing//w:txbxContent//w:t/text()") == ["Иванов"]


def test_find_replace_multiple_fields_and_nonrecursive_values():
    doc = Document()
    p = doc.add_paragraph("Практическая работа № 1 • {student} • {teacher}")
    fill_cover(doc, {"number": 7, "student": "{teacher}", "teacher": "А. Б."},
               {"number": {"find": "Практическая работа № 1", "replace": "Работа №%s"}})
    assert p.text == "Работа №7 • {teacher} • А. Б."


def test_newlines_and_tabs_in_inserted_text():
    doc = Document()
    doc.add_paragraph("«{title}»")
    fill_cover(doc, {"title": "Строка 1\nСтрока\t2"})
    assert _roundtrip(doc).paragraphs[0].text == "«Строка 1\nСтрока\t2»"


@pytest.mark.parametrize("patterns", [
    {"number": "[нет метки]"},
    {"absent": "[номер]"},
    {"number": "номер", "title": "мер]"},
    {"number": "[номер]", "title": "[номер]"},
    {"number": {"find": "номер", "replace": "нет подстановки"}},
    {"number": {"find": "номер"}},
    {"number": "%s, %s"},
    {"number": " "},
    {"number": False},
    [],
])
def test_bad_patterns_do_not_leave_partial_changes(patterns):
    doc = Document()
    p = doc.add_paragraph("{student}")
    doc.add_paragraph("[номер]")
    with pytest.raises(ValueError):
        fill_cover(doc, {"number": 1, "title": "Тема", "student": "Студент"}, patterns)
    assert p.text == "{student}"


def test_paragraph_and_tab_are_hard_boundaries():
    doc = Document()
    doc.add_paragraph("{stud")
    doc.add_paragraph("ent} {stud\tent}")
    fill_cover(doc, {"student": "Имя"})
    assert [p.text for p in doc.paragraphs] == ["{stud", "ent} {stud\tent}"]
