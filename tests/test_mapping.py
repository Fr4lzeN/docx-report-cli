from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml.etree import tostring

from docx_report.blocks import render_blocks
from docx_report.covers import make_document
from docx_report.mapping import STYLE_NAMES, apply_map
from docx_report.toc import contents


class StyleMappingTest(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "styles.docx"
        self.doc = Document()
        for role, name in STYLE_NAMES.items():
            kind = WD_STYLE_TYPE.TABLE if role == "table" else WD_STYLE_TYPE.PARAGRAPH
            self.doc.styles.add_style(name, kind)
        heading = self.doc.styles["Заголовок 1"]
        heading.paragraph_format.page_break_before = True
        props = heading.element.get_or_add_pPr().get_or_add_numPr()
        props.get_or_add_numId().val = 42
        props.get_or_add_ilvl().val = 0

        self.source = Document()
        base = self.source.styles.add_style("Стиль основы", WD_STYLE_TYPE.PARAGRAPH)
        base.base_style = self.source.styles["Normal"]
        base.font.name = "Georgia"
        base.font.size = Pt(11)
        base.paragraph_format.space_before = Pt(10)
        child = self.source.styles.add_style("Раздел отчёта", WD_STYLE_TYPE.PARAGRAPH)
        child.base_style = base
        child.font.size = Pt(17)
        child.paragraph_format.page_break_before = False
        child.paragraph_format.space_after = Pt(3)
        child.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        foreign = child.element.get_or_add_pPr().get_or_add_numPr()
        foreign.get_or_add_numId().val = 101
        foreign.get_or_add_ilvl().val = 4
        self.source.save(self.path)

    def test_inheritance_and_ids_after_save(self):
        untouched = self.doc.styles["Заголовок 2"].element.xml
        native_id = self.doc.styles["Заголовок 1"].style_id
        apply_map(self.doc, self.path, {"h1": "Раздел отчёта", "p": "Стильосновы"})
        self.assertEqual(self.doc.styles["Заголовок 2"].element.xml, untouched)
        stream = BytesIO()
        self.doc.save(stream)
        saved = Document(stream)
        heading = saved.styles["Заголовок 1"]
        self.assertEqual(heading.style_id, native_id)
        self.assertEqual(heading.font.name, "Georgia")
        self.assertEqual(heading.font.size.pt, 17)
        self.assertEqual(heading.paragraph_format.space_after.pt, 3)
        self.assertEqual(heading.paragraph_format.space_before.pt, 10)
        self.assertEqual(heading.paragraph_format.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        self.assertTrue(heading.paragraph_format.page_break_before)
        self.assertEqual(heading.element.pPr.numPr.numId.val, 42)
        self.assertEqual(heading.element.pPr.numPr.ilvl.val, 0)
        self.assertEqual(saved.styles["3_обычный"].font.size.pt, 11)
        self.assertIsNone(saved.styles["3_обычный"].element.pPr.numPr)
        self.assertNotIn("Стиль основы", saved.styles)

    def test_map_all_roles_from_styles_only_package(self):
        self.source.styles["Normal"].font.name = "Cambria"
        source = self.path.with_suffix(".dotx")
        with ZipFile(source, "w") as archive:
            archive.writestr("word/styles.xml", tostring(self.source.styles.element))
        mapping = dict.fromkeys(STYLE_NAMES, "Normal")
        mapping.update(h2="Heading 1", table="Table Grid")
        apply_map(self.doc, source, mapping)
        self.assertTrue(self.doc.styles["Заголовок 2"].font.bold)
        self.assertTrue(self.doc.styles["Table Grid2"].element.xpath(".//w:tblBorders"))
        for key in mapping.keys() - {"table", "h2"}:
            self.assertEqual(self.doc.styles[STYLE_NAMES[key]].font.name, "Cambria")

    def test_conditional_table_style(self):
        first_row = OxmlElement("w:tblStylePr", {qn("w:type"): "firstRow"})
        props = OxmlElement("w:rPr")
        props.append(OxmlElement("w:b"))
        first_row.append(props)
        self.source.styles["Table Grid"].element.append(first_row)
        self.source.save(self.path)
        apply_map(self.doc, self.path, {"table": "TableGrid"})
        self.assertTrue(self.doc.styles["Table Grid2"].element.xpath(
            './w:tblStylePr[@w:type="firstRow"]/w:rPr/w:b'
        ))

    def test_invalid_mappings_are_atomic(self):
        original = self.doc.styles.element.xml
        for mapping, reason in [
            ({}, "непустой"), ({"header": "Normal"}, "роль"),
            ({"p": 42}, "имя"), ({"p": " "}, "имя"),
            ({"h1": "Раздел отчёта", "p": "Неверный"}, "Не найден"),
            ({"table": "Heading 1"}, "Тип"), ({"p": "Table Grid"}, "Тип"),
        ]:
            with self.subTest(mapping=mapping), self.assertRaisesRegex(ValueError, reason):
                apply_map(self.doc, self.path, mapping)
            self.assertEqual(self.doc.styles.element.xml, original)

    def test_custom_headings_with_report_numbering_and_toc(self):
        doc = make_document(
            {"discipline": "Математика", "teacher": "Преподаватель"}, "1", "Пример",
            2026, self.path, mapping={"h1": "Раздел отчёта", "p": "Стиль основы"},
        )
        blocks = [{"type": "h1", "text": "Расчёт"}, {"type": "p", "text": "Проверка"}]
        contents(doc, blocks)
        render_blocks(doc, blocks, self.path.parent)
        heading, body = doc.paragraphs[-2:]
        self.assertEqual(heading.style.font.size.pt, 17)
        self.assertEqual(body.style.font.size.pt, 11)
        native = heading.style.element.pPr.numPr.numId.val
        self.assertEqual(heading._p.pPr.numPr.numId.val, native)
        self.assertNotEqual(native, 101)
        self.assertIn("PAGEREF mgh1", " ".join(doc.element.xpath(".//w:instrText/text()")))

    def test_bad_inheritance(self):
        style = self.source.styles["Стиль основы"]
        for parent, reason in [
            ("Разделотчёта", "Цикл"), ("Unknown", "базовый стиль"), ("TableGrid", "Тип"),
        ]:
            style.element.basedOn_val = parent
            self.source.save(self.path)
            with self.subTest(parent=parent), self.assertRaisesRegex(ValueError, reason):
                apply_map(self.doc, self.path, {"p": "Раздел отчёта"})

    def test_broken_word_package(self):
        self.path.write_bytes(b"invalid")
        with self.assertRaisesRegex(ValueError, "прочитать стили"):
            apply_map(self.doc, self.path, {"p": "Normal"})
