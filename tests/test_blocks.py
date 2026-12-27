import base64
import unittest
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm

from docx_report.blocks import render_blocks


_TABLE = {
    "type": "table",
    "caption": "Измерения",
    "headers": ["№", "Скорость, м/с"],
    "rows": [["1", "3,2"], ["2", "4,5"]],
}
_FIGURE = {"type": "figure", "path": "схема.png", "caption": "Схема"}
_EQUATION = {"type": "equation", "text": "ψ̇ = a + b < c"}


def _template():
    doc = Document(Path(__file__).resolve().parents[1] / "docx_report" / "assets" / "cover.docx")
    doc.element.body.clear_content()  # Keep the actual section, styles and list definitions.
    return doc


class BlocksTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.base = Path(temp.name)
        # A 2 by 10 pixel PNG exercises the height limit independently of the width limit.
        (self.base / _FIGURE["path"]).write_bytes(base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAIAAAAKCAIAAAARhxgeAAAAFUlEQVR4nGP8//8/"
            "AwMDEwMYkEsBAM42AxF21HMhAAAAAElFTkSuQmCC"
        ))

    def render(self, blocks, doc=None):
        doc = doc or _template()
        render_blocks(doc, blocks, self.base)
        buffer = BytesIO()
        doc.save(buffer)
        return Document(buffer)

    def test_native_list_outline_and_bookmarks(self):
        doc = _template()
        cover = doc.add_paragraph("Содержание")
        start = OxmlElement("w:bookmarkStart", {qn("w:name"): "toc", qn("w:id"): "32"})
        cover._p.append(start)
        cover._p.append(OxmlElement("w:bookmarkEnd", {qn("w:id"): "32"}))
        doc = self.render([
            {"type": "h1", "text": "Работа"},
            {"type": "h2", "text": "Замеры"},
            {"type": "h3", "text": "Скорость"},
            {"type": "p", "text": "Описание"},
            {"type": "conclusion", "text": "Вывод"},
        ], doc)
        xml = doc.element
        self.assertEqual(xml.xpath(".//w:bookmarkStart/@w:name"), ["toc", "mgh1", "mgh2", "mgh3", "mgh4"])
        ids = xml.xpath(".//w:bookmarkStart/@w:id")
        self.assertEqual(len(set(ids)), len(ids))
        self.assertEqual(ids, xml.xpath(".//w:bookmarkEnd/@w:id"))
        num_id = doc.styles["Заголовок 1"].element.pPr.numPr.numId.val
        self.assertEqual(xml.xpath(".//w:numPr/w:numId/@w:val"), [str(num_id)] * 3 + ["0"])
        for path in ("w:numPr/w:ilvl", "w:outlineLvl"):
            self.assertEqual(xml.xpath(f".//w:pPr/{path}/@w:val"), ["0", "1", "2", "0"])
        numbering = doc.part.numbering_part.element
        abstract_id, = numbering.xpath(f'./w:num[@w:numId="{num_id}"]/w:abstractNumId/@w:val')
        levels = f'./w:abstractNum[@w:abstractNumId="{abstract_id}"]/w:lvl'
        self.assertEqual(numbering.xpath(levels + "/w:lvlText/@w:val")[:3],
                         ["%1.", "%1.%2.", "%1.%2.%3."])
        self.assertEqual(doc.paragraphs[3].style.name, "Заголовок 3+")
        self.assertEqual(doc.paragraphs[-1].style.name, "Заголовок 1")
        self.assertEqual(doc.paragraphs[1].text, "Работа")

    def test_explicit_references_before_and_after_targets(self):
        doc = self.render([
            {"type": "p", "text": "См. таблицы {{t-2}}, {{t_1}} и рисунок {{fig}}."},
            {**_TABLE, "id": "t_1"},
            {**_FIGURE, "id": "fig"},
            {**_TABLE, "id": "t-2"},
            _EQUATION, {**_EQUATION, "id": "eq"},
            {"type": "p", "text": "По формуле ({{eq}}) и таблице {{t-2}}."},
        ])
        self.assertEqual([p.text for p in doc.paragraphs if p.style.name == "3_обычный"], [
            "См. таблицы 2, 1 и рисунок 1.", "По формуле (2) и таблице 2.",
        ])
        instructions = [s.strip() for s in doc.element.xpath(".//w:instrText/text()")]
        self.assertEqual(instructions, [
            r"REF mgtable2 \h", r"REF mgtable1 \h", r"REF mgfigure1 \h",
            r"SEQ Table \* ARABIC", r"SEQ Figure \* ARABIC", r"SEQ Table \* ARABIC",
            r"SEQ Formula \* ARABIC", r"SEQ Formula \* ARABIC",
            r"REF mgequation2 \h", r"REF mgtable2 \h",
        ])
        self.assertEqual(doc.element.xpath(".//w:fldChar/@w:fldCharType"),
                         ["begin", "separate", "end"] * len(instructions))
        # Only the number is bookmarked, excluding the label, caption and parentheses.
        for bookmark in doc.element.xpath(".//w:bookmarkStart"):
            number = bookmark.get(qn("w:name"))[-1]
            result = []
            for sibling in bookmark.itersiblings():
                if sibling.tag == qn("w:bookmarkEnd"):
                    self.assertEqual(sibling.get(qn("w:id")), bookmark.get(qn("w:id")))
                    break
                result.extend(sibling.itertext(qn("w:t")))
            self.assertEqual(result, [number])

    def test_implicit_mentions_and_opt_out(self):
        doc = self.render([_TABLE, _FIGURE, {**_TABLE, "mention": False}, {**_FIGURE, "mention": False}])
        leads = [p for p in doc.paragraphs if p.style.name == "3_обычный"]
        self.assertEqual([p.text for p in leads], ["См. таблицу 1.", "См. рисунок 1."])
        self.assertTrue(all(p.paragraph_format.keep_with_next for p in leads))
        self.assertTrue(all(p._p.xpath("./w:r/w:instrText") for p in leads))

    def test_table_caption_header_and_row_flow(self):
        doc = self.render([_TABLE])
        caption = doc.paragraphs[-1]
        self.assertEqual(caption.text, "Таблица 1 — Измерения")
        self.assertEqual(caption.style.name, "Надпись таблицы")
        self.assertTrue(caption.paragraph_format.keep_with_next)
        table = doc.tables[0]
        self.assertEqual(caption._p.getnext(), table._tbl)
        self.assertEqual(table.style.name, "Table Grid2")
        self.assertFalse(table.autofit)
        self.assertGreater(table.columns[1].width, table.columns[0].width)
        for i, row in enumerate(table.rows):
            self.assertTrue(row._tr.xpath("./w:trPr/w:cantSplit"))
            self.assertEqual(bool(row._tr.xpath("./w:trPr/w:tblHeader")), i == 0)
            for cell in row.cells:
                self.assertEqual(cell.paragraphs[0].style.name, "Содержание таблицы")
                self.assertEqual(cell.paragraphs[0].paragraph_format.keep_with_next, i == 0)

    def test_portrait_figure_with_caption(self):
        doc = self.render([{**_FIGURE, "width_cm": 100}, {**_FIGURE, "width_cm": 2}])
        section = doc.sections[-1]
        large, small = doc.inline_shapes
        self.assertLess(large.height, section.page_height - section.top_margin - section.bottom_margin)
        self.assertAlmostEqual(large.height / large.width, 5, places=4)
        self.assertEqual(small.width, Cm(2))
        self.assertEqual(small.height, Cm(10))
        picture, caption = doc.paragraphs[-2:]
        self.assertEqual(picture.style.name, "6_рисунок")
        self.assertTrue(picture.paragraph_format.keep_with_next)
        self.assertEqual(caption.style.name, "Иллюстрации")
        self.assertEqual(caption.text, "Рисунок 2 — Схема")
        self.assertFalse(caption.paragraph_format.keep_with_next)

    def test_equation_group_separate_from_preceding_table(self):
        doc = self.render([_TABLE, _EQUATION, _EQUATION])
        grid, equations = doc.tables
        self.assertEqual(grid._tbl.getnext().tag, qn("w:p"))
        self.assertEqual(len(equations.rows), 2)
        for i, row in enumerate(equations.rows, 1):
            self.assertTrue(row._tr.xpath("./w:trPr/w:cantSplit"))
            math = row.cells[1]._tc.xpath(".//m:oMathPara/m:oMath/m:r/m:t/text()")
            self.assertEqual(math, [_EQUATION["text"]])
            self.assertEqual(row.cells[2].text, f"({i})")
