import json
import unittest
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from lxml import etree

from docx_report.covers import load_registry, make_document


_COVER = Path(__file__).resolve().parents[1] / "docx_report" / "assets" / "cover.docx"


class CoversTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.directory = Path(temp.name)
        self.registry = load_registry()

    def test_external_profiles_extend_or_replace_without_changing_builtins(self):
        path = self.directory / "профили.json"
        extra = {
            "navigation": {"discipline": "Навигация", "teacher": "Иванов И.И."},
            "new": {"discipline": "Алгебра", "teacher": "Петров П.П.", "group": "А-01"},
        }
        path.write_text(json.dumps(extra, ensure_ascii=False), encoding="utf-8-sig")
        merged = load_registry(path)
        self.assertEqual(merged["navigation"]["teacher"], "Иванов И.И.")
        self.assertEqual(merged["new"]["group"], "А-01")
        self.assertEqual(merged["systems"], self.registry["systems"])
        self.assertEqual(load_registry(), self.registry)

    def test_incomplete_or_misspelled_profiles_fail(self):
        path = self.directory / "bad.json"
        for bad in ([], {"a": {}}, {"a": {"teacher": " ", "discipline": "A"}},
                    {"a": {"teacher": "B", "discipline": "A", "grop": "1"}}):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                path.write_text(json.dumps(bad), encoding="utf-8")
                load_registry(path)

    def test_native_cover_and_clean_body_survive_round_trip(self):
        for key in ("navigation", "reliability", "systems", "control", "modeling"):
            with self.subTest(key=key):
                profile = self.registry[key]
                doc = make_document(profile, "08", "Угол < 45° & угол > 0°", 2030, _COVER)
                buffer = BytesIO()
                doc.save(buffer)
                saved = Document(buffer)
                text = "\n".join(p.text for p in saved.paragraphs)
                for field in ("discipline", "teacher", "reviewer_label", "student", "group",
                              "institution", "department", "city"):
                    self.assertIn(profile[field], text)
                self.assertIn("«Практическая работа № 08»", text)
                self.assertIn("«Угол < 45° & угол > 0°»", text)
                self.assertEqual(text.count("подпись"), 2)
                self.assertTrue(text.endswith("Москва 2030"))
                self.assertEqual(len(saved.inline_shapes), 0)
                self.assertNotIn("{", text)
                self.assertNotIn("}", text)
                self.assertFalse(saved.core_properties.author)
                self.assertFalse(saved.core_properties.last_modified_by)
                self.assertEqual(len(saved.sections), 2)
                self.assertEqual([s.left_margin.twips for s in saved.sections], [1701, 1361])
                self.assertTrue(saved.sections[1].different_first_page_header_footer)
                self.assertEqual(saved.element.body[-1].tag, qn("w:sectPr"))
                self.assertTrue(saved.element.body[-2].xpath("./w:pPr/w:sectPr"))
                self.assertEqual(saved.sections[1].footer._element.xpath(".//w:instrText/text()"), ["PAGE"])
                self.assertFalse(saved.settings.element.xpath("./w:linkStyles | ./w:attachedTemplate"))
                with ZipFile(buffer) as archive:
                    names = archive.namelist()
                    self.assertFalse(any(p.startswith("word/media/") for p in names))
                    self.assertFalse(any(p.startswith("customXml/") for p in names))
                    for part in names:
                        if part.endswith(".rels"):
                            self.assertNotIn(b'TargetMode="External"', archive.read(part))

    def test_long_title_uses_a_spacer_without_touching_the_signatures(self):
        profile = self.registry["navigation"]
        title = "Исследование инерциальной системы с погрешностями на базе МЭМС-акселерометра"
        long = make_document(profile, "8", title, 2026, _COVER)
        short = make_document(profile, "9", "Навигация", 2026, _COVER)
        self.assertEqual(len(long.paragraphs), len(short.paragraphs) - 1)
        self.assertIn(f"«{title}»", [p.text for p in long.paragraphs])
        # Only the blank line below the title may be consumed. Compare all
        # subsequent paragraphs from the first signature through the section break.
        suffixes = []
        for doc in (short, long):
            texts = [p.text for p in doc.paragraphs]
            suffixes.append(texts[texts.index("Работу выполнил"):])
        self.assertEqual(suffixes[0], suffixes[1])

    def test_style_pack_ids_are_local_and_do_not_override_native_numbering(self):
        with ZipFile(_COVER) as archive:
            root = parse_xml(archive.read("word/styles.xml"))
        heading = root.xpath('./w:style[w:name/@w:val="Заголовок 1"]')[0]
        native_id = heading.styleId
        heading.styleId = "OtherHeading"
        heading.xpath("./w:rPr/w:sz")[0].set(qn("w:val"), "38")
        for ref in root.xpath("./w:style/w:basedOn | ./w:style/w:next"):
            if ref.get(qn("w:val")) == native_id:
                ref.set(qn("w:val"), heading.styleId)
        native_list = heading.pPr.numPr.numId.val
        for ref in root.xpath(f'.//w:numId[@w:val="{native_list}"]'):
            ref.set(qn("w:val"), "111")
        source = self.directory / "styles.dotx"
        with ZipFile(source, "w") as archive:
            archive.writestr("word/styles.xml", etree.tostring(root))
        doc = make_document(self.registry["navigation"], "7", "Проверка", 2026, source)
        self.assertEqual(doc.styles["Заголовок 1"].font.size.pt, 19)
        self.assertEqual(doc.styles["Заголовок 1"].style_id, native_id)
        self.assertEqual(doc.styles["Заголовок не в содержании"].base_style.style_id, native_id)
        self.assertEqual(doc.styles["Заголовок 2"].element.pPr.numPr.numId.val, native_list)
        self.assertEqual(doc.styles["toc 1"].element.pPr.numPr.numId.val, 0)

    def test_incompatible_styles_report_the_missing_names(self):
        source = self.directory / "other.docx"
        Document().save(source)
        with self.assertRaisesRegex(ValueError, "Заголовок 1"):
            make_document(self.registry["navigation"], "7", "Проверка", 2026, source)

    def test_missing_heading_numbering_is_reported_before_building_the_body(self):
        source = self.directory / "unnumbered.docx"
        doc = Document(_COVER)
        doc.styles["Заголовок 1"].element.pPr.numPr.numId.val = 0
        doc.save(source)
        with self.assertRaisesRegex(ValueError, "нет нумерации.*Заголовок 1"):
            make_document(self.registry["navigation"], "7", "Проверка", 2026, source)
