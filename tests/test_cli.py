import json
import unittest
from contextlib import redirect_stderr, redirect_stdout
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import yaml
from docx import Document

from docx_report.cli import main
from docx_report.covers import load_registry
from docx_report.render import compose
from docx_report.spec import load_spec


_STYLES = Path(__file__).resolve().parents[1] / "docx_report" / "assets" / "cover.docx"
_HEADER = "profile: navigation\nnumber: 6\ntitle: Проверка\nblocks:\n- h1: Модель\n"


class CliTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name) / "Отчёт 6–7.yaml"

    def invoke(self, *args, status=0):
        out, err = StringIO(), StringIO()
        with patch("subprocess.run", side_effect=AssertionError("unexpected renderer")):
            with redirect_stdout(out), redirect_stderr(err):
                code = main(list(map(str, args)))
        self.assertEqual(code, status, err.getvalue())
        if status:
            self.assertTrue(err.getvalue())
            return err.getvalue()
        self.assertFalse(err.getvalue())
        return out.getvalue()

    def test_profile_init_and_check_round_trip(self):
        registry = self.path.with_suffix(".json")
        registry.write_text(json.dumps({
            "extra": {"discipline": "Математика", "teacher": "Иванов И.И."}
        }), encoding="utf-8")
        listing = self.invoke("profiles", "--registry", registry)
        self.assertIn("navigation", listing)
        self.assertIn("Математика", listing)
        self.invoke("init", self.path, "--registry", registry, "--profile", "extra",
                    "--number", "6–7", "--title", "Расчёт: вход и выход")
        draft = yaml.safe_load(self.path.read_text(encoding="utf-8"))
        self.assertEqual(draft["number"], "6–7")
        self.assertEqual(draft["profile"], "extra")
        self.assertEqual(draft["title"], "Расчёт: вход и выход")
        self.assertTrue(self.invoke("check", self.path, "--registry", registry,
                                    "--styles", _STYLES))
        self.assertFalse(self.path.with_suffix(".docx").exists())

    def test_bad_outline_reports_context(self):
        cases = [
            ("- p: abc\n  p: def", "повторный ключ"),
            ("- equation: {id: eq, text: x}\n- equation: {id: eq, text: y}", "eq"),
            ("- См. рисунок {{missing}}.", "missing"),
            ("- h3: Результат\n- Замер", "уровень"),
            ("- table: {caption: Данные, headers: [A, B], rows: [[1]]}", "таблицы 1"),
            ("- table: {caption: Данные, headers: [A], rows: []}", "rows"),
            ("- figure: {caption: Схема, path: absent.png}", "absent.png"),
        ]
        for body, hint in cases:
            with self.subTest(body=body):
                self.path.write_text(_HEADER + body + "\n", encoding="utf-8")
                error = self.invoke("check", self.path, "--styles", _STYLES, status=2)
                self.assertIn(hint, error)

    def test_init_preserves_existing_outline(self):
        self.path.write_bytes(b"keep")
        self.invoke("init", self.path, "--profile", "navigation", "--number", "1",
                    "--title", "Тема", status=2)
        self.assertEqual(self.path.read_bytes(), b"keep")

    def test_build_rejects_existing_output_before_rendering(self):
        self.path.write_text(_HEADER + "- Эксперимент\n", encoding="utf-8")
        for suffix in (".pdf", ".docx"):
            with self.subTest(suffix=suffix):
                dest = self.path.with_name(f"existing-{suffix[1:]}{suffix}")
                dest.write_bytes(b"keep")
                self.invoke("build", self.path, "--styles", _STYLES, "--pdf",
                            "-o", dest.with_suffix(".docx"), status=2)
                self.assertEqual(dest.read_bytes(), b"keep")
                other = ".pdf" if suffix == ".docx" else ".docx"
                self.assertFalse(dest.with_suffix(other).exists())

    def test_toc_fields_target_distinct_bookmarks_for_identical_titles(self):
        self.path.write_text(_HEADER + """- h2: Данные
- h3: Первый замер
- Результат
- h1: Проверка
- h2: Данные
- Второй замер
- conclusion: Вывод
- Итог
""", encoding="utf-8")
        spec = load_spec(self.path, load_registry())
        doc, _ = compose(spec, self.path.parent, _STYLES)
        buffer = BytesIO()
        doc.save(buffer)
        saved = Document(buffer)
        entries = [p for p in saved.paragraphs if p.style and p.style.name.startswith("toc ")]
        self.assertEqual([p.text.split("\t")[0] for p in entries], [
            "1. Модель", "1.1. Данные", "1.1.1. Первый замер",
            "2. Проверка", "2.1. Данные", "Вывод",
        ])
        fields = [x.strip() for x in saved.element.xpath("//w:instrText/text()")]
        self.assertEqual(sum(f.startswith("TOC ") for f in fields), 1)
        anchors = saved.element.xpath("//w:hyperlink/@w:anchor")
        self.assertEqual(len(set(anchors)), len(entries))
        self.assertEqual([f.split()[1] for f in fields if f.startswith("PAGEREF ")], anchors)
        headings = [p for p in saved.paragraphs if p.style and p.style.name in
                    ("Заголовок 1", "Заголовок 2", "Заголовок 3+")]
        self.assertEqual([p._p.xpath("./w:bookmarkStart/@w:name")[0] for p in headings],
                         anchors)
