"""Additional snapshots for the report features introduced after the legacy baseline."""
from io import BytesIO
import json
import os
from zipfile import ZipFile

from docx import Document
from docx.oxml import parse_xml
from lxml.etree import QName

from docx_report.config import Settings
from docx_report.render import compose
from docx_report.spec import load_spec
from test_snapshots import GOLDEN


def rich_example(tmp_path):
    source = tmp_path / "report.yaml"
    source.write_text(r"""
profile: navigation
number: 6–7
year: 2026
title: Измерение длины вектора
blocks:
  - h1: Измерения
  - h2: Метод
  - "Длина вектора вычислена по формуле ({{length}})."
  - equation: {id: length, latex: 'L=\sqrt{x^2+y^2}'}
  - list: {ordered: true, items: [Записать координаты., Рассчитать длину.]}
  - code: {language: Python, text: "length = (x**2 + y**2)**0.5"}
  - section: {orientation: landscape}
  - h1: Результаты
  - "Для всех точек из таблицы {{points}} на рисунке {{plot}} показана длина вектора."
  - table:
      id: points
      caption: Исходные данные
      headers: [Группа, x, y]
      widths: [2, 1, 1]
      merges: [[2, 1, 3, 1]]
      rows: [[A, 3, 4], [null, 6, 8], [Б, 9, 12]]
  - chart:
      id: plot
      kind: bar
      categories: [1, 2, 3]
      series: [{name: Длина, values: [5, 10, 15]}]
      caption: Длина вектора
""", encoding="utf-8")
    config = tmp_path / "config.yaml"
    config.write_text("""
layout:
  footer: "Лист {page}"
  page_numbers: {start: 1}
  breaks: {h1: section}
toc: {depth: 1, title: Оглавление}
captions:
  figure: {numbering: chapter}
  table: {numbering: chapter}
""", encoding="utf-8")
    settings = Settings(config)
    return compose(load_spec(source, settings.profiles), tmp_path, **settings.templates("navigation"))


def test_serialized_rich_blocks(tmp_path):
    doc, _ = rich_example(tmp_path)
    output = BytesIO()
    doc.save(output)
    body = Document(output).element.body
    with ZipFile(output) as package:
        chart = parse_xml(package.read("word/charts/chart1.xml"))
    actual = {
        "paragraphs": ["".join(p.xpath(".//w:t/text()")) for p in body.xpath("./w:p")],
        "field_codes": body.xpath(".//w:instrText/text()"),
        "math": [[QName(node).localname, node.text] for node in body.xpath(".//m:oMath//*")],
        "chart": [[QName(n).localname, n.get("val"), n.text] for n in chart.iter()],
        "section_sizes": [[n.get(k) for k in sorted(n.attrib)] for n in body.xpath(".//w:pgSz")],
        "table_widths": body.xpath(".//w:gridCol/@w:w"),
        "merges": [list(n.attrib.values()) for n in body.xpath(".//w:vMerge")],
        "list_levels": body.xpath(".//w:ilvl/@w:val"),
    }
    path = GOLDEN / "rich.json"
    if os.environ.get("UPDATE_DOCX_SNAPSHOTS") == "1" and not os.getenv("CI"):
        path.write_text(json.dumps(actual, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    assert actual == json.loads(path.read_text(encoding="utf-8"))
