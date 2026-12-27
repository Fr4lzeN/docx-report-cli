"""Stable Word semantics. Update only after reviewing a deliberate change."""
import json
import os
from pathlib import Path

from lxml.etree import QName
import pytest

from docx_report.config import Settings
from docx_report.render import compose
from docx_report.spec import load_spec

HERE = Path(__file__).parent
EXAMPLES = HERE.parent / "examples"
GOLDEN = HERE / "snapshots"


def normalized(element):
    """Keep ordered properties and content, dropping editor-specific revision ids."""
    attrs = {QName(k).localname: v for k, v in element.attrib.items()
             if not QName(k).localname.startswith("rsid")}
    return [QName(element).localname, attrs, element.text or "",
            [normalized(e) for e in element if not QName(e).localname.startswith("rsid")]]


def snapshot(doc):
    body = doc.element.body
    roles = set(body.xpath(".//w:pStyle/@w:val | .//w:tblStyle/@w:val"))
    return {
        "paragraphs": [[p.style.name, p.text] for p in doc.paragraphs],
        "tables": [[[c.text for c in r.cells] for r in t.rows] for t in doc.tables],
        "fields": body.xpath(".//w:instrText/text()"),
        "links": body.xpath(".//w:hyperlink/@w:anchor"),
        "bookmarks": body.xpath(".//w:bookmarkStart/@w:name"),
        "inline": [[s.width, s.height] for s in doc.inline_shapes],
        "numbering": [normalized(e) for e in body.xpath(".//w:numPr")],
        "sections": [normalized(e) for e in body.xpath(".//w:sectPr")],
        "footer": [s.footer._element.xpath(".//w:instrText/text()") for s in doc.sections],
        "styles": {s.name: normalized(s.element) for s in doc.styles if s.style_id in roles},
    }


def example(custom):
    settings = Settings(EXAMPLES / "university.yaml" if custom else "-")
    spec = load_spec(EXAMPLES / "integrator.yaml", settings.profiles)
    spec["year"] = 2026
    return compose(spec, EXAMPLES, **settings.templates(spec["profile_name"]))


@pytest.mark.parametrize("custom", [False, True], ids=["builtin", "mapped"])
def test_docx_snapshot(custom):
    doc, _ = example(custom)
    path = GOLDEN / ("mapped.json" if custom else "builtin.json")
    actual = snapshot(doc)
    if os.environ.get("UPDATE_DOCX_SNAPSHOTS") == "1" and not os.getenv("CI"):
        path.write_text(json.dumps(actual, ensure_ascii=False, sort_keys=True, indent=1) + "\n",
                        encoding="utf-8")
    assert actual == json.loads(path.read_text(encoding="utf-8"))
