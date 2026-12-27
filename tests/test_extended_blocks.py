import json
from io import BytesIO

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
