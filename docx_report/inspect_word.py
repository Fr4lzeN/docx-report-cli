"""Read formatting from Word files without starting a renderer or editing the source."""
from collections import Counter
from pathlib import Path
from zipfile import ZipFile, BadZipFile

from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Twips
from lxml.etree import XMLSyntaxError

from .title_template import read_cover


def _attr(node, tag, attr="val"):
    if node is None:
        return None
    element = node.find(qn("w:" + tag))
    return element.get(qn("w:" + attr)) if element is not None else None


def _properties(element):
    """Subset of paragraph and run settings understood by the importer."""
    result = {}
    para = element.find(qn("w:pPr"))
    run = element.find(qn("w:rPr"))
    for source, tag, key in [
        (run, "b", "bold"), (run, "i", "italic"), (run, "caps", "all_caps"),
        (run, "u", "underline"), (para, "pageBreakBefore", "page_break_before"),
        (para, "keepNext", "keep_with_next"),
    ]:
        if source is not None and source.find(qn("w:" + tag)) is not None:
            result[key] = _attr(source, tag) not in ("0", "false", "off", "none")
    font = _attr(run, "rFonts", "ascii") or _attr(run, "rFonts", "hAnsi")
    if font:
        result["font"] = font
    if size := _attr(run, "sz"):
        result["size"] = int(size) / 2
    if color := _attr(run, "color"):
        result["color"] = color
    if alignment := _attr(para, "jc"):
        result["align"] = {"both": "justify", "start": "left", "end": "right"}.get(
            alignment, alignment)
    for attr, key in [("left", "left_cm"), ("right", "right_cm"),
                      ("firstLine", "first_line_cm"), ("hanging", "first_line_cm")]:
        if (value := _attr(para, "ind", attr)) is not None:
            result[key] = round(Twips(int(value)).cm, 3) * (-1 if attr == "hanging" else 1)
    for side in ("before", "after"):
        if (space := _attr(para, "spacing", side)) is not None:
            result[f"space_{side}_pt"] = Twips(int(space)).pt
    if line := _attr(para, "spacing", "line"):
        rule = _attr(para, "spacing", "lineRule") or "auto"
        if rule == "auto":
            result["line_spacing"] = int(line) / 240
        else:
            result["line_spacing_pt"] = Twips(int(line)).pt
            result["line_rule"] = rule
    if outline := _attr(para, "outlineLvl"):
        result["outline_level"] = int(outline) + 1
    borders = element.find(qn("w:tblPr") + "/" + qn("w:tblBorders"))
    if borders is not None:
        result["borders"] = {edge.tag.split("}")[-1]: {
            attr.split("}")[-1]: val for attr, val in edge.items()} for edge in borders}
    return result


def _describe(styles):
    by_id = {node.styleId: node for node in styles.style_lst}
    items = []
    for node in by_id.values():
        if not node.name_val:
            continue
        chain = []
        ancestor = node
        while ancestor is not None:
            if ancestor in chain:
                raise ValueError(f"Цикл наследования стиля {node.name_val}")
            chain.append(ancestor)
            ancestor = by_id.get(ancestor.basedOn_val)
        props = {}
        for layer in reversed(chain):
            props.update(_properties(layer))
        items.append(dict(id=node.styleId, name=node.name_val, type=node.get(qn("w:type")),
                          based_on=node.basedOn_val, properties=props))
    return items


def inspect_styles(path: Path) -> list[dict]:
    """Report source names verbatim so they can be passed back to the style mapper."""
    try:
        with ZipFile(path) as src:
            root = parse_xml(src.read("word/styles.xml"))
    except (BadZipFile, KeyError, XMLSyntaxError) as exc:
        raise ValueError(f"Не удалось прочитать стили Word из {path}") from exc
    if root.tag != qn("w:styles"):
        raise ValueError(f"В {path} нет списка стилей Word")
    return _describe(root)


def _page_numbers(doc, section, inherited):
    props = section._sectPr
    numbers = dict(inherited)
    numbers.pop("start", None)
    if start := _attr(props, "pgNumType", "start"):
        numbers["start"] = int(start)
    for position in ("header", "footer"):
        refs = props.xpath(f'./w:{position}Reference[@w:type="default"]/@r:id')
        if not refs:
            continue
        band = doc.part.related_parts[refs[0]].element
        if numbers.get("position") == position:
            numbers = {"enabled": False, **{k: v for k, v in numbers.items() if k == "start"}}
        for p in band.xpath(".//w:p"):
            codes = p.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr")
            if any(code.upper().split()[:1] == ["PAGE"] for code in codes):
                numbers.update(enabled=True, position=position)
                align = _attr(p.pPr, "jc")
                if align in ("left", "center", "right"):
                    numbers["align"] = align
    return numbers


def _sections(doc):
    from .layout import _PAPER_CM
    sections = []
    numbers = {"enabled": False}
    for section in doc.sections:
        numbers = _page_numbers(doc, section, numbers)
        record = {"page_numbers": numbers, "margins_cm": {}}
        width, height = section.page_width, section.page_height
        if width and height:
            record["orientation"] = "landscape" if width > height else "portrait"
            record["dimensions_cm"] = [round(width.cm, 3), round(height.cm, 3)]
            for name, dimensions in _PAPER_CM.items():
                if all(abs(a - b) < 0.05 for a, b in zip(sorted(record["dimensions_cm"]), dimensions)):
                    record["paper"] = name
                    break
        for edge in ("top", "bottom", "left", "right"):
            margin = getattr(section, edge + "_margin")
            if margin is not None:
                record["margins_cm"][edge] = round(margin.cm, 3)
        sections.append(record)
    return sections


def inspect_document(path: Path) -> dict:
    doc = read_cover(path)
    body = doc.element.body
    used = Counter(body.xpath(".//w:pStyle/@w:val | .//w:rStyle/@w:val | .//w:tblStyle/@w:val"))
    normal = doc.styles.default(WD_STYLE_TYPE.PARAGRAPH)
    if normal is not None:
        used[normal.style_id] += len(body.xpath(".//w:p[not(w:pPr/w:pStyle)]"))
    styles = [dict(style, uses=used[style["id"]]) for style in _describe(doc.styles.element)
              if used[style["id"]]]
    return dict(styles=styles, sections=_sections(doc))
