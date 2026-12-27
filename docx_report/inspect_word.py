"""Read formatting from Word files without starting a renderer or editing the source."""
import re
from collections import Counter, defaultdict

from docx.table import Table
from pathlib import Path
from zipfile import ZipFile, BadZipFile

from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Twips
from lxml.etree import XMLSyntaxError

from .title_template import read_cover
from .placeholders import _MARKER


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


def _heading(style, properties):
    level = properties.get("outline_level")
    if level is not None:
        return level if level <= 9 else None
    match = re.fullmatch(r"(?:heading|заголовок)\s*([1-9])\+?", style, re.I)
    return int(match[1]) if match else None


def _heading_number(doc, item, level):
    direct = item._p.pPr
    style = item.style
    num = None
    visited = set()
    while True:
        if direct is not None and direct.numPr is not None:
            num = _attr(direct.numPr, "numId")
            if num is not None:
                break
        if style is None or style.style_id in visited:
            return None
        visited.add(style.style_id)
        direct = style.element.pPr
        style = style.base_style
    if num == "0":
        return None
    try:
        numbering = doc.part.part_related_by(RT.NUMBERING).element
    except KeyError:
        return None
    ids = numbering.xpath(f'./w:num[@w:numId="{int(num)}"]/w:abstractNumId/@w:val')
    if not ids:
        return None
    nodes = numbering.xpath(
        f'./w:abstractNum[@w:abstractNumId="{int(ids[0])}"]/w:lvl[@w:ilvl="{level - 1}"]')
    if not nodes:
        return None
    return {"format": _attr(nodes[0], "numFmt"), "pattern": _attr(nodes[0], "lvlText"),
            "start": _attr(nodes[0], "start")}


def _records(doc, styles):
    by_id = {s["id"]: s["properties"] for s in styles}
    for item in doc.iter_inner_content():
        style = item.style
        name = style.element.name_val if style is not None else ""
        if isinstance(item, Table):
            if item._tbl.xpath(".//m:oMath"):
                continue
            cells = item._tbl.xpath(".//w:tc/w:p/w:pPr/w:pStyle/@w:val")
            cell = Counter(cells).most_common(1)
            cell_style = doc.styles.get_by_id(cell[0][0], WD_STYLE_TYPE.PARAGRAPH) if cell else None
            yield {"kind": "table", "style": name, "text": "",
                   "markers": [m.group() for p in item._tbl.xpath(".//w:p")
                               for m in _MARKER.finditer(p.text or "")],
                   "cell": cell_style.element.name_val if cell_style else ""}
            continue
        direct = _properties(item._p)
        run = next((r for r in item.runs if r.text.strip()), None)
        if run is not None:
            direct.update(_properties(run._r))
        props = by_id.get(style.style_id, {}) if style is not None else {}
        drawing = item._p.xpath(".//w:drawing | .//w:pict")
        if item.text.strip() or drawing:
            level = _heading(name, props | direct)
            yield {"kind": "figure" if drawing else "p", "style": name,
                   "text": item.text.strip(), "level": level,
                   "numbering": _heading_number(doc, item, level) if level else None,
                   "direct": direct}


_CAPTION = re.compile(
    r"(?P<label>рис(?:унок|\.)|табл(?:ица|\.)|figure|fig\.|table)"
    r"(?P<space>\s+)(?P<number>\d+(?:\.\d+)*)(?P<separator>\s*[-–—.:]?\s+).+",
    re.I,
)


def _caption(record, records, index, ambiguities):
    match = _CAPTION.fullmatch(record["text"])
    if match is None:
        return None
    kind = "table" if match["label"].lower().startswith(("табл", "table")) else "figure"
    before = index > 0 and records[index - 1]["kind"] == kind
    after = index + 1 < len(records) and records[index + 1]["kind"] == kind
    if not (before or after):
        # A reference in prose is not enough evidence of a caption.
        return None
    rule = {"format": match["label"] + match["space"] + "{number}"
                      + match["separator"] + "{caption}",
            "numbering": "chapter" if "." in match["number"] else "continuous"}
    if before and after:
        ambiguities.append(f"Проверьте положение подписи {kind} между двумя объектами")
    else:
        rule["position"] = "below" if before else "above"
    return kind, rule


def _body(records):
    first = next((i for i, record in enumerate(records) if record.get("level")), 0)
    headings, ambiguities = [], []
    counts = defaultdict(Counter)
    direct = defaultdict(list)
    captions = {}
    for index, record in enumerate(records[first:], first):
        role, style = record["kind"], record["style"]
        if match := _caption(record, records, index, ambiguities):
            kind, rule = match
            role = kind + "_caption"
            if captions.setdefault(kind, rule) != rule:
                ambiguities.append(f"Разные форматы подписи {kind}. Выбран первый образец")
        elif level := record.get("level"):
            role = f"h{level}"
            headings.append(dict(level=level, style=style, text=record["text"],
                                 numbering=record["numbering"]))
        if record.get("cell"):
            counts["cell"][record["cell"]] += 1
        if style:
            counts[role][style] += 1
            if "direct" in record:
                direct[role].append(record["direct"])
    roles = {}
    for role, counts_by_name in counts.items():
        ranked = counts_by_name.most_common()
        if len(ranked) > 1:
            ambiguities.append(f"Для роли {role} встречаются разные стили: {', '.join(counts_by_name)}")
            if ranked[0][1] == ranked[1][1]:
                continue
        roles[role] = ranked[0][0]
    # Only consistent direct formatting is a reasonable candidate for global overrides.
    overrides = {}
    for role, records_in_role in direct.items():
        common = {k: v for k, v in records_in_role[0].items()
                  if all(props.get(k) == v for props in records_in_role)}
        if common:
            overrides[role] = common
    return dict(roles=roles, headings=headings, direct=overrides, captions=captions,
                ambiguities=ambiguities)


def _contents(doc, records):
    codes = doc.element.body.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr")
    toc = next((code for code in codes if code.upper().split()[:1] == ["TOC"]), None)
    roles = {}
    title = None
    depth = 0
    for record in records:
        name = record["style"]
        if name.casefold() in {"toc heading", "заголовок не в содержании"} or (
                record["text"].casefold() in {"содержание", "оглавление", "contents",
                                               "table of contents"}):
            roles["toc_title"] = name
            title = record["text"]
            record["kind"] = "toc"
        elif match := re.fullmatch(r"(?:toc|оглавление|содержание)\s*([1-9])", name, re.I):
            level = int(match[1])
            depth = max(depth, level)
            roles[f"toc{level}"] = name
            record["kind"] = "toc"
    options = {"enabled": bool(toc or depth)}
    if toc:
        if match := re.search(r'\\o\s+"?\d-([1-9])', toc, re.I):
            depth = int(match[1])
        elif match := re.search(r'\\t\s+"([^"]+)"', toc, re.I):
            values = re.findall(r"[,;]\s*([1-9])(?=[,;]|$)", match[1])
            depth = max(map(int, values), default=depth)
    if depth:
        options["depth"] = depth
    if options["enabled"] and title:
        options["title"] = title
    return options, roles


def _cover(doc, records):
    """Report structural evidence only. Names from an old title are not defaults."""
    prefix = []
    boundary = None
    for record in records:
        if record["kind"] == "toc" or record.get("level"):
            boundary = "contents" if record["kind"] == "toc" else "heading"
            break
        prefix.append(record)
    if not boundary:
        prefix = []
    return {
        "detected": bool(prefix),
        "boundary": boundary if prefix else None,
        "separate_section": bool(prefix and len(doc.sections) > 1),
        "tables": sum(r["kind"] == "table" for r in prefix),
        "paragraphs": sum(r["kind"] == "p" for r in prefix),
        "images": sum(r["kind"] == "figure" for r in prefix),
        "markers": [marker for r in prefix for marker in r.get(
            "markers", [m.group() for m in _MARKER.finditer(r["text"])])],
    }


def inspect_document(path: Path) -> dict:
    doc = read_cover(path)
    body = doc.element.body
    used = Counter(body.xpath(".//w:pStyle/@w:val | .//w:rStyle/@w:val | .//w:tblStyle/@w:val"))
    normal = doc.styles.default(WD_STYLE_TYPE.PARAGRAPH)
    if normal is not None:
        used[normal.style_id] += len(body.xpath(".//w:p[not(w:pPr/w:pStyle)]"))
    styles = [dict(style, uses=used[style["id"]]) for style in _describe(doc.styles.element)
              if used[style["id"]]]
    records = list(_records(doc, styles))
    toc, roles = _contents(doc, records)
    info = _body([r for r in records if r["kind"] != "toc"])
    info["roles"].update(roles)
    return dict(styles=styles, sections=_sections(doc), toc=toc, cover=_cover(doc, records), **info)


def _formatting(info):
    styles = {s["name"]: s["properties"] for s in info["styles"]}
    roles = {role: styles.get(name, {}) | info["direct"].get(role, {})
             for role, name in info["roles"].items()}
    numbering = {}
    for heading in info["headings"]:
        if heading["numbering"]:
            level = str(heading["level"])
            numbering.setdefault(level, heading["numbering"])
    return {"roles": roles, "numbering": numbering, "captions": info["captions"],
            "toc": info["toc"], "sections": dict(enumerate(info["sections"], 1))}


def _differences(before, after, path=""):
    if isinstance(before, dict) and isinstance(after, dict):
        for key in sorted(set(before) | set(after)):
            label = f"{path}.{key}" if path else str(key)
            yield from _differences(before.get(key), after.get(key), label)
    elif before != after:
        yield {"path": path, "before": before, "after": after}


def compare(before: Path, after: Path) -> dict:
    """Compare observed formatting by semantic role, ignoring body content and local IDs."""
    left, right = inspect_document(before), inspect_document(after)
    differences = list(_differences(_formatting(left), _formatting(right)))
    return {"equal": not differences, "differences": differences,
            "ambiguities": left["ambiguities"] + right["ambiguities"]}
