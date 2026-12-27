"""Render the body of a report using the paragraph and list styles in the template."""

import re
from collections import Counter
from contextlib import contextmanager
from dataclasses import dataclass
from math import sqrt
from pathlib import Path

from docx.document import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Emu, Pt, Twips

from .style_options import HEADING_ROLES, role_style
from .captions import caption_formats
from .charts import insert_chart
from .layout import add_section


REFERENCE = re.compile(r"\{\{([a-zA-Z][a-zA-Z0-9_-]*)\}\}")
UNNUMBERED = {"conclusion", "bibliography", "appendix"}
_HEADINGS = {f"h{n}": n - 1 for n in range(1, 10)} | dict.fromkeys(UNNUMBERED, 0)
HEADING_STYLES = ("Заголовок 1", "Заголовок 2", "Заголовок 3+") + tuple(
    f"Уровень {n}" for n in range(4, 10)
)
_SEQUENCES = {"figure": "Figure", "table": "Table", "equation": "Formula", "source": "Source"}


def _w(tag, **attrs):
    return OxmlElement("w:" + tag, {qn("w:" + key): str(value) for key, value in attrs.items()})


@dataclass(frozen=True)
class _Target:
    name: str
    bookmark_id: int
    number: int
    caption: dict | None = None
    chapter: int = 0
    anchor: str = ""

    @contextmanager
    def bookmark(self, p):
        p._p.append(_w("bookmarkStart", id=self.bookmark_id, name=self.name))
        yield
        p._p.append(_w("bookmarkEnd", id=self.bookmark_id))

    def sequence(self, p, kind):
        with self.bookmark(p):
            restart = ""
            if self.chapter:
                _field(p, f"REF {self.anchor} \\n \\t", self.chapter)
                p.add_run(".")
                if self.number == 1:
                    restart = " \\r 1"
            _field(p, f"SEQ {_SEQUENCES[kind]}{restart} \\* ARABIC", self.number)

    def reference(self, p):
        value = f"{self.chapter}.{self.number}" if self.chapter else self.number
        _field(p, f"REF {self.name} \\h", value)


def _field(p, instruction, number):
    p.add_run()._r.append(_w("fldChar", fldCharType="begin"))
    code = _w("instrText")
    code.set(qn("xml:space"), "preserve")
    code.text = f" {instruction} "
    p.add_run()._r.append(code)
    p.add_run()._r.append(_w("fldChar", fldCharType="separate"))
    p.add_run(str(number))
    p.add_run()._r.append(_w("fldChar", fldCharType="end"))


def _extend_heading(doc, level):
    """Extend the template's three-level list only for documents that need it."""
    styles = doc.styles
    name = HEADING_STYLES[level]
    if name not in styles:
        style = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = styles[HEADING_STYLES[2]]
    root = doc.part.numbering_part.element
    num_id = styles[HEADING_STYLES[0]].element.pPr.numPr.numId.val
    abstract_id = root.num_having_numId(num_id).abstractNumId.val
    definition, = root.xpath(f'w:abstractNum[@w:abstractNumId="{abstract_id}"]')
    if any(n.get(qn("w:ilvl")) == str(level) for n in definition.findall(qn("w:lvl"))):
        return
    item = _w("lvl", ilvl=level)
    pattern = "".join(f"%{i}." for i in range(1, level + 2))
    for tag, value in (("start", 1), ("numFmt", "decimal"), ("suff", "space"),
                       ("lvlText", pattern), ("lvlJc", "left")):
        item.append(_w(tag, val=value))
    definition.append(item)


def _heading(doc, block, target, flow=None):
    kind = block["type"]
    level = _HEADINGS[kind]
    if flow == "section":
        add_section(doc, {})
    if level >= 3:
        _extend_heading(doc, level)
    p = doc.add_paragraph(style=HEADING_STYLES[level])
    if flow:
        p.paragraph_format.page_break_before = flow == "page"
    p.paragraph_format.keep_together = True
    # The supplied "Заголовок 3+" style defaults to list level 9 and has no outline level.
    props = p._p.get_or_add_pPr()
    numbering = props.get_or_add_numPr()
    numbering.get_or_add_ilvl().val = level
    if kind in UNNUMBERED:
        numbering.get_or_add_numId().val = 0
        p.paragraph_format.left_indent = Twips(708)
    else:
        numbering.get_or_add_numId().val = doc.styles["Заголовок 1"].element.pPr.numPr.numId.val
    props.append(_w("outlineLvl", val=level))
    with target.bookmark(p):
        p.add_run(block["text"])


def _paragraph(doc, text, by_id, role="p"):
    if role in HEADING_ROLES:
        raise ValueError(f"Для заголовка используйте блок {role} вместо p.style: {role}")
    if role in {"toc_title", "toc1", "toc2", "toc3"}:
        raise ValueError(f"Роль {role} зарезервирована для содержания. "
                         "Для p.style выберите p или свою роль из styles.overrides")
    name = role_style(role)
    if role == "table" or name not in doc.styles:
        raise ValueError(f"Неизвестная роль абзаца {role!r}. Объявите её в styles.overrides")
    p = doc.add_paragraph(style=name)
    pos = 0
    for match in REFERENCE.finditer(text):
        if match.start() > pos:
            p.add_run(text[pos:match.start()])
        by_id[match[1]].reference(p)
        pos = match.end()
    if pos < len(text):
        p.add_run(text[pos:])
    return p


def _code(doc, block):
    p = doc.add_paragraph(style="3_обычный")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Pt(0)
    if block.get("language"):
        p.add_run(block["language"] + "\n").bold = True
    run = p.add_run(block["text"])
    run.font.name = "Courier New"
    run.font.size = Pt(10)


def _list(doc, block):
    root = doc.part.numbering_part.element
    ident = max(map(int, root.xpath("./w:abstractNum/@w:abstractNumId")), default=-1) + 1
    definition = _w("abstractNum", abstractNumId=ident)
    definition.append(_w("multiLevelType", val="singleLevel"))
    level = _w("lvl", ilvl=0)
    level.append(_w("start", val=block["start"]))
    level.append(_w("numFmt", val="decimal" if block["ordered"] else "bullet"))
    level.append(_w("lvlText", val="%1." if block["ordered"] else "•"))
    level.append(_w("lvlJc", val="left"))
    definition.append(level)
    # Each block owns its sequence, including the first number.
    num = root.add_num(ident)
    root.xpath("./w:num")[0].addprevious(definition)
    for item in block["items"]:
        p = doc.add_paragraph(item, style="3_обычный")
        p.paragraph_format.left_indent = Cm(1.25)
        p.paragraph_format.first_line_indent = Cm(-0.65)
        numbering = p._p.get_or_add_pPr().get_or_add_numPr()
        numbering.get_or_add_ilvl().val = 0
        numbering.get_or_add_numId().val = num.numId


def _mention(doc, kind, target):
    before, _, after = target.caption["reference"].partition("{number}")
    p = doc.add_paragraph(before, style="3_обычный")
    p.paragraph_format.keep_with_next = True
    target.reference(p)
    if after:
        p.add_run(after)


def _caption(doc, block, target):
    table = block["type"] == "table"
    p = doc.add_paragraph(style="Надпись таблицы" if table else "Иллюстрации")
    p.paragraph_format.keep_together = True
    p.paragraph_format.keep_with_next = target.caption["position"] == "above"
    before, _, after = target.caption["format"].partition("{number}")
    if before:
        p.add_run(before.replace("{caption}", block["caption"]))
    target.sequence(p, block["type"])
    if after:
        p.add_run(after.replace("{caption}", block["caption"]))


def _text_width(section):
    return section.page_width - section.left_margin - section.right_margin


def _insert_images(p, block, section, base):
    if "chart" in block:
        width = _text_width(section)
        height = section.page_height - section.top_margin - section.bottom_margin - Cm(4)
        insert_chart(p, block, width, min(round(width * 0.56), height))
        return
    images = block.get("images") or [block["path"]]
    slot = _text_width(section) / len(images)
    if len(images) > 1:
        p.paragraph_format.first_line_indent = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        slot *= 0.96  # Allow for rounding and the paragraph mark.
    height = section.page_height - section.top_margin - section.bottom_margin - Cm(4)
    for path in images:
        picture = p.add_run().add_picture(str(base / path))
        picture._inline.docPr.set("descr", block["caption"])
        width = Cm(block["width_cm"]) if "width_cm" in block else picture.width
        scale = min(width / picture.width, slot / picture.width, height / picture.height)
        picture.width = Emu(round(picture.width * scale))
        picture.height = Emu(round(picture.height * scale))


def _figure(doc, block, base, target):
    above = target.caption["position"] == "above"
    if above:
        _caption(doc, block, target)
    p = doc.add_paragraph(style="6_рисунок")
    p.paragraph_format.keep_together = True
    p.paragraph_format.keep_with_next = not above
    _insert_images(p, block, doc.sections[-1], base)
    if not above:
        _caption(doc, block, target)


def _grid(doc, weights, style=None):
    table = doc.add_table(rows=0, cols=len(weights), style=style)
    table.autofit = False
    width = table._tbl.tblPr.find(qn("w:tblW"))
    width.set(qn("w:type"), "pct")
    width.set(qn("w:w"), "5000")
    available = Emu(_text_width(doc.sections[-1])).twips
    total = sum(weights)
    widths = [round(available * weight / total) for weight in weights]
    widths[-1] += available - sum(widths)
    for col, value in zip(table.columns, widths):
        col.width = Twips(value)
    return table


def _table(doc, block, target):
    above = target.caption["position"] == "above"
    if above:
        _caption(doc, block, target)
    data = [block["headers"], *block["rows"]]
    # Give longer entries more space without letting a single outlier squeeze other columns.
    weights = block.get("widths") or [sqrt(max(5, min(60, max(map(len, col))))) for col in zip(*data)]
    table = _grid(doc, weights, style="Table Grid2")
    for i, values in enumerate(data):
        row = table.add_row()
        props = row._tr.get_or_add_trPr()
        props.append(_w("cantSplit"))
        if i == 0 and block.get("repeat_header", True):
            props.append(_w("tblHeader"))
        for cell, text in zip(row.cells, values):
            p = cell.paragraphs[0]
            p.style = "Содержание таблицы"
            p.paragraph_format.keep_with_next = i == 0 or (not above and i == len(data) - 1)
            if text or not block.get("merges"):
                p.add_run(text)
    for top, left, bottom, right in block.get("merges", []):
        table.cell(top - 1, left - 1).merge(table.cell(bottom - 1, right - 1))
    if not above:
        _caption(doc, block, target)


def _latex_equation(latex):
    from latex2mathml.converter import convert as to_mathml
    from mathml2omml import convert as to_omml

    try:
        markup = to_omml(to_mathml(latex))
        # mathml2omml emits a fragment whose prefixes are declared by Word.
        equation = parse_xml(f'<root {nsdecls("m", "w")}>{markup}</root>')[0]
    except Exception as exc:
        # The converters raise independent Exception subclasses for syntax errors.
        raise ValueError(f"Не удалось преобразовать LaTeX «{latex[:60]}» ({type(exc).__name__})") from exc
    for token in equation.itertext(qn("m:t")):
        if re.fullmatch(r"\\[a-zA-Z]+", token):
            raise ValueError(f"Неизвестная команда LaTeX {token}")
    # LibreOffice consumes the radicand as the index when the converter
    # omits m:deg. Word emits an empty index and explicitly hides it.
    for radical in equation.iter(qn("m:rad")):
        if radical.find(qn("m:deg")) is None:
            props = OxmlElement("m:radPr")
            props.append(OxmlElement("m:degHide", {qn("m:val"): "1"}))
            radical.insert(0, props)
            radical.insert(1, OxmlElement("m:deg"))
    return equation


def _linear_equation(text):
    equation = OxmlElement("m:oMath")
    run = OxmlElement("m:r")
    props = OxmlElement("m:rPr")
    props.append(OxmlElement("m:sty", {qn("m:val"): "p"}))
    run.append(props)
    font = _w("rPr")
    font.append(_w("rFonts", ascii="Cambria Math", hAnsi="Cambria Math"))
    run.append(font)
    content = OxmlElement("m:t", {qn("xml:space"): "preserve"})
    content.text = text
    run.append(content)
    equation.append(run)
    return equation


def _equation(doc, block, target, previous):
    if previous == "table":
        # Word can merge adjacent tables, carrying grid lines over to the equation.
        spacer = doc.add_paragraph().paragraph_format
        spacer.line_spacing = Pt(1)
        spacer.space_before = spacer.space_after = Pt(0)
        spacer.keep_with_next = True
    table = doc.tables[-1] if previous == "equation" else _grid(doc, (588, 3824, 588))
    row = table.add_row()
    row._tr.get_or_add_trPr().append(_w("cantSplit"))
    for cell in row.cells:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.style = "3_обычный"
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.keep_together = True

    middle = row.cells[1].paragraphs[0]
    middle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    math = OxmlElement("m:oMathPara")
    math.append(_latex_equation(block["latex"]) if "latex" in block else _linear_equation(block["text"]))
    middle._p.append(math)

    number = row.cells[2].paragraphs[0]
    number.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    number.add_run("(")
    target.sequence(number, "equation")
    number.add_run(")")


def render_blocks(doc: Document, blocks: list[dict], base: Path, *,
                  breaks=None, after_toc=False, captions=None) -> None:
    """Append validated report blocks to a document with the cover and TOC already in place."""
    last_id = max(map(int, doc.element.xpath(".//w:bookmarkStart/@w:id")), default=0)
    counts = Counter()
    rules = caption_formats({} if captions is None else captions)
    chapter = 0
    anchor = ""
    chapter_counts = Counter()
    targets = {}
    by_id = {}
    mentioned = set()
    # Resolve forward references and cache all numbers before writing any paragraphs.
    for i, block in enumerate(blocks):
        kind = block["type"]
        if kind == "p":
            mentioned.update(REFERENCE.findall(block["text"]))
            continue
        group = "h" if kind in _HEADINGS else kind
        counts[group] += 1
        name = f"mg{group}{counts[group]}"
        if kind == "h1":
            chapter += 1
            chapter_counts.clear()
            anchor = name
        rule = rules.get(kind)
        if rule and rule["numbering"] == "chapter":
            if not chapter:
                raise ValueError("Для нумерации по разделам начните с h1")
            chapter_counts[group] += 1
            targets[i] = _Target(name, last_id + i + 1, chapter_counts[group], rule, chapter, anchor)
        else:
            targets[i] = _Target(name, last_id + i + 1, counts[group], rule)
        if "id" in block:
            by_id[block["id"]] = targets[i]

    for i, block in enumerate(blocks):
        kind = block["type"]
        if kind in _HEADINGS:
            flow = (breaks or {}).get(kind)
            if i == 0:
                # The TOC always has its own page, regardless of later chapter breaks.
                if after_toc and flow != "section":
                    if flow == "none" or not doc.styles["Заголовок 1"].paragraph_format.page_break_before:
                        flow = "page"
                elif not after_toc and flow == "section":
                    flow = "none"
            elif blocks[i - 1]["type"] == "section":
                # The explicit section already starts a new page with its own dimensions.
                flow = "none"
            _heading(doc, block, targets[i], flow)
        elif kind == "list":
            _list(doc, block)
        elif kind == "code":
            _code(doc, block)
        elif kind == "page_break":
            doc.add_page_break()
        elif kind == "section":
            add_section(doc, block)
        elif kind == "source":
            p = doc.add_paragraph(style="3_обычный")
            targets[i].sequence(p, "source")
            p.add_run(". " + block["text"])
        elif kind == "p":
            p = _paragraph(doc, block["text"], by_id, block.get("style", "p"))
            if i + 1 < len(blocks) and blocks[i + 1]["type"] == "equation":
                p.paragraph_format.keep_with_next = True
        elif kind == "equation":
            previous = blocks[i - 1]["type"] if i else None
            _equation(doc, block, targets[i], previous)
        elif kind in ("figure", "table"):
            if block.get("mention", True) and block.get("id") not in mentioned:
                _mention(doc, kind, targets[i])
            if kind == "figure":
                _figure(doc, block, base, targets[i])
            else:
                _table(doc, block, targets[i])
