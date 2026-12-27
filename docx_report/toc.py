"""Create a Word TOC with an immediate, navigable cached view."""
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml.ns import qn
from docx.shared import Twips

from .blocks import _HEADINGS, _w


def _mark(parent, kind):
    run = _w("r")
    run.append(_w("fldChar", fldCharType=kind))
    parent.append(run)


def _begin(parent, instruction):
    _mark(parent, "begin")
    code = _w("instrText")
    code.set(qn("xml:space"), "preserve")
    code.text = " " + instruction + " "
    run = _w("r")
    run.append(code)
    parent.append(run)
    _mark(parent, "separate")


def _text(parent, value):
    element = _w("t")
    element.text = value
    run = _w("r")
    run.append(element)
    parent.append(run)
    return element


def contents(doc, blocks):
    title = doc.add_paragraph("Содержание", style="Заголовок не в содержании")
    title._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 0
    title.paragraph_format.left_indent = Twips(708)
    section = doc.sections[-1]
    width = section.page_width.twips - section.left_margin.twips - section.right_margin.twips
    counts = [0, 0, 0]
    entries = []
    items = [b for b in blocks if b["type"] in _HEADINGS]
    for i, block in enumerate(items, 1):
        level = _HEADINGS[block["type"]]
        counts[level] += 1
        counts[level+1:] = [0] * (2-level)
        label = block["text"]
        prefix = "" if block["type"] == "conclusion" else ".".join(map(str, counts[:level+1])) + ". "
        line = doc.add_paragraph(style=f"toc {level+1}")
        line.paragraph_format.tab_stops.add_tab_stop(
            Twips(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS
        )
        if i == 1:
            _begin(line._p, r'TOC \h \z \t "Заголовок 1,1,Заголовок 2,2,Заголовок 3+,3"')
        anchor = f"mgh{i}"
        link = _w("hyperlink", anchor=anchor)
        line._p.append(link)
        _text(link, prefix + label)
        tab = _w("r")
        tab.append(_w("tab"))
        link.append(tab)
        _begin(link, f"PAGEREF {anchor} \\h")
        page = _text(link, "–")
        entries.append((label, page))
        _mark(link, "end")
        if i == len(items):
            _mark(line._p, "end")
    return entries
