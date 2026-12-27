"""Create a Word TOC with an immediate, navigable cached view."""
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml.ns import qn
from docx.shared import Twips

from .blocks import _HEADINGS, _w
from .layout import check_keys


class Entries(list):
    """Keep the original PDF outline indexes when TOC depth hides subheadings."""

    def __init__(self, title, blocks, depth):
        super().__init__()
        self.title = title
        self.total = len(blocks)
        self.indexes = [i for i, block in enumerate(blocks) if _HEADINGS[block["type"]] < depth]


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


def contents(doc, blocks, options=None):
    options = {} if options is None else options
    check_keys(options, {"enabled", "title", "depth"}, "toc")
    enabled = options.get("enabled", True)
    if type(enabled) is not bool:
        raise ValueError("Для toc.enabled задайте true или false")
    text = options.get("title", "Содержание")
    if not isinstance(text, str) or not text.strip():
        raise ValueError("Задайте непустое название toc.title")
    depth = options.get("depth", 9)
    if type(depth) is not int or not 1 <= depth <= 9:
        raise ValueError("Задайте целую глубину toc.depth от 1 до 9")
    items = [b for b in blocks if b["type"] in _HEADINGS]
    entries = Entries(text.strip(), items, depth)
    if not enabled:
        return entries
    title = doc.add_paragraph(entries.title, style="Заголовок не в содержании")
    title._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 0
    title.paragraph_format.left_indent = Twips(708)
    section = doc.sections[-1]
    width = section.page_width.twips - section.left_margin.twips - section.right_margin.twips
    counts = [0] * depth
    levels = min(depth, max([3] + [_HEADINGS[b["type"]] + 1 for b in items]))
    names = ["Заголовок 1", "Заголовок 2", "Заголовок 3+"] + [f"Уровень {i}" for i in range(4, 10)]
    style_map = ",".join(f"{name},{i}" for i, name in enumerate(names[:levels], 1))
    for index in entries.indexes:
        block = items[index]
        level = _HEADINGS[block["type"]]
        label = block["text"]
        prefix = ""
        if block["type"] not in ("conclusion", "appendix", "bibliography"):
            counts[level] += 1
            counts[level+1:] = [0] * (depth - level - 1)
            prefix = ".".join(map(str, counts[:level+1])) + ". "
        line = doc.add_paragraph(style=f"toc {min(level+1, 3)}")
        line.paragraph_format.tab_stops.add_tab_stop(
            Twips(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS
        )
        if not entries:
            _begin(line._p, rf'TOC \h \z \t "{style_map}"')
        anchor = f"mgh{index + 1}"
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
        if index == entries.indexes[-1]:
            _mark(line._p, "end")
    return entries
