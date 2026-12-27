"""Page settings for the body of the report. Leave the cover section unchanged."""
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm


_PAPER_CM = {"A3": (29.7, 42), "A4": (21, 29.7), "A5": (14.8, 21),
             "Letter": (21.59, 27.94)}
_ORIENTATION = {"portrait": WD_ORIENT.PORTRAIT, "landscape": WD_ORIENT.LANDSCAPE}
_OPTIONS = {"paper", "orientation", "margins_cm", "header", "footer", "page_numbers", "breaks"}
_ALIGN = {"center": WD_ALIGN_PARAGRAPH.CENTER, "left": WD_ALIGN_PARAGRAPH.LEFT,
          "right": WD_ALIGN_PARAGRAPH.RIGHT}


def check_keys(options, supported, label):
    if not isinstance(options, dict):
        raise ValueError(f"{label} должен содержать словарь")
    if extra := set(options) - supported:
        raise ValueError(f"{label}. Неизвестные параметры {', '.join(sorted(extra))}")


def apply_dimensions(section, options):
    if "paper" in options or "orientation" in options:
        paper = options.get("paper")
        if "paper" in options and (not isinstance(paper, str) or paper not in _PAPER_CM):
            raise ValueError(f"Для paper доступны {', '.join(_PAPER_CM)}")
        default = "landscape" if section.orientation == WD_ORIENT.LANDSCAPE else "portrait"
        orientation = options.get("orientation", default)
        if not isinstance(orientation, str) or orientation not in _ORIENTATION:
            raise ValueError("Для orientation задайте portrait или landscape")
        if paper:
            width, height = map(Cm, _PAPER_CM[paper])
        else:
            width, height = sorted((section.page_width, section.page_height))
        section.orientation = _ORIENTATION[orientation]
        if orientation == "landscape":
            width, height = height, width
        section.page_width = width
        section.page_height = height
    margins = options.get("margins_cm", {})
    check_keys(margins, {"left", "right", "top", "bottom"}, "margins_cm")
    for edge, value in margins.items():
        if type(value) not in (int, float) or not 0 <= value <= 100:
            raise ValueError(f"margins_cm.{edge} должно быть от 0 до 100 см")
        setattr(section, f"{edge}_margin", Cm(value))
    # The figure renderer reserves four centimetres for the caption and intro.
    if section.page_width <= section.left_margin + section.right_margin + Cm(1):
        raise ValueError("Поля margins_cm оставляют меньше 1 см по ширине")
    if section.page_height <= section.top_margin + section.bottom_margin + Cm(4):
        raise ValueError("Поля margins_cm оставляют меньше 4 см по высоте")


def _page_field(p):
    p.add_run()._r.append(OxmlElement("w:fldChar", {qn("w:fldCharType"): "begin"}))
    code = OxmlElement("w:instrText")
    code.text = "PAGE"
    p.add_run()._r.append(code)
    p.add_run()._r.append(OxmlElement("w:fldChar", {qn("w:fldCharType"): "end"}))


def _write_band(band, text, alignment):
    band.is_linked_to_previous = False
    band._element[:] = []
    p = band.add_paragraph()
    p.alignment = alignment
    before, marker, after = text.partition("{page}")
    if before:
        p.add_run(before)
    if marker:
        _page_field(p)
    if after:
        p.add_run(after)


def page_offset(doc):
    """The first body page physically follows the cover. Its displayed number can differ."""
    starts = doc.sections[1]._sectPr.xpath("./w:pgNumType/@w:start")
    return int(starts[0]) - 2 if starts else 0


def _number_pages(section, numbers, parts):
    check_keys(numbers, {"enabled", "start", "position", "align"}, "layout.page_numbers")
    if "start" in numbers:
        start = numbers["start"]
        if type(start) is not int or not 1 <= start <= 32767:
            raise ValueError("layout.page_numbers.start должен быть целым числом от 1 до 32767")
        props = section._sectPr
        node = props.find(qn("w:pgNumType"))
        if node is None:
            node = OxmlElement("w:pgNumType")
            props.insert_element_before(node, "w:cols", "w:titlePg", "w:docGrid")
        node.set(qn("w:start"), str(start))
    marker = next((name for name, text in parts.items() if "{page}" in text), None)
    position = numbers.get("position", marker or "footer")
    if position not in ("header", "footer"):
        raise ValueError("Для page_numbers.position задайте header или footer")
    if type(numbers.get("enabled", True)) is not bool:
        raise ValueError("Для page_numbers.enabled задайте true или false")
    if marker and (position != marker or not numbers.get("enabled", True)):
        raise ValueError("Метка {page} противоречит page_numbers.position или enabled")
    if numbers.get("align", "center") not in tuple(_ALIGN):
        raise ValueError("Для page_numbers.align задайте left, center или right")
    parts.setdefault("footer", "")
    if not marker and numbers.get("enabled", True):
        parts[position] = (parts.get(position, "") + " {page}").lstrip()


def _bands(doc, section, options):
    parts = {key: options[key] for key in ("header", "footer") if key in options}
    if not parts and "page_numbers" not in options:
        return
    for key, text in parts.items():
        if not isinstance(text, str) or any(t in text.replace("{page}", "") for t in "{}"):
            raise ValueError(f"В layout.{key} допустимы текст и метка {{page}}")
    if sum(s.count("{page}") for s in parts.values()) > 1:
        raise ValueError("Для колонтитулов допустима одна метка {page}")
    if "page_numbers" in options:
        _number_pages(section, options["page_numbers"], parts)
    elif "{page}" in parts.get("header", ""):
        parts.setdefault("footer", "")
    section.different_first_page_header_footer = False
    for name, value in parts.items():
        alignment = WD_ALIGN_PARAGRAPH.CENTER
        if "{page}" in value:
            alignment = _ALIGN[options.get("page_numbers", {}).get("align", "center")]
        _write_band(getattr(section, name), value, alignment)
        if doc.settings.odd_and_even_pages_header_footer:
            _write_band(getattr(section, "even_page_" + name), value, alignment)


def add_section(doc, options):
    """Inherit the running header/footer and continue the current page numbers."""
    section = doc.add_section()
    section.different_first_page_header_footer = False
    for node in section._sectPr.xpath("./w:pgNumType"):
        section._sectPr.remove(node)
    apply_dimensions(section, options)
    return section


def apply_layout(doc, options):
    check_keys(options, _OPTIONS, "layout")
    breaks = options.get("breaks", {})
    check_keys(breaks, {"h1", "h2", "h3", "conclusion"}, "layout.breaks")
    for heading, action in breaks.items():
        if action not in ("page", "section", "none"):
            raise ValueError(f"Для layout.breaks.{heading} задайте page, section или none")
    section = doc.sections[-1]
    apply_dimensions(section, options)
    _bands(doc, section, options)
