"""Page settings for the body of the report. Leave the cover section unchanged."""
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm


_PAPER_CM = {"A3": (29.7, 42), "A4": (21, 29.7), "A5": (14.8, 21),
             "Letter": (21.59, 27.94)}
_ORIENTATION = {"portrait": WD_ORIENT.PORTRAIT, "landscape": WD_ORIENT.LANDSCAPE}
_OPTIONS = {"paper", "orientation", "margins_cm", "header", "footer"}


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


def _bands(doc, section, options):
    parts = {key: options[key] for key in ("header", "footer") if key in options}
    if not parts:
        return
    for key, text in parts.items():
        if not isinstance(text, str) or any(t in text.replace("{page}", "") for t in "{}"):
            raise ValueError(f"В layout.{key} допустимы текст и метка {{page}}")
    if sum(s.count("{page}") for s in parts.values()) > 1:
        raise ValueError("Для колонтитулов допустима одна метка {page}")
    if "{page}" in parts.get("header", ""):
        parts.setdefault("footer", "")
    section.different_first_page_header_footer = False
    for name, value in parts.items():
        alignment = WD_ALIGN_PARAGRAPH.CENTER
        _write_band(getattr(section, name), value, alignment)
        if doc.settings.odd_and_even_pages_header_footer:
            _write_band(getattr(section, "even_page_" + name), value, alignment)


def apply_layout(doc, options):
    check_keys(options, _OPTIONS, "layout")
    section = doc.sections[-1]
    apply_dimensions(section, options)
    _bands(doc, section, options)
