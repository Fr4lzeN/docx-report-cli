"""Page settings for the body of the report. Leave the cover section unchanged."""
from docx.enum.section import WD_ORIENT
from docx.shared import Cm


_PAPER_CM = {"A3": (29.7, 42), "A4": (21, 29.7), "A5": (14.8, 21),
             "Letter": (21.59, 27.94)}
_ORIENTATION = {"portrait": WD_ORIENT.PORTRAIT, "landscape": WD_ORIENT.LANDSCAPE}
_OPTIONS = {"paper", "orientation"}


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


def apply_layout(doc, options):
    check_keys(options, _OPTIONS, "layout")
    apply_dimensions(doc.sections[-1], options)
