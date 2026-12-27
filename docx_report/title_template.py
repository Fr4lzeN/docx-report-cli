"""Use the original title package so images, tables and header relationships survive."""
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED

from docx import Document
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.parts.numbering import NumberingPart
from lxml.etree import XMLSyntaxError

_NATIVE = Path(__file__).with_name("assets") / "cover.docx"
_DOTX_TYPE = b"application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"


def read_cover(path: Path):
    if path.suffix.lower() not in (".docx", ".dotx"):
        raise ValueError("Шаблон титула должен иметь расширение DOCX или DOTX")
    try:
        # python-docx accepts a document part only. Normalize the MIME type in memory.
        buf = BytesIO()
        with ZipFile(path) as src, ZipFile(buf, "w", ZIP_DEFLATED) as dst:
            types = src.read("[Content_Types].xml")
            if b"macroenabled" in types.lower() or any(
                n.lower().endswith("vbaproject.bin") for n in src.namelist()
            ):
                raise ValueError("В титульном листе обнаружены макросы")
            dst.writestr("[Content_Types].xml", types.replace(_DOTX_TYPE, CT.WML_DOCUMENT_MAIN.encode()))
            for name in src.namelist():
                if name != "[Content_Types].xml":
                    dst.writestr(name, src.read(name))
        doc = Document(buf)
    except (BadZipFile, KeyError, XMLSyntaxError) as exc:
        raise ValueError(f"Не удалось прочитать шаблон титула {path}") from exc
    for part in doc.part.package.parts:
        for rel in part.rels.values():
            if rel.is_external and rel.reltype != RT.HYPERLINK:
                raise ValueError("Внешние ресурсы в шаблоне титула не поддерживаются")
    return doc


def _numbering(doc, native):
    try:
        part = doc.part.part_related_by(RT.NUMBERING)
    except KeyError:
        # NumberingPart.new() is unimplemented in python-docx 1.2.
        package = doc.part.package
        part = NumberingPart(package.next_partname("/word/numbering%d.xml"),
                             CT.WML_NUMBERING, OxmlElement("w:numbering"), package)
        doc.part.relate_to(part, RT.NUMBERING)
    root = part.element
    src = native.part.numbering_part.element
    heading = native.styles["Заголовок 1"].element.pPr.numPr.numId.val
    ident = src.num_having_numId(heading).abstractNumId.val
    definition = deepcopy(src.xpath(f'./w:abstractNum[@w:abstractNumId="{ident}"]')[0])
    new_id = max(map(int, root.xpath("./w:abstractNum/@w:abstractNumId")), default=-1) + 1
    definition.set(qn("w:abstractNumId"), str(new_id))
    num = root.add_num(new_id)
    root.xpath("./w:num")[0].addprevious(definition)
    return str(num.numId)


def _import_roles(doc, native, names):
    # Rename only colliding display names. All title references retain their IDs.
    taken = {s.name_val for s in doc.styles.element.style_lst}
    ids = {s.styleId for s in doc.styles.element.style_lst}
    for style in doc.styles.element.style_lst:
        if style.name_val in names:
            name = "Титул — " + style.name_val
            while name in taken:
                name += "_"
            taken.add(name)
            style.name_val = name
    # The report's Normal must not overwrite the title's font and paragraph settings.
    styles = [deepcopy(s) for s in native.styles.element.style_lst
              if s.name_val in names or s.styleId in ("Normal", "TableGrid", "TableNormal")]
    remap = {}
    for style in styles:
        new_id = "Report" + style.styleId
        while new_id in ids:
            new_id += "_"
        ids.add(new_id)
        remap[style.styleId] = new_id
    num_id = _numbering(doc, native)
    for style in styles:
        style.styleId = remap[style.styleId]
        if style.name_val not in names:
            name = "Report " + style.name_val
            while name in taken:
                name += "_"
            taken.add(name)
            style.name_val = name
            style.attrib.pop(qn("w:default"), None)
        for ref in style.xpath("./w:basedOn"):
            ref.set(qn("w:val"), remap[ref.get(qn("w:val"))])
        for node in style.xpath('.//w:numId[@w:val!="0"]'):
            node.set(qn("w:val"), num_id)
        doc.styles.element.append(style)


def _append_section(doc, native):
    section = doc.add_section()
    body = doc.element.body
    # Reuse the final title paragraph rather than spending another line on a break.
    if len(body) >= 3 and body[-3].tag == qn("w:p"):
        body[-3].set_sectPr(body[-2].pPr.sectPr)
        body.remove(body[-2])
    section._sectPr.clear()
    source = native.sections[-1]
    for node in source._sectPr:
        if node.tag not in (qn("w:headerReference"), qn("w:footerReference")):
            section._sectPr.append(deepcopy(node))
    # Do not let Word inherit the title's letterhead or signature on body pages.
    for header in (section.header, section.first_page_header, section.first_page_footer,
                   section.footer):
        header.is_linked_to_previous = False
    footer = section.footer._element
    footer[:] = [deepcopy(node) for node in source.footer._element]
    if doc.settings.odd_and_even_pages_header_footer:
        section.even_page_header.is_linked_to_previous = False
        section.even_page_footer.is_linked_to_previous = False
        section.even_page_footer._element[:] = [deepcopy(node) for node in footer]


def _contains_report(doc):
    # Native blanks and completed reports have the same sections and styles.
    # Every rendered report bookmarks its first heading, even when the TOC is off.
    body = doc.element.body
    if body.xpath('.//w:bookmarkStart[@w:name="mgh1"]'):
        return True
    codes = body.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr")
    return any(code.upper().split()[:1] == ["TOC"] for code in codes)


def open_cover(path: Path):
    """Open a native template or extend a single-section DOCX/DOTX title sheet."""
    from .covers import _REPORT_STYLES

    doc = read_cover(path)
    if _contains_report(doc):
        raise ValueError("В качестве титула выбран готовый отчёт. Укажите отдельный титульный лист")
    if len(doc.sections) == 2:
        if not set(_REPORT_STYLES).issubset({s.name_val for s in doc.styles.element.style_lst}):
            raise ValueError("Для обычного титульного листа нужен один раздел")
    elif len(doc.sections) == 1:
        native = Document(_NATIVE)
        _import_roles(doc, native, _REPORT_STYLES)
        _append_section(doc, native)
    else:
        raise ValueError("Нужен один раздел титула или готовый двухраздельный шаблон")
    return doc
