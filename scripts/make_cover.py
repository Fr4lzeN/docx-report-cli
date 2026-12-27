"""Generate the portable DOCX from python-docx's blank document."""
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

DESTINATION = Path(__file__).resolve().parents[1] / "docx_report/assets/cover.docx"


def w(name, **attributes):
    return OxmlElement("w:" + name, {qn("w:" + k): str(v) for k, v in attributes.items()})


def heading_numbering(doc):
    root = doc.part.numbering_part.element
    abstract_id = max(map(int, root.xpath("./w:abstractNum/@w:abstractNumId"))) + 1
    definition = w("abstractNum", abstractNumId=abstract_id)
    definition.append(w("multiLevelType", val="multilevel"))
    for level in range(3):
        item = w("lvl", ilvl=level)
        item.append(w("start", val=1))
        item.append(w("numFmt", val="decimal"))
        item.append(w("suff", val="space"))
        item.append(w("lvlText", val="".join(f"%{i}." for i in range(1, level + 2))))
        item.append(w("lvlJc", val="left"))
        definition.append(item)
    root.xpath("./w:num")[0].addprevious(definition)
    return root.add_num(abstract_id).numId


def report_styles(doc):
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(14)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(0)
    normal.element.get_or_add_rPr().append(w("lang", val="ru-RU"))

    def paragraph(name, base=normal):
        style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = base
        return style

    body = paragraph("Основной текст")
    body.paragraph_format.line_spacing = 1.5
    body.paragraph_format.alignment = Align.JUSTIFY
    paragraph("3_обычный", body).paragraph_format.first_line_indent = Cm(1.25)
    paragraph("6_рисунок").paragraph_format.alignment = Align.CENTER
    caption = paragraph("Иллюстрации")
    caption.paragraph_format.alignment = Align.CENTER
    caption.paragraph_format.space_after = Pt(8)
    caption.paragraph_format.space_before = Pt(4)
    table_label = paragraph("Надпись таблицы")
    table_label.paragraph_format.space_before = Pt(8)
    table_label.paragraph_format.space_after = Pt(4)
    cells = paragraph("Содержание таблицы")
    cells.font.size = Pt(12)
    cells.paragraph_format.space_after = cells.paragraph_format.space_before = Pt(3)
    table = doc.styles.add_style("Table Grid2", WD_STYLE_TYPE.TABLE)
    table.base_style = doc.styles["Table Grid"]

    num_id = heading_numbering(doc)
    for level, name in enumerate(["Заголовок 1", "Заголовок 2", "Заголовок 3+"]):
        heading = paragraph(name)
        heading.font.bold = True
        heading.font.size = Pt([16, 14, 14][level])
        heading.font.all_caps = level == 0
        heading.paragraph_format.keep_with_next = True
        heading.paragraph_format.page_break_before = level == 0
        heading.paragraph_format.left_indent = Cm(1.25)
        heading.paragraph_format.space_before = Pt(12 if level else 0)
        heading.paragraph_format.space_after = Pt(8)
        props = heading.element.get_or_add_pPr()
        number = props.get_or_add_numPr()
        number.get_or_add_ilvl().val = level
        number.get_or_add_numId().val = num_id
        props.append(w("outlineLvl", val=level))

        row = paragraph(f"toc {level + 1}")
        row.paragraph_format.left_indent = Cm(0.65 * level)
        row.paragraph_format.line_spacing = 1.5
        row.element.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 0

    title = paragraph("Заголовок не в содержании", doc.styles["Заголовок 1"])
    title.paragraph_format.page_break_before = False
    title.element.get_or_add_pPr().append(w("outlineLvl", val=9))


def cover(doc):
    def line(text, *, before=0, size=14, bold=False, signature=False):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(before)
        if signature:
            p.paragraph_format.left_indent = Cm(7.5)
            p.alignment = Align.LEFT
        else:
            p.alignment = Align.CENTER
        if text:
            run = p.add_run(text)
            run.bold = bold
            run.font.size = Pt(size)
        return p

    line("{institution}", size=16, bold=True)
    line("{department}", before=6)
    line("Дисциплина", before=84)
    line("«{discipline}»", before=4)
    line("«Практическая работа № {number}»", before=48, size=16, bold=True)
    # The title occupies its own run so the renderer can compensate for wrapping.
    title = line("«", before=6)
    title.add_run("{title}")
    title.add_run("»")
    line("")
    line("")
    line("Работу выполнил", before=20, bold=True, signature=True)
    line("Студент группы {group}", signature=True)
    line("{student}", signature=True)
    line("________________  подпись", before=32, size=12, signature=True)
    line("{reviewer_label}", before=18, bold=True, signature=True)
    line("{teacher}", signature=True)
    line("________________  подпись", before=32, size=12, signature=True)


def build():
    doc = Document()
    for owner in (doc.part, doc.part.package):
        for key, rel in list(owner.rels.items()):
            if rel.reltype.endswith(("/customXml", "/thumbnail")):
                del owner.rels[key]

    doc.core_properties.author = ""
    doc.core_properties.last_modified_by = ""
    doc.core_properties.comments = ""
    doc.core_properties.revision = 1
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = section.bottom_margin = Cm(2)
    section.left_margin = Cm(3)
    section.right_margin = Cm(1.5)
    report_styles(doc)
    cover(doc)

    body = doc.add_section()
    # Keep the section break on the city line, never alone on a second page.
    city = doc.paragraphs[-1]
    city.alignment = Align.CENTER
    city.paragraph_format.space_before = Pt(72)
    city.add_run("{city} {year}")
    body.left_margin = Cm(2.4)
    body.different_first_page_header_footer = True
    body.footer.is_linked_to_previous = False
    page = body.footer.paragraphs[0]
    page.alignment = Align.CENTER
    page.add_run()._r.append(w("fldChar", fldCharType="begin"))
    code = w("instrText")
    code.text = "PAGE"
    page.add_run()._r.append(code)
    page.add_run()._r.append(w("fldChar", fldCharType="end"))
    return doc


def main():
    raw = BytesIO()
    build().save(raw)
    # Keep generated archives reproducible across repeated runs.
    with ZipFile(raw) as source, ZipFile(DESTINATION, "w") as archive:
        for name in sorted(source.namelist()):
            archive.writestr(ZipInfo(name), source.read(name), compress_type=ZIP_DEFLATED)


if __name__ == "__main__":
    main()
