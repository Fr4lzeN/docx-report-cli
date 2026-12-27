"""Create independent, synthetic inputs in a NEW directory for a manual agent eval."""
import argparse
from io import BytesIO
from pathlib import Path
from shutil import copyfile
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt, RGBColor

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


def create(folder):
    folder.mkdir(parents=True, exist_ok=False)
    copyfile(EXAMPLES / "scope.png", folder / "signal.png")
    styles = Document()
    for name, size, color in [("Название раздела", 17, "234A76"), ("Текст работы", 13, "1B2432")]:
        style = styles.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = styles.styles["Normal"]
        style.font.name = "Times New Roman"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
    buf = BytesIO()
    styles.save(buf)
    with ZipFile(buf) as src, ZipFile(folder / "Образец.dotx", "w", ZIP_DEFLATED) as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "[Content_Types].xml":
                data = data.replace(b"wordprocessingml.document.main", b"wordprocessingml.template.main")
            dst.writestr(name, data)

    cover = Document()
    lines = ["{institution}", "{department}", "Работа №[|%s|]", "Предмет [%s]", "{title}",
             "Автор [[ФИО]]", "Проверил Старый Автор", "{city} {year}"]
    for i, line in enumerate(lines):
        p = cover.add_paragraph()
        p.alignment = 1
        p.paragraph_format.space_before = Pt(90 if i in (0, 2, 4) else 12)
        for piece in line.split("|"):
            run = p.add_run(piece)
            run.bold = i == 2
            run.font.size = Pt(18 if i in (0, 2) else 14)
            run.font.name = "Times New Roman"
    cover.save(folder / "Титул.docx")

    original = Document()
    original.add_paragraph("Сохранить без изменений")
    original.save(folder / "bad.docx")
    (folder / "bad.yaml").write_text("""profile: systems
number: 5
title: Измерение скорости
blocks:
  - h1: Измерения
  - "Показания приведены в таблице {{speed}}."
  - table:
      id: speeds
      caption: Скорость
      headers: ["Время, с", "Скорость, м/с"]
      rows: [[0, 0], [1, 2], [2]]
""", encoding="utf-8")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    create(parser.parse_args().directory)
