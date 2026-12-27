"""Compute real page numbers in an isolated document, then publish the outputs."""
import os
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
from uuid import uuid4

from docx import Document
from pypdf import PdfReader

from .blocks import render_blocks
from .environment import doctor, soffice
from .config import BUILTIN
from .covers import make_document
from .layout import apply_layout, page_offset
from .mapping import apply_map
from .style_options import apply_overrides, declare_roles
from .toc import contents


def compose(spec, base, styles, *, mapping=None, style_mode="merge", overrides=None,
            layout=None, toc=None, captions=None, **kwargs):
    params = spec.copy()
    params.pop("profile_name", None)
    blocks = params.pop("blocks")
    doc = make_document(**params, styles=styles if mapping is None else BUILTIN, **kwargs)
    roles = declare_roles(doc, {} if overrides is None else overrides)
    if mapping is not None:
        apply_map(doc, styles, mapping, mode=style_mode, roles=roles)
    if overrides is not None:
        apply_overrides(doc, overrides, roles)
    if layout is not None:
        apply_layout(doc, layout)
    entries = contents(doc, blocks, toc)
    render_blocks(doc, blocks, base, breaks=(layout or {}).get("breaks", {}),
                  after_toc=bool(entries), captions=captions)
    return doc, entries


def _call(command):
    result = subprocess.run(command, capture_output=True, text=True, timeout=120)
    if result.returncode:
        raise ValueError((result.stderr or result.stdout).strip() or "Ошибка подготовки страниц")


def _word(path, entries):
    script = Path(__file__).with_name("assets") / "word.applescript"
    _call(["/usr/bin/osascript", str(script), str(path), str(path.with_suffix(".pdf")),
           "toc" if entries else "no-toc"])
    if not entries:
        return []
    doc = Document(path)
    pages = [p.text.rsplit("\t", 1)[-1] for p in doc.paragraphs
             if p.style and p.style.name in {"toc 1", "toc 2", "toc 3"}]
    if len(pages) != len(entries) or not all(n.isdigit() for n in pages):
        raise ValueError("Word не обновил все номера страниц в содержании")
    return list(map(int, pages))


def _outline(pdf, items):
    for item in items:
        if isinstance(item, list):
            yield from _outline(pdf, item)
        else:
            yield item.title, pdf.get_destination_page_number(item) + 1


def _libreoffice(doc, path, entries):
    office = soffice()
    if not office:
        raise ValueError("Для расчёта страниц требуется Microsoft Word на Mac или soffice в PATH")
    profile = (path.parent / "lo").as_uri()
    for _ in range(3):
        pdfpath = path.with_suffix(".pdf")
        pdfpath.unlink(missing_ok=True)
        _call([office, f"-env:UserInstallation={profile}", "--headless", "--convert-to",
               "pdf", "--outdir", str(path.parent), str(path)])
        pdf = PdfReader(pdfpath)
        if not entries:
            return []
        outline = list(_outline(pdf, pdf.outline))[-entries.total:]
        if len(outline) != entries.total:
            raise ValueError("LibreOffice не нашёл все разделы в документе")
        headings = [outline[i] for i in entries.indexes]
        stable = True
        offset = page_offset(doc)
        for (text, element), (label, page) in zip(entries, headings):
            if not " ".join(label.casefold().split()).endswith(" ".join(text.casefold().split())):
                raise ValueError(f"В PDF не найден заголовок «{text}»")
            page += offset
            if element.text != str(page):
                stable = False
                element.text = str(page)
        if stable:
            return [n + offset for _, n in headings]
        doc.save(path)
    raise ValueError("После трёх пересчётов нумерация страниц продолжает меняться")


def publish(doc, entries, destination, pdf, engine, force):
    destination = destination.absolute()
    if destination.suffix.lower() != ".docx":
        raise ValueError("Итоговый файл должен иметь расширение .docx")
    targets = [destination]
    if pdf:
        targets.append(destination.with_suffix(".pdf"))
    for dest in targets:
        if dest.is_symlink() or (dest.exists() and not dest.is_file()):
            raise ValueError(f"Недопустимый путь {dest}")
        if dest.exists() and not force:
            raise ValueError(f"Уже существует {dest}. Укажите другой путь или --force")
        if dest.with_name("~$" + dest.name[2:]).exists() or dest.with_name("~$" + dest.name).exists():
            raise ValueError(f"Файл может быть открыт в Word. Закройте {dest.name}")
    destination.parent.mkdir(exist_ok=True, parents=True)
    if engine == "auto":
        engine = doctor()["auto"] or "libreoffice"
    # Same volume as target. Use exclusive link creation to avoid replacing a file
    # another process may have published while the renderer was running.
    with TemporaryDirectory(prefix="report-", dir=destination.parent) as temp:
        path = Path(temp).resolve() / f"report{uuid4().hex}.docx"
        doc.save(path)
        if engine == "word":
            pages = _word(path, entries)
        else:
            pages = _libreoffice(doc, path, entries)
        pdfdoc = PdfReader(path.with_suffix(".pdf"))
        total = len(pdfdoc.pages)
        offset = page_offset(doc)
        if pages and (pages[0] < 3 + offset or pages[-1] > total + offset or pages != sorted(pages)):
            raise ValueError("Номера страниц содержания не согласуются с PDF")
        if total < 2:
            raise ValueError("В PDF не нашлось страниц после титульного листа")
        if entries and "".join(entries.title.upper().split()) not in "".join(
                pdfdoc.pages[1].extract_text().upper().split()):
            raise ValueError("Содержание не начинается на второй странице. Проверьте длину титула")
        for target in targets:
            source = path.with_suffix(target.suffix.lower())
            if force:
                source.replace(target)
            else:
                os.link(source, target)
    return engine, total, pages
