"""Apply selected Word formatting to report roles without importing document IDs."""

from copy import deepcopy
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from docx.document import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from lxml.etree import XMLSyntaxError

STYLE_NAMES = {
    "h1": "Заголовок 1", "h2": "Заголовок 2", "h3": "Заголовок 3+",
    "p": "3_обычный", "figure": "6_рисунок", "figure_caption": "Иллюстрации",
    "table_caption": "Надпись таблицы", "cell": "Содержание таблицы",
    "table": "Table Grid2", "toc_title": "Заголовок не в содержании",
    "toc1": "toc 1", "toc2": "toc 2", "toc3": "toc 3",
}

# Only presentation properties cross packages. In particular, list IDs, outline
# levels, page breaks, tabs for page numbers and linked styles stay local.
_FORMAT = {
    "pPr": "pBdr shd spacing ind contextualSpacing jc textAlignment",
    "rPr": ("rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss "
            "imprint color spacing w kern position sz szCs highlight u bdr shd vertAlign"),
    "tblPr": "tblBorders shd tblCellMar",
    "tcPr": "tcBorders shd tcMar vAlign",
}


def _insert(parent, item, order):
    """Keep Word's property order, including local markers such as outlineLvl."""
    tags = [qn("w:" + name) for name in order.split()]
    later = tags[tags.index(item.tag) + 1:]
    index = next((i for i, current in enumerate(parent) if current.tag in later), len(parent))
    parent.insert(index, item)


def _copy_format(target, source):
    for group, names in _FORMAT.items():
        incoming = source.find(qn("w:" + group))
        if incoming is None:
            continue
        local = target.find(incoming.tag)
        if local is None:
            local = OxmlElement("w:" + group)
            _insert(target, local, "pPr rPr tblPr trPr tcPr tblStylePr")
        for name in names.split():
            prop = incoming.find(qn("w:" + name))
            if prop is None:
                continue
            old = local.find(prop.tag)
            item = deepcopy(prop)
            if old is None:
                _insert(local, item, names + " lang outlineLvl rPr sectPr")
            else:
                if name in {"ind", "spacing"}:
                    for key, value in old.items():
                        if key not in item.attrib:
                            item.set(key, value)
                    if prop.get(qn("w:hanging")) is not None:
                        item.attrib.pop(qn("w:firstLine"), None)
                    if prop.get(qn("w:firstLine")) is not None:
                        item.attrib.pop(qn("w:hanging"), None)
                local.replace(old, item)
    if source.tag != qn("w:style"):
        return
    for condition in source.findall(qn("w:tblStylePr")):
        key = condition.get(qn("w:type"))
        if not key:
            continue
        local = next((c for c in target.findall(condition.tag)
                      if c.get(qn("w:type")) == key), None)
        if local is None:
            local = OxmlElement("w:tblStylePr", {qn("w:type"): key})
            target.append(local)
        _copy_format(local, condition)


def _chain(style, by_id, target):
    ancestors = []
    visited = set()
    while style is not None:
        if style.styleId in visited:
            raise ValueError(f"Цикл наследования стилей у «{style.name_val}»")
        if style.type != target.type:
            raise ValueError(
                f"Тип стиля «{style.name_val}» не подходит для «{target.name_val}»"
            )
        visited.add(style.styleId)
        ancestors.append(style)
        parent = style.basedOn_val
        if parent and parent not in by_id:
            raise ValueError(f"Не найден базовый стиль «{parent}» для «{style.name_val}»")
        style = by_id.get(parent)
    return reversed(ancestors)


def _clear_format(style, root):
    """Keep local numbering, page flow, tabs and outline levels, remove presentation."""
    for node in style.xpath("./w:basedOn | ./w:tblStylePr"):
        style.remove(node)
    for group, names in _FORMAT.items():
        local = style.find(qn("w:" + group))
        if local is None:
            continue
        for name in names.split():
            for item in local.findall(qn("w:" + name)):
                local.remove(item)
    for default in root.xpath("./w:docDefaults/w:pPrDefault | ./w:docDefaults/w:rPrDefault"):
        _copy_format(style, default)


def apply_map(doc: Document, styles: Path, mapping: dict[str, str], *, mode="merge",
              roles=STYLE_NAMES) -> None:
    """Overlay explicitly selected styles, resolving names before package-local IDs."""
    if mode not in ("merge", "replace"):
        raise ValueError("styles.mode должен быть merge или replace")
    if not isinstance(mapping, dict) or not mapping:
        raise ValueError("Нужен непустой объект соответствий стилей")
    if styles.suffix.lower() not in {".dotx", ".docx"}:
        raise ValueError("Укажите файл стилей .dotx или .docx")
    try:
        with ZipFile(styles) as archive:
            root = parse_xml(archive.read("word/styles.xml"))
    except (BadZipFile, KeyError, XMLSyntaxError) as error:
        raise ValueError(f"Не удалось прочитать стили Word из {styles}") from error
    if root.tag != qn("w:styles"):
        raise ValueError(f"В {styles} нет таблицы стилей Word")

    by_id = {}
    by_name = {}
    for style in root.style_lst:
        if style.styleId:
            if style.styleId in by_id:
                raise ValueError(f"Повтор идентификатора стиля «{style.styleId}»")
            by_id[style.styleId] = style
        if style.name_val:
            by_name.setdefault(style.name_val.casefold(), []).append(style)
    targets = {s.name_val: s for s in doc.styles.element.style_lst}
    changes = []
    for key, value in mapping.items():
        if key not in roles:
            raise ValueError(f"Неизвестная роль стиля {key!r}. Доступны {', '.join(roles)}")
        if not isinstance(value, str) or not value.strip():
            raise ValueError(f"Укажите имя стиля для {key}")
        name = value.strip()
        matches = by_name.get(name.casefold(), [])
        if len(matches) > 1:
            raise ValueError(f"Неоднозначное имя «{name}» для {key}. Укажите ID стиля")
        source = matches[0] if matches else by_id.get(name)
        if source is None:
            raise ValueError(f"Не найден стиль «{name}» для {key} в {styles}")
        target = targets.get(roles[key])
        if target is None:
            raise ValueError(f"В шаблоне отчёта отсутствует стиль «{roles[key]}»")
        replacement = deepcopy(target)
        if mode == "replace":
            _clear_format(replacement, root)
        for layer in _chain(source, by_id, target):
            _copy_format(replacement, layer)
        changes.append((target, replacement))
    for target, replacement in changes:
        doc.styles.element.replace(target, replacement)
