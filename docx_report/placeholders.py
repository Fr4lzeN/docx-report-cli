"""Replace literal cover markers without rebuilding runs or touching field codes."""
import re
from collections import defaultdict
from pathlib import Path

from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .covers import PROFILE_FIELDS, REPORT_FIELDS, field_name, field_value
from .title_template import open_cover, read_cover


_SLOT = re.compile(r"\[%s\]|%s")
# Only examine the source template. Inserted report data is literal and may itself
# contain braces or percent notation, e.g. a programming assignment title.
_MARKER = re.compile(
    r"\[\[([^\[\]\r\n]+)\]\]|\{\{[^{}\r\n]+\}\}|\{[^\W\d][\w.-]*\}|"
    + _SLOT.pattern
)
_TEXT = qn("w:t")
_BOUNDARIES = tuple(qn("w:" + tag) for tag in (
    "p", "br", "cr", "tab", "fldChar", "drawing", "pict",
))


def _groups(doc):
    # Traverse only existing parts. Accessing section.header can create a new part.
    roots = [doc.element.body]
    for rel in doc.part.rels.values():
        if rel.reltype in (RT.HEADER, RT.FOOTER) and not rel.is_external:
            roots.append(rel.target_part.element)
    for root in roots:
        nodes = []
        current = None
        for node in root.iter(_TEXT, *_BOUNDARIES):
            paragraph = next(node.iterancestors(qn("w:p")), None)
            if nodes and (node.tag != _TEXT or paragraph is not current):
                yield nodes
                nodes = []
            if node.tag == _TEXT and node.text:
                nodes.append(node)
                current = paragraph
        if nodes:
            yield nodes


def _rule(key, value, pattern):
    if isinstance(pattern, dict) and set(pattern) == {"find", "replace"}:
        find, replace = pattern["find"], pattern["replace"]
        if (isinstance(find, str) and find.strip() and isinstance(replace, str)
                and len(_SLOT.findall(replace)) == 1):
            return find, 0, len(find), _SLOT.sub(lambda _: value, replace)
        raise ValueError(f"Поле {key}. Задайте текст find и одну метку %s в replace")
    if not isinstance(pattern, str) or not pattern.strip():
        raise ValueError(f"Поле {key}. Нужна строка или пара find и replace")
    slots = list(_SLOT.finditer(pattern))
    if len(slots) > 1:
        raise ValueError(f"Поле {key}. В одном образце допустима одна метка %s")
    start, end = slots[0].span() if slots else (0, len(pattern))
    return pattern, start, end, value


def _options(key, pattern):
    required, default, separator = True, None, "\n"
    if isinstance(pattern, dict):
        pattern = pattern.copy()
        separator = pattern.pop("separator", separator)
        if not isinstance(separator, str):
            raise ValueError(f"Поле {key}. Для separator нужна строка")
        if "default" in pattern:
            default = field_value(key, pattern.pop("default"))
        required = pattern.pop("required", True)
        if not isinstance(required, bool):
            raise ValueError(f"Поле {key}. Для required задайте true или false")
        if set(pattern) == {"pattern"}:
            pattern = pattern["pattern"]
            if not isinstance(pattern, str):
                raise ValueError(f"Поле {key}. Для pattern нужна строка")
        elif not pattern:
            pattern = "{" + key + "}"
        elif set(pattern) != {"find", "replace"}:
            raise ValueError(f"Поле {key}. Задайте pattern или пару find и replace")
    return pattern, required, default, separator


def validate_patterns(patterns):
    """Check declared rules without opening a title or requiring report values."""
    _rules({}, patterns, validation=True)


def _rules(values, patterns, validation=False):
    if not isinstance(patterns, dict):
        raise ValueError("Для подстановок титула задайте словарь полей")
    rules = {}
    missing = set()
    targets = {}
    for key in dict.fromkeys((*values, *patterns)):
        field_name(key)
        rule = patterns.get(key, "{" + key + "}")
        pattern, required, default, separator = _options(key, rule)
        value = values.get(key, default)
        if value is not None:
            value = field_value(key, value)
            if isinstance(value, list):
                value = separator.join(value)
        if required and not validation and value is None:
            raise ValueError(f"Заполните обязательное поле титула {key}")
        if required and key in patterns:
            missing.add(key)
        item = _rule(key, "" if value is None else value, pattern)
        target = item[:3]
        if target in targets:
            raise ValueError(f"Неоднозначная метка полей {targets[target]} и {key}. "
                             "Уточните контекст в pattern")
        targets[target] = key
        rules[key] = item
    return rules, missing


def _write(node, text):
    # Preserve the surrounding run and its XML siblings, including drawings.
    parts = re.split(r"(\r\n?|\n|\t)", text)
    for i, part in enumerate(parts):
        if i % 2:
            tag = OxmlElement("w:tab" if part == "\t" else "w:br")
            node.addnext(tag)
            node = OxmlElement("w:t")
            tag.addnext(node)
        else:
            node.text = part
            if part != part.strip():
                node.set(qn("xml:space"), "preserve")


def _plan(doc, rules, missing):
    """Resolve every match on the original template before modifying any nodes."""
    edits = defaultdict(list)
    unresolved = set()
    seen_anonymous = set()
    for nodes in _groups(doc):
        text = "".join(node.text for node in nodes)
        matches = []
        for key, (needle, left, right, value) in rules.items():
            pos = text.find(needle)
            while pos >= 0:
                if _SLOT.fullmatch(needle.strip()):
                    if key in seen_anonymous:
                        raise ValueError(f"Неоднозначная метка {needle!r} для {key}. "
                                         "Добавьте контекст или именованные метки")
                    seen_anonymous.add(key)
                matches.append((pos + left, pos + right, key, value))
                missing.discard(key)
                pos = text.find(needle, pos + 1)
        matches.sort()
        for previous, current in zip(matches, matches[1:]):
            if current[0] < previous[1]:
                raise ValueError(f"Пересекаются подстановки {previous[2]} и {current[2]}")
        for marker in _MARKER.finditer(text):
            if not any(start <= marker.start() and end >= marker.end()
                       for start, end, _, _ in matches):
                unresolved.add(marker.group())
        offset = 0
        for node in nodes:
            limit = offset + len(node.text)
            for start, end, _, value in matches:
                if start < limit and end > offset:
                    # Insert once in the run containing the start of the marker.
                    edits[node].append((max(0, start - offset), end - offset,
                                        value if offset <= start else ""))
            offset = limit
    problems = []
    if missing:
        problems.append(f"В титуле не найдены метки полей {', '.join(sorted(missing))}")
    if unresolved:
        problems.append(f"Незаполненные метки титула {', '.join(sorted(unresolved))}. "
                        "Проверьте covers и fields")
    if problems:
        raise ValueError(". ".join(problems))
    return edits


def fill_cover(doc: Document, values: dict, patterns: dict | None = None) -> None:
    """Replace only original matches, never reparse inserted values."""
    rules, missing = _rules(values, {} if patterns is None else patterns)
    for node, changes in _plan(doc, rules, missing).items():
        text = node.text
        for start, end, value in reversed(changes):
            text = text[:start] + value + text[end:]
        _write(node, text)


def validate_cover(path: Path, patterns: dict | None = None) -> None:
    """Check configured bindings without requiring the final report data."""
    values = dict.fromkeys(sorted(PROFILE_FIELDS | REPORT_FIELDS))
    rules, missing = _rules(values, {} if patterns is None else patterns, validation=True)
    _plan(open_cover(path), rules, missing)


def inspect_cover(path: Path) -> dict:
    """Report text in the same segments as the matcher, including cells and headers."""
    doc = read_cover(path)
    paragraphs = ["".join(node.text for node in group) for group in _groups(doc)]
    markers = []
    anonymous = defaultdict(list)
    for index, text in enumerate(paragraphs, 1):
        for match in _MARKER.finditer(text):
            marker = match.group()
            markers.append(marker)
            if _SLOT.fullmatch(marker):
                anonymous[marker].append(str(index))
    ambiguities = [
        f"Метка {marker} повторяется во фрагментах {', '.join(positions)}. "
        "Уточните контекст в pattern или дайте полям разные имена"
        for marker, positions in anonymous.items() if len(positions) > 1
    ]
    return dict(paragraphs=paragraphs, markers=markers, ambiguities=ambiguities,
                sections=len(doc.sections))
