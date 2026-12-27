"""JSON Schema Draft 2020-12 for editors. The CLI also checks Word files and references."""
DRAFT = "https://json-schema.org/draft/2020-12/schema"
TEXT = {"type": "string", "pattern": r"\S"}
STRING = {"type": "string"}
NUM = {"type": "number"}
POS = {"type": "number", "exclusiveMinimum": 0}
BOOL = {"type": "boolean"}
LEVEL = {"type": "integer", "minimum": 1, "maximum": 9}
IDENT = {"type": "string", "pattern": "^[a-zA-Z][a-zA-Z0-9_-]*$"}


def obj(props, *required, extra=False):
    return {"type": "object", "properties": props, "additionalProperties": extra,
            **({"required": list(required)} if required else {})}


def array(items, minimum=1):
    return {"type": "array", "items": items, "minItems": minimum}


def enum(*choices):
    return {"type": "string", "enum": list(choices)}


def named(item):
    return {"type": "object", "additionalProperties": item}


def either(*items):
    return {"anyOf": list(items)}


SCALAR = either(TEXT, NUM)
VALUE = either(SCALAR, array(SCALAR))
MARGINS = obj(dict.fromkeys(("left", "right", "top", "bottom"), {"type": "number", "minimum": 0}))
PAGE = {"paper": enum("A3", "A4", "A5", "Letter"),
        "orientation": enum("portrait", "landscape"), "margins_cm": MARGINS}


def config_schema():
    fields = {k: VALUE for k in ("teacher", "student", "institution", "group", "department",
                                "reviewer_label", "city", "discipline")}
    profile = obj({**fields, "theme": TEXT, "cover": TEXT}, extra=VALUE)
    options = dict(required=BOOL, default=VALUE, separator=STRING)
    replacement = {
        "type": "string", "pattern": r"%s", "not": {"pattern": r"%s[\s\S]*%s"},
        "description": "Укажите ровно одну метку %s или [%s], например «Автор %s».",
    }
    marker = either(TEXT, obj(dict(pattern=TEXT, **options)),
                    obj(dict(find=TEXT, replace=replacement, **options), "find", "replace"))
    override = obj(dict(based_on=TEXT, font=TEXT, size=POS, bold=BOOL, italic=BOOL,
                        underline=BOOL, all_caps=BOOL, color=TEXT,
                        align=enum("left", "right", "center", "justify"),
                        line_spacing=POS, first_line_cm=NUM, left_cm=NUM, right_cm=NUM,
                        space_before_pt=NUM, space_after_pt=NUM,
                        keep_with_next=BOOL, page_break_before=BOOL))
    styles = dict(mode=enum("merge", "replace"), map=named(TEXT), overrides=named(override))
    caption = obj(dict(format=TEXT, position=enum("above", "below"), reference=TEXT,
                       numbering=enum("chapter", "continuous")))
    layout = obj(dict(**PAGE, header=STRING, footer=STRING, page_numbers=obj(dict(
        enabled=BOOL, start={"type": "integer", "minimum": 1, "maximum": 32767},
        align=enum("left", "center", "right"), position=enum("header", "footer"))),
        breaks=named(enum("page", "section", "none"))))
    return obj(dict(version={"const": 1}, defaults=profile, profiles=named(profile),
                    engine=enum("auto", "libreoffice", "word"), registry=TEXT,
                    themes=named(obj(dict(file=TEXT, **styles))),
                    styles=obj(dict(source=TEXT, **styles)), layout=layout,
                    toc=obj(dict(title=TEXT, enabled=BOOL, depth=LEVEL)),
                    captions=obj(dict(table=caption, figure=caption)),
                    covers=named(obj(dict(file=TEXT, fields=named(marker))))))


def block_types():
    caption = dict(caption=TEXT, mention=BOOL, id=IDENT)
    text = obj(dict(text=TEXT), "text")
    reserved = enum("h1", "h2", "h3", "table", "toc_title", "toc1", "toc2", "toc3")
    return {
        **dict.fromkeys(("h1", "h2", "h3", "conclusion", "appendix"), text),
        "heading": obj(dict(level=LEVEL, text=TEXT), "level", "text"),
        "p": obj(dict(text=TEXT, style={**TEXT, "not": reserved}), "text"),
        "list": obj(dict(ordered=BOOL, start={"type": "integer", "minimum": 1},
                         items=array(TEXT)), "items"),
        "code": obj(dict(text=TEXT, language=TEXT), "text"),
        "equation": {**obj(dict(text=TEXT, latex=TEXT, id=IDENT)),
                     "oneOf": [{"required": ["text"]}, {"required": ["latex"]}]},
        "table": obj(dict(**caption, headers=array(TEXT),
                          rows=array(array({"type": ["string", "number", "null"]})),
                          repeat_header=BOOL, widths=array(POS),
                          merges=array({**array({"type": "integer", "minimum": 1}, 4),
                                        "maxItems": 4}, 0)), "headers", "rows", "caption"),
        "figure": obj(dict(**caption, path=TEXT, width_cm=POS), "path", "caption"),
        "figure_group": obj(dict(**caption, images=array(TEXT, 2)), "caption", "images"),
        "chart": obj(dict(**caption, categories=array(SCALAR), kind=enum("line", "bar"),
                          series=array(obj(dict(name=TEXT, values=array(NUM)), "name", "values"))),
                     "caption", "categories", "series"),
        "bibliography": obj(dict(title=TEXT, items=array(
            obj(dict(id=IDENT, text=TEXT), "id", "text"))), "items"),
        "citation": obj(dict(id=IDENT), "id"),
        "page_break": obj({}),
        "section": obj(PAGE),
        "include": obj(dict(path=TEXT), "path"),
    }


def report_schema():
    variants = [TEXT]
    for key, shape in block_types().items():
        value = shape
        if key in {"h1", "h2", "h3", "p", "conclusion", "appendix", "code", "equation", "include"}:
            value = either(TEXT, shape)
        if key == "page_break":
            value = either({"const": True}, shape)
        variants.append(obj({key: value}, key))
        variants.append({**shape, "properties": {"type": {"const": key}, **shape["properties"]},
                         "required": ["type", *shape.get("required", [])]})
    number = either({"type": "integer", "minimum": 0},
                    {"type": "string", "pattern": r"^\d+(?:[.–-]\d+)*$"})
    return obj(dict(profile=TEXT, number=number, title=TEXT, fields=named(VALUE),
                    year={"type": "integer", "minimum": 1000, "maximum": 9999},
                    blocks=array(either(*variants))), "profile", "number", "title", "blocks")


def schema(kind):
    data = {"config": config_schema, "report": report_schema}[kind]()
    data["properties"]["$schema"] = TEXT
    return {"$schema": DRAFT, "title": f"docx-report {kind}", **data}
