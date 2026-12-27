"""Self-contained DrawingML charts. Categories and data live in the chart XML."""
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml.ns import nsmap, qn
from lxml.etree import Element, SubElement, tostring


def _child(parent, name, value=None):
    child = SubElement(parent, qn("c:" + name))
    if value is not None:
        child.set("val", str(value))
    return child


def _points(series, kind, values):
    node = _child(_child(series, kind), "strLit" if kind == "cat" else "numLit")
    _child(node, "ptCount", len(values))
    for i, value in enumerate(values):
        point = _child(node, "pt")
        point.set("idx", str(i))
        _child(point, "v").text = str(value)


def _chart_xml(chart):
    space = Element(qn("c:chartSpace"), nsmap={"c": nsmap["c"]})
    root = _child(space, "chart")
    _child(root, "autoTitleDeleted", 1)
    plot = _child(root, "plotArea")
    bar = chart["kind"] == "bar"
    graph = _child(plot, "barChart" if bar else "lineChart")
    if bar:
        _child(graph, "barDir", "col")
    _child(graph, "grouping", "clustered" if bar else "standard")
    for i, data in enumerate(chart["series"]):
        series = _child(graph, "ser")
        _child(series, "idx", i)
        _child(series, "order", i)
        _child(_child(series, "tx"), "v").text = data["name"]
        if not bar:
            _child(_child(series, "marker"), "symbol", "circle")
        _points(series, "cat", chart["categories"])
        _points(series, "val", data["values"])
        if not bar:
            _child(series, "smooth", 0)
    if not bar:
        _child(graph, "smooth", 0)
    for i, (axis, side) in enumerate([("catAx", "b"), ("valAx", "l")], start=1):
        _child(graph, "axId", i)
        node = _child(plot, axis)
        _child(node, "axId", i)
        _child(_child(node, "scaling"), "orientation", "minMax")
        _child(node, "delete", 0)
        _child(node, "axPos", side)
        if side == "l":
            _child(node, "majorGridlines")
        _child(node, "crossAx", 3 - i)
    _child(_child(root, "legend"), "legendPos", "b")
    return tostring(space, encoding="UTF-8", xml_declaration=True, standalone=True)


def insert_chart(paragraph, block, width, height):
    part = paragraph.part
    package = part.package
    filename = package.next_partname("/word/charts/chart%d.xml")
    chart = Part(filename, CT.DML_CHART, _chart_xml(block["chart"]), package)
    relation = part.relate_to(chart, RT.CHART)
    number = part.next_id
    inline = Element(qn("wp:inline"), nsmap={n: nsmap[n] for n in ("wp", "a", "c", "r")})
    SubElement(inline, qn("wp:extent"), cx=str(width), cy=str(height))
    SubElement(inline, qn("wp:docPr"), id=str(number), name=f"Chart {number}", descr=block["caption"])
    graphic = SubElement(inline, qn("a:graphic"))
    data = SubElement(graphic, qn("a:graphicData"), uri=nsmap["c"])
    SubElement(data, qn("c:chart"), {qn("r:id"): relation})
    paragraph.add_run()._r.add_drawing(inline)
