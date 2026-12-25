"""PPTD drawing primitives and conversions shared by slides, tables and charts."""
import re

from fontTools.pens.basePen import BasePen
from fontTools.svgLib.path import parse_path
from lxml import etree
from pptx.oxml.ns import qn


def add(parent, tag, **attrs):
    return etree.SubElement(parent, qn(tag), {k: str(v) for k, v in attrs.items()})


def emu(value):
    # A 960 x 540 PPTD page maps to a 13 1/3 x 7 1/2 inch widescreen slide.
    return round(float(value) * 12700)


def color(parent, value):
    value = value.strip().lstrip("#")
    if len(value) == 3:
        value = "".join(ch * 2 for ch in value)
    if not re.fullmatch(r"[0-9a-fA-F]{6}(?:[0-9a-fA-F]{2})?", value):
        raise ValueError(f"unsupported color {value!r}")
    rgb = add(parent, "a:srgbClr", val=value[:6].upper())
    if len(value) == 8:
        add(rgb, "a:alpha", val=round(int(value[6:], 16) * 100000 / 255))


def fill(parent, spec):
    if not spec or spec == "none" or spec == "transparent":
        add(parent, "a:noFill")
    elif isinstance(spec, str):
        color(add(parent, "a:solidFill"), spec)
    elif spec.get("type") == "gradient":
        grad = add(parent, "a:gradFill")
        stops = add(grad, "a:gsLst")
        for stop in spec["stops"]:
            color(add(stops, "a:gs", pos=round(stop["position"] * 100000)), stop["color"])
        if spec.get("gradientType") == "radial":
            add(add(grad, "a:path", path="circle"), "a:fillToRect",
                l=50000, t=50000, r=50000, b=50000)
        else:
            add(grad, "a:lin", ang=round(spec.get("angle", 0) % 360 * 60000), scaled=0)
    elif spec.get("type", "solid") == "solid":
        fill(parent, spec["color"])
    else:
        raise ValueError(f"unsupported fill: {spec.get('type')}")


def stroke(parent, border, arrows=(), tag="a:ln"):
    line = add(parent, tag, w=emu(border.get("width", 1) if border else 0))
    if not border:
        add(line, "a:noFill")
        return
    fill(line, border.get("color", "#000000"))
    add(line, "a:prstDash", val=border.get("style", "solid"))
    for arrow, end in zip(arrows or (), ("a:headEnd", "a:tailEnd")):
        if arrow and arrow != "none":
            add(line, end, type="triangle" if arrow == "arrow" else arrow)


class PathPen(BasePen):
    """Keep curves and subpaths editable. BasePen also converts SVG arcs."""
    def __init__(self, path):
        super().__init__(None)
        self.path = path

    def command(self, tag, *points):
        node = add(self.path, "a:" + tag)
        for x, y in points:
            add(node, "a:pt", x=round(x * 1000), y=round(y * 1000))

    def _moveTo(self, p):
        self.command("moveTo", p)

    def _lineTo(self, p):
        self.command("lnTo", p)

    def _curveToOne(self, a, b, c):
        self.command("cubicBezTo", a, b, c)

    def _qCurveToOne(self, a, b):
        self.command("quadBezTo", a, b)

    def _closePath(self):
        self.command("close")


def geometry(props, view, path):
    geom = add(props, "a:custGeom")
    for name in ("avLst", "gdLst", "ahLst", "cxnLst"):
        add(geom, "a:" + name)
    add(geom, "a:rect", l="l", t="t", r="r", b="b")
    w, h = view
    node = add(add(geom, "a:pathLst"), "a:path",
               w=max(1, round(w * 1000)), h=max(1, round(h * 1000)))
    parse_path(path, PathPen(node))


# Small original silhouettes on a 24-unit grid, independent of web icon fonts.
ICONS = {
    "arrow-pointer": "M3 1 L21 14 L13 14 L17 22 L13 24 L9 16 L3 22 Z",
    "quote-left": "M10 3 Q1 5 1 14 V21 H10 V12 H5 Q5 8 10 7 Z "
                  "M23 3 Q14 5 14 14 V21 H23 V12 H18 Q18 8 23 7 Z",
    "triangle-exclamation": "M12 1 L24 22 H0 Z M11 8 V15 H13 V8 Z M11 17 V19 H13 V17 Z",
}


def draw_shape(slide, element, box):
    kind = element["elementType"]
    obj = slide.shapes.add_textbox(*box)
    props = obj._element.spPr
    if kind != "text":
        obj._element.nvSpPr.cNvSpPr.attrib.pop("txBox", None)
    for child in list(props):
        if child.tag != qn("a:xfrm"):
            props.remove(child)
    name = element.get("shapeName", "rect")
    if kind == "line":
        geometry(props, element["viewBox"], "M " + element["points"])
    elif kind == "icon":
        icon = element["iconName"].split(":")[-1]
        if icon not in ICONS:
            raise ValueError(f"unsupported local icon {icon!r}; use a local PNG")
        geometry(props, (24, 24), ICONS[icon])
    elif name == "custom":
        geometry(props, element["viewBox"], element["path"])
    else:
        geom = add(props, "a:prstGeom", prst=name)
        values = element.get("adjustments", [])
        av = add(geom, "a:avLst")
        for i, value in enumerate(values, 1):
            key = "adj" if len(values) == 1 else f"adj{i}"
            add(av, "a:gd", name=key, fmla=f"val {round(value)}")
    fill(props, element.get("fill"))
    stroke(props, element.get("border"), element.get("arrow"))
    if "opacity" in element:
        for rgb in props.iter(qn("a:srgbClr")):
            alpha = rgb.find(qn("a:alpha"))
            if alpha is None:
                alpha = add(rgb, "a:alpha", val=100000)
            alpha.set("val", str(round(int(alpha.get("val")) * element["opacity"])))
    if kind != "text":
        obj._element.remove(obj._element.txBody)
    return obj
