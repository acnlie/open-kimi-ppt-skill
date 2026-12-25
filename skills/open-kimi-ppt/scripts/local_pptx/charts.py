"""Native charts. Build the cache and embedded workbook from the same columns."""
from io import BytesIO
from math import isfinite

from lxml import etree
from pptx.oxml.ns import nsmap, qn
from xlsxwriter import Workbook
from xlsxwriter.utility import xl_col_to_name

from .drawing import add, fill, stroke

PALETTE = ["#3358B8", "#299987", "#EE9B43", "#B14962", "#7055AC", "#64748B"]


def options(value):
    if isinstance(value, bool):
        return {"show": value}
    return value or {}


def label_style(parent, opt, family):
    body = add(parent, "c:txPr")
    add(body, "a:bodyPr")
    add(body, "a:lstStyle")
    pp = add(add(body, "a:p"), "a:pPr")
    props = add(pp, "a:defRPr", sz=round(opt.get("fontSize", 10) * 100),
                b=int(bool(opt.get("bold"))))
    fill(props, opt.get("color", "#333333"))
    add(props, "a:latin", typeface=opt.get("fontFamily", family))
    add(props, "a:ea", typeface="Microsoft YaHei")


def title(parent, spec, family):
    if not spec:
        return
    if isinstance(spec, str):
        spec = {"text": spec}
    node = add(parent, "c:title")
    rich = add(add(node, "c:tx"), "c:rich")
    add(rich, "a:bodyPr")
    add(rich, "a:lstStyle")
    run = add(add(rich, "a:p"), "a:r")
    props = add(run, "a:rPr", sz=round(spec.get("fontSize", 12) * 100))
    fill(props, spec.get("color", "#333333"))
    add(props, "a:latin", typeface=spec.get("fontFamily", family))
    add(run, "a:t").text = spec["text"]
    add(node, "c:overlay", val=0)


def reference(parent, field, col, data):
    numeric = field == "val"
    kind = "num" if numeric else "str"
    ref = add(add(parent, "c:" + field), "c:" + kind + "Ref")
    letter = xl_col_to_name(col)
    address = f"${letter}$1" if field == "tx" else f"${letter}$2:${letter}${len(data) + 1}"
    add(ref, "c:f").text = "Sheet1!" + address
    cache = add(ref, "c:" + kind + "Cache")
    if numeric:
        add(cache, "c:formatCode").text = "General"
    add(cache, "c:ptCount", val=len(data))
    for i, value in enumerate(data):
        if value is not None:
            add(add(cache, "c:pt", idx=i), "c:v").text = str(value)


def axis(plot, spec, pair, category, family, horizontal):
    spec = options(spec)
    node = add(plot, "c:catAx" if category else "c:valAx")
    axis_id = 100 + 2 * pair + int(not category)
    add(node, "c:axId", val=axis_id)
    scaling = add(node, "c:scaling")
    add(scaling, "c:orientation", val="minMax")
    for limit in ("max", "min"):
        if limit in spec:
            add(scaling, "c:" + limit, val=spec[limit])
    visible = spec.get("show", True) and not (pair and category)
    add(node, "c:delete", val=int(not visible))
    sides = ("b", "t") if category != horizontal else ("l", "r")
    add(node, "c:axPos", val=sides[pair])
    grid = options(spec.get("gridLine", not (category or pair)))
    if grid.get("show", True):
        stroke(add(add(node, "c:majorGridlines"), "c:spPr"),
               {"color": "#E5E7EB", "width": 0.6, **grid})
    title(node, spec.get("title"), family)
    label = options(spec.get("label"))
    if "numberFormat" in label:
        add(node, "c:numFmt", formatCode=label["numberFormat"], sourceLinked=0)
    for k in ("majorTickMark", "minorTickMark"):
        add(node, "c:" + k, val="none")
    add(node, "c:tickLblPos", val=("nextTo" if pair else "low") if label.get("show", True) else "none")
    outline = options(spec.get("axisLine", category))
    stroke(add(node, "c:spPr"), {"color": "#C0C0C0", "width": 0.6, **outline}
           if outline.get("show", True) else None)
    label_style(node, label, family)
    add(node, "c:crossAx", val=axis_id ^ 1)
    add(node, "c:crosses", val="max" if pair else "autoZero")
    if not category:
        add(node, "c:crossBetween", val="between")


def write_series(plot, item, index, columns, family, chart):
    kind = item["type"]
    ser = add(plot, "c:ser")
    add(ser, "c:idx", val=index)
    add(ser, "c:order", val=index)
    name, data = columns[index + 1]
    reference(ser, "tx", index + 1, [name])
    shape = add(ser, "c:spPr")
    shade = item.get("fill", PALETTE[index % len(PALETTE)])
    if kind == "line":
        shade = item.get("lineColor", shade)
        stroke(shape, {"color": shade, "width": item.get("width", 2),
                       "style": item.get("lineStyle", "solid")})
        mark = options(item.get("marker", False))
        marker = add(ser, "c:marker")
        if mark.get("show", True):
            symbol = mark.get("shape", "circle")
            add(marker, "c:symbol", val="square" if symbol == "rect" else symbol)
            add(marker, "c:size", val=max(2, min(72, round(mark.get("size", 5)))))
            fill(add(marker, "c:spPr"), mark.get("fill", shade))
        else:
            add(marker, "c:symbol", val="none")
    elif kind == "pie":
        shades = item.get("fill", PALETTE)
        if not isinstance(shades, (tuple, list)):
            shades = [shades]
        for idx in range(len(data)):
            point = add(ser, "c:dPt")
            add(point, "c:idx", val=idx)
            props = add(point, "c:spPr")
            fill(props, shades[idx % len(shades)])
            stroke(props, item.get("border"))
    else:
        fill(shape, shade)
        stroke(shape, item.get("border"))
    labels = {**options(chart.get("dataLabels")), **options(item.get("dataLabels"))}
    if labels.get("show"):
        node = add(ser, "c:dLbls")
        if "numberFormat" in labels:
            add(node, "c:numFmt", formatCode=labels["numberFormat"], sourceLinked=0)
        label_style(node, labels, family)
        content = labels.get("content", "value")
        for key, match in (("showLegendKey", ""), ("showVal", "value"),
                           ("showCatName", "category"), ("showSerName", ""),
                           ("showPercent", "percentage")):
            add(node, "c:" + key, val=int(match == content))
    reference(ser, "cat", 0, columns[0][1])
    reference(ser, "val", index + 1, data)
    if kind == "line":
        add(ser, "c:smooth", val=int(bool(item.get("smooth"))))


class ChartData:
    """ChartPart input implementing python-pptx's xml_bytes / xlsx_blob interface."""
    def __init__(self, chart):
        self.chart = chart
        names, rows = chart["data"]["cols"], chart["data"]["rows"]
        if (not rows or not chart["series"] or len(set(names)) != len(names)
                or any(len(row) != len(names) for row in rows)):
            raise ValueError("invalid chart source table")
        self.columns = []
        self.x = chart.get("xAxis", {})
        if isinstance(self.x, list):
            self.x = self.x[0]
        y = chart.get("yAxis", {})
        self.y = y if isinstance(y, list) else [y]
        first = chart["series"][0]
        self.horizontal = False
        if first["type"] == "bar":
            xt, yt = options(self.x).get("type"), options(self.y[0]).get("type")
            self.horizontal = xt == "value" or yt == "category"
            if xt is None and yt is None:
                idx = names.index(first["encode"]["y"])
                self.horizontal = any(isinstance(row[idx], str) for row in rows)
        self.groups = {}
        self.blanks = None
        for i, raw in enumerate(chart["series"]):
            kind = raw["type"]
            if kind not in ("bar", "line", "area", "pie"):
                raise ValueError(f"unsupported chart series: {kind}")
            defaults = chart.get("seriesDefaults", {}).get(kind, {})
            series = {**defaults, **raw}
            for key in raw.keys() & defaults.keys():
                if isinstance(raw[key], dict) and isinstance(defaults[key], dict):
                    series[key] = {**defaults[key], **raw[key]}
            if kind in {"line", "area"} and not self.blanks:
                self.blanks = series.get("nullHandling")
            if series.get("stack") == "stream":
                raise ValueError("stream stacking is unsupported locally")
            pair = series.get("yAxisIndex", 0)
            if pair not in (0, 1) or series.get("xAxisIndex", 0):
                raise ValueError("expected shared categories and up to two value axes")
            self.groups.setdefault((kind, pair), []).append((i, series))
            encode = series["encode"]
            category = encode.get("x", encode.get("category"))
            value = encode.get("y", encode.get("value"))
            if self.horizontal:
                if kind != "bar" or pair:
                    raise ValueError("horizontal bar charts require one axis pair and only bar series")
                category, value = value, category
            if not i:
                x = names.index(category)
                self.columns.append((category, [str(r[x]) if r[x] is not None else None for r in rows]))
            elif category != self.columns[0][0]:
                raise ValueError("all series must share a category column")
            y = names.index(value)
            values = [r[y] for r in rows]
            if not all(v is None or (type(v) in (int, float) and isfinite(v)) for v in values):
                raise ValueError(f"invalid number in {value}")
            self.columns.append((str(series.get("name", value)), values))

    @property
    def xlsx_blob(self):
        buf = BytesIO()
        # Always write labels as literal strings, even when they begin with '='.
        with Workbook(buf, {"in_memory": True}) as wb:
            sheet = wb.add_worksheet("Sheet1")
            for col, (name, values) in enumerate(self.columns):
                if sheet.write_string(0, col, name) != 0:
                    raise ValueError("chart heading exceeds Excel limits")
                for i, value in enumerate(values, 1):
                    if value is not None:
                        write = sheet.write_number if col else sheet.write_string
                        if write(i, col, value) != 0:
                            raise ValueError("chart data exceeds Excel cell or sheet limits")
        return buf.getvalue()

    def xml_bytes(self, chart_type):
        chart = self.chart
        family = chart.get("fontFamily", "Arial")
        space = etree.Element(qn("c:chartSpace"), nsmap=nsmap("a", "c", "r"))
        root = add(space, "c:chart")
        title(root, chart.get("title"), family)
        add(root, "c:autoTitleDeleted", val=int(not chart.get("title")))
        area = add(root, "c:plotArea")
        horizontal = self.horizontal
        x, y = (self.y[0], [self.x]) if horizontal else (self.x, self.y)
        for (kind, pair), group in self.groups.items():
            donut = kind == "pie" and group[0][1].get("innerRadius", 0) > 0
            plot = add(area, "c:doughnutChart" if donut else f"c:{kind}Chart")
            if kind == "pie":
                if len(chart["series"]) > 1:
                    raise ValueError("pie requires a single series")
            else:
                if kind == "bar":
                    add(plot, "c:barDir", val="bar" if horizontal else "col")
                stack = group[0][1].get("stack")
                if any(s.get("stack") != stack for _, s in group):
                    raise ValueError("mixed stacks on the same axis are unsupported locally")
                grouping = "clustered" if kind == "bar" else "standard"
                if stack:
                    grouping = "percentStacked" if stack == "percent" else "stacked"
                add(plot, "c:grouping", val=grouping)
            add(plot, "c:varyColors", val=int(kind == "pie"))
            for i, series in group:
                write_series(plot, series, i, self.columns, family, chart)
            if kind == "pie":
                pie = group[0][1]
                add(plot, "c:firstSliceAng", val=round(pie.get("startAngle", 0)) % 360)
                if donut:
                    add(plot, "c:holeSize", val=max(10, min(90, round(pie["innerRadius"] * 100))))
            if kind == "bar":
                width = chart.get("barWidth", 1 - chart.get("categoryGap", 0.2))
                gap = max(0, min(500, round(100 * (1 / width - 1))))
                add(plot, "c:gapWidth", val=gap)
                add(plot, "c:overlap", val=100 if stack else 0)
            if kind != "pie":
                for aid in (100 + 2 * pair, 101 + 2 * pair):
                    add(plot, "c:axId", val=aid)
        for pair in sorted({pair for kind, pair in self.groups if kind != "pie"}):
            axis(area, x, pair, True, family, horizontal)
            axis(area, y[pair] if pair < len(y) else {}, pair, False, family, horizontal)
        fill(add(area, "c:spPr"), None)
        legend = options(chart.get("legend"))
        if legend.get("show", True):
            node = add(root, "c:legend")
            pos = {"bottom": "b", "top": "t", "left": "l", "right": "r"}
            add(node, "c:legendPos", val=pos[legend.get("position", "bottom")])
            add(node, "c:overlay", val=0)
            label_style(node, legend, family)
        add(root, "c:plotVisOnly", val=1)
        add(root, "c:dispBlanksAs", val="span" if self.blanks == "connect" else (self.blanks or "gap"))
        outline = add(space, "c:spPr")
        fill(outline, chart.get("fill"))
        stroke(outline, chart.get("border"))
        return etree.tostring(space, encoding="UTF-8", xml_declaration=True, standalone=True)
