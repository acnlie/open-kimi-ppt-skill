"""Convert PPTD plain text and inline HTML to DrawingML paragraphs and runs."""
import re
from html.parser import HTMLParser
from urllib.parse import urlsplit

from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

from .drawing import add, color, emu, fill, stroke


def style(theme, group, ref):
    if not ref:
        return {}
    if isinstance(ref, dict):
        return ref
    return theme[group][ref.lstrip("$")]


def css(config, declarations):
    result = config.copy()
    for item in declarations.split(";"):
        key, _, value = item.partition(":")
        key, value = key.strip().lower(), value.strip()
        if not value:
            continue
        lengths = {"font-size": "fontSize", "letter-spacing": "letterSpacing",
                   "margin-top": "marginTop", "line-height": "lineHeight"}
        if key in lengths:
            field = lengths[key]
            if key == "line-height" and value.endswith("px"):
                field = "lineHeightPx"
            result[field] = float(value.removesuffix("px"))
        elif key == "color":
            result["color"] = value
        elif key == "background-color":
            result["backgroundColor"] = value
        elif key == "font-family":
            result["fontFamily"] = value.split(",")[0].strip(" '\"")
        elif key == "font-weight":
            result["bold"] = value in ("bold", "600", "700", "800", "900")
        elif key == "font-style":
            result["italic"] = value == "italic"
        elif key == "text-decoration":
            result["underline"] = "underline" in value
        elif key == "text-align":
            result["align"] = [value, result.get("align", ["left", "top"])[1]]
    return result


class RichText(HTMLParser):
    def __init__(self, config):
        super().__init__()
        self.stack = [config]
        self.lines = []
        self.current = None

    def new_paragraph(self):
        self.current = []
        self.lines.append((self.stack[-1], self.current))

    def handle_starttag(self, tag, attrs):
        if tag == "br":
            self.new_paragraph()
            return
        attrs = dict(attrs)
        fmt = css(self.stack[-1], attrs.get("style", ""))
        if tag in ("b", "strong"):
            fmt["bold"] = True
        elif tag in ("i", "em"):
            fmt["italic"] = True
        elif tag == "u":
            fmt["underline"] = True
        elif tag in ("sub", "sup"):
            fmt["baseline"] = -25000 if tag == "sub" else 30000
        elif tag == "a":
            link = attrs.get("href") or ""
            if urlsplit(link).scheme in {"https", "http", "mailto"}:
                fmt.update(link=link, underline=True)
        self.stack.append(fmt)
        if tag == "p":
            self.new_paragraph()

    def handle_endtag(self, tag):
        if tag != "br" and len(self.stack) > 1:
            self.stack.pop()
        if tag == "p":
            self.current = None

    def handle_data(self, data):
        if self.current is None:
            if not data.strip():
                return
            self.new_paragraph()
        self.current.append((data, self.stack[-1]))


def paragraphs(config):
    text = str(config.get("text", ""))
    if not re.search(r"<(?:p|span|strong|b|em|i|u|a|sub|sup|br)\b", text, re.I):
        return [(config, [(line, config)]) for line in text.splitlines()] or [(config, [])]
    rich = RichText(config)
    rich.feed(text)
    rich.close()
    return rich.lines or [(config, [])]


def write_text(body, config, part, cell=False):
    body.clear()
    anchor = {"top": "t", "middle": "ctr", "bottom": "b"}[config.get("align", ["left", "top"])[1]]
    vertical = config.get("textDirection") == "vertical"
    props = add(body, "a:bodyPr", lIns=0, rIns=0, tIns=0, bIns=0, anchor=anchor,
                wrap="square" if config.get("wrap", True) else "none",
                vert="eaVert" if vertical else "horz")
    if not cell:
        add(props, "a:normAutofit")
    add(body, "a:lstStyle")
    for index, (fmt, runs) in enumerate(paragraphs(config)):
        size = max((r["fontSize"] for _, r in runs), default=fmt["fontSize"])
        height = fmt.get("lineHeightPx", size * fmt.get("lineHeight", 1.15))
        p = add(body, "a:p")
        alignment = fmt.get("align", ["left", "top"])[0]
        align = {"left": "l", "right": "r", "justify": "just", "center": "ctr"}[alignment]
        pp = add(p, "a:pPr", algn=align, indent=0, marL=0, marR=0, latinLnBrk=0)
        add(add(pp, "a:lnSpc"), "a:spcPts", val=round(height * 100))
        before = fmt.get("marginTop", 0) if index else 0
        add(add(pp, "a:spcBef"), "a:spcPts", val=round(before * 100))
        add(add(pp, "a:spcAft"), "a:spcPts", val=0)
        add(pp, "a:buNone")
        for text, run in runs:
            r = add(p, "a:r")
            pr = add(r, "a:rPr", sz=round(run["fontSize"] * 100),
                     b=int(bool(run.get("bold"))), i=int(bool(run.get("italic"))),
                     spc=round(100 * run.get("letterSpacing", 0)), kern=0,
                     u="sng" if run.get("underline") else "none")
            if "baseline" in run:
                pr.set("baseline", str(run["baseline"]))
            fill(pr, run.get("gradient") or run.get("color", "#000000"))
            if run.get("backgroundColor"):
                color(add(pr, "a:highlight"), run["backgroundColor"])
            font = run.get("fontFamily", "Arial")
            add(pr, "a:latin", typeface=font)
            add(pr, "a:ea", typeface=font if re.search(r"[\u3400-\u9fff]", font) else "Microsoft YaHei")
            if run.get("link"):
                rid = part.relate_to(run["link"], RT.HYPERLINK, is_external=True)
                add(pr, "a:hlinkClick").set(qn("r:id"), rid)
            add(r, "a:t").text = text
        add(p, "a:endParaRPr", sz=round(size * 100))


def cell_style(theme, spec, item, row, col, rows, cols):
    row_style = {}
    body = spec.get("bodyStyles", [])
    if row == 0:
        row_style = spec.get("firstRowStyle", {})
    elif row == rows - 1 and "lastRowStyle" in spec:
        row_style = spec["lastRowStyle"]
    elif body:
        row_style = body[(row - 1) % len(body)]
    col_style = {}
    if col == 0:
        col_style = spec.get("firstColumnStyle", {})
    elif col == cols - 1:
        col_style = spec.get("lastColumnStyle", {})
    if not spec.get("rowOverColumn", True):
        row_style, col_style = col_style, row_style
    return {"fontSize": 12, "align": ["center", "middle"], **spec.get("cellStyle", {}),
            **col_style, **row_style, **style(theme, "textStyles", item.get("textStyle")), **item}


def draw_table(slide, e, box, theme):
    spec = style(theme, "tableStyles", e.get("style"))
    rows, cols = len(e["rowHeights"]), len(e["columnWidths"])
    if len(e["rows"]) != rows or not cols:
        raise ValueError("invalid table dimensions")
    frame = slide.shapes.add_table(rows, cols, *box)
    table = frame.table
    table._tbl.tblPr.clear()
    for col, width in enumerate(e["columnWidths"]):
        table.columns[col].width = round(width * box[2])
    for row, height in enumerate(e["rowHeights"]):
        table.rows[row].height = round(height * box[3])
        col = 0
        for item in e["rows"][row]:
            while col < cols and table.cell(row, col).is_spanned:
                col += 1
            rs, cs = item.get("rowSpan", 1), item.get("colSpan", 1)
            if rs < 1 or cs < 1 or row + rs > rows or col + cs > cols:
                raise ValueError("invalid cell span")
            cell = table.cell(row, col)
            if rs > 1 or cs > 1:
                cell.merge(table.cell(row + rs - 1, col + cs - 1))
            config = cell_style(theme, spec, item, row, col, rows, cols)
            write_text(cell._tc.txBody, config, slide.part, cell=True)
            pr = cell._tc.get_or_add_tcPr()
            pr.clear()
            pr.attrib.update(dict(marL=str(emu(4)), marR=str(emu(4)), marT="0", marB="0",
                             anchor={"top": "t", "middle": "ctr", "bottom": "b"}[config["align"][1]]))
            sides = config.get("border", {"width": 1})
            if not isinstance(sides, list):
                sides = [sides] * 4
            if len(sides) == 2:
                sides = sides * 2
            for side, idx in zip("LRTB", [3, 1, 0, 2]):
                stroke(pr, sides[idx], tag="a:ln" + side)
            fill(pr, config.get("fill"))
            col += cs
        if any(not table.cell(row, j).is_spanned for j in range(col, cols)):
            raise ValueError(f"missing cells in row {row + 1}")
    return frame
