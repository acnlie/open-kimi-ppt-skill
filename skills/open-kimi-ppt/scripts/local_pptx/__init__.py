"""Offline PPTD v2 writer. No network, external processes or dependency installation."""
from collections import Counter
from pathlib import Path
import re

import yaml
from PIL import Image
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn

from .charts import ChartData
from .drawing import add, draw_shape, emu, fill, stroke
from .text import draw_table, style, write_text


def local_path(root, name):
    if not isinstance(name, str) or not name or ":" in name or name.startswith(("/", "\\")):
        raise ValueError(f"expected a project-relative path, got {name!r}")
    path = (root / name).resolve()
    if not path.is_relative_to(root) or not path.is_file():
        raise ValueError(f"missing or out-of-project resource: {name!r}")
    return path


def resolve(value, colors, key=None):
    """Substitute colors only in style fields. Literal text and data may contain $."""
    if isinstance(value, dict):
        return {k: resolve(v, colors, k) for k, v in value.items()}
    if isinstance(value, list):
        return [resolve(v, colors, key) for v in value]
    if isinstance(value, str):
        if key in ("color", "backgroundColor", "lineColor", "fill") and value.startswith("$"):
            return colors[value[1:]]
        if key == "text" and "style=" in value:
            return re.sub(r"(color:\s*)\$([\w-]+)",
                          lambda match: match[1] + colors[match[2]], value)
    return value


def picture(slide, root, spec, box):
    path = local_path(root, spec["src"])
    x, y, w, h = box
    mode = spec.get("fit", {}).get("mode", "cover")
    with Image.open(path) as img:
        iw, ih = img.size
    crop = spec.get("crop", {})
    left, top, right, bottom = (crop.get(k, 0) for k in ("left", "top", "right", "bottom"))
    sx, sy = 1 - left - right, 1 - top - bottom
    if min(sx, sy, w, h) <= 0:
        raise ValueError("image crop or bounds are empty")
    iw, ih = iw * sx, ih * sy
    if mode == "contain":
        scale = min(w / iw, h / ih)
        width, height = round(iw * scale), round(ih * scale)
        box = x + (w - width) // 2, y + (h - height) // 2, width, height
    obj = slide.shapes.add_picture(str(path), *box)
    if mode == "cover":
        scale = max(w / iw, h / ih)
        dx = sx * (1 - w / (iw * scale)) / 2
        dy = sy * (1 - h / (ih * scale)) / 2
        left, top, right, bottom = left + dx, top + dy, right + dx, bottom + dy
    elif mode not in ("contain", "fill"):
        raise ValueError(f"unsupported image fit: {mode}")
    obj.crop_left, obj.crop_top = left, top
    obj.crop_right, obj.crop_bottom = right, bottom
    if spec.get("border"):
        stroke(obj._element.spPr, spec["border"])
    if "opacity" in spec:
        blip = obj._element.blipFill.find(qn("a:blip"))
        add(blip, "a:alphaModFix", amt=round(spec["opacity"] * 100000))
    return obj


def background(slide, root, spec, size):
    if not spec:
        return
    # Use a real slide background, not a selectable object hiding behind the text.
    if spec.get("type") == "image":
        image = picture(slide, root, spec, (0, 0, *size))
        if spec.get("fit", {}).get("mode") == "contain":
            image.name = "Background"
            return
        node = image._element.blipFill
        node.tag = qn("a:blipFill")
        image._element.getparent().remove(image._element)
    props = slide._element.cSld.get_or_add_bg().get_or_add_bgPr()
    props.clear()
    if spec.get("type") == "image":
        props.append(node)
    else:
        fill(props, spec)
    add(props, "a:effectLst")


def element(slide, root, theme, item):
    kind = item["elementType"]
    box = tuple(emu(v) for v in item["bounds"])
    if len(box) != 4 or min(box[2:]) < 0:
        raise ValueError(f"invalid bounds {item['bounds']}")
    if kind == "image":
        obj = picture(slide, root, item, box)
    elif kind == "table":
        obj = draw_table(slide, item, box, theme)
    elif kind == "chart":
        # ChartData builds all plots (including mixed types) in one chart part.
        obj = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *box, ChartData(item))
    elif kind in ("shape", "text", "line", "icon"):
        obj = draw_shape(slide, item, box)
        if kind == "text" or "content" in item:
            content = item["content"]
            config = {"fontSize": 18, **style(theme, "textStyles", content.get("style")), **content}
            write_text(obj.text_frame._txBody, config, slide.part)
    else:
        raise ValueError(f"unsupported local element type {kind!r}")
    if item.get("flip"):
        for axis, enabled in zip(("flipH", "flipV"), item["flip"]):
            if enabled:
                obj._element.spPr.xfrm.set(axis, "1")
    obj.name = str(item["elementId"])
    if item.get("rotation"):
        obj.rotation = item["rotation"]


def render(manifest: Path, output: Path):
    root = manifest.parent.resolve()
    doc = yaml.safe_load(manifest.read_text(encoding="utf-8"))
    if not isinstance(doc, dict) or doc.get("version") != "v2":
        raise ValueError("local export requires PPTD v2")
    if not isinstance(doc.get("pages"), list) or not doc["pages"]:
        raise ValueError("expected a non-empty pages list")
    deck = Presentation()
    size = tuple(emu(v) for v in doc.get("size", [960, 540]))
    deck.slide_width, deck.slide_height = size
    deck.core_properties.title = str(doc.get("title", manifest.stem))
    theme = doc.get("theme", {})
    colors = theme.get("colors", {})
    theme = resolve(theme, colors)
    counts = Counter()
    warnings = set()
    if doc.get("customFonts"):
        warnings.add("Custom font URLs were not loaded. Install the referenced fonts locally.")
    for entry in doc["pages"]:
        context = str(entry)
        try:
            page = yaml.safe_load(local_path(root, entry).read_text(encoding="utf-8"))
            if not isinstance(page, dict) or not isinstance(page.get("elements"), list):
                raise ValueError("expected a page with an elements array")
            if page.get("animations"):
                warnings.add("Element animations omitted in local export.")
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            background(slide, root, resolve(page.get("background"), colors), size)
            if page.get("notes"):
                slide.notes_slide.notes_text_frame.text = str(page["notes"])
            for index, item in enumerate(page["elements"]):
                context = f"{entry} / {item.get('elementId', index)}"
                if item.get("shadow") or item.get("cropShape"):
                    warnings.add("Shadows and image crop shapes are omitted in local export.")
                element(slide, root, theme, resolve(item, colors))
                counts[item["elementType"]] += 1
        except Exception as exc:
            raise ValueError(f"{context}: {exc}") from exc
    if counts.get("icon"):
        warnings.add("Icon silhouettes are local vector approximations.")
    deck.save(str(output))
    return {"engine": "local", "elements": dict(counts), "warnings": sorted(warnings)}
