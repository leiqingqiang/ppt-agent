"""Build editable PowerPoint objects from the flat SVG profile used by PPT Agent.

Unknown paint/geometry fails explicitly instead of silently flattening the page.
Optional per-page .native.json data describes actual tables and charts.
"""

import argparse, base64, io, json, math, os, re, sys, tempfile
from collections import Counter
from pathlib import Path
import xml.etree.ElementTree as ET
from PIL import ImageColor
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import CategoryChartData
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

FONT = os.getenv("PPT_AGENT_FONT") or {
    "darwin": "PingFang SC",
    "win32": "Microsoft YaHei",
}.get(sys.platform, "Noto Sans CJK SC")
NS = "{http://www.w3.org/2000/svg}"
NUM = r"[-+]?(?:\d*\.\d+|\d+\.?\d*)(?:[eE][-+]?\d+)?"


def px(x):
    return Pt(float(x) * 0.75)


def rgb(v):
    return RGBColor(*ImageColor.getrgb(v)[:3])


def node(name, **attrs):
    x = OxmlElement("a:" + name)
    for k, v in attrs.items():
        x.set(k, str(v))
    return x


def solid(fill, color, alpha=1):
    if color == "none":
        fill.background()
        return
    fill.solid()
    fill.fore_color.rgb = rgb(color)
    if alpha < 1:
        fill.fore_color._color._srgbClr.append(node("alpha", val=round(alpha * 100000)))


def paint(shape, e, line=False):
    alpha = float(e.get("opacity", 1))
    if not line:
        solid(
            shape.fill, e.get("fill", "black"), alpha * float(e.get("fill-opacity", 1))
        )
    stroke = e.get("stroke", "none")
    solid(shape.line.fill, stroke, alpha * float(e.get("stroke-opacity", 1)))
    if stroke != "none":
        shape.line.width = px(e.get("stroke-width", 1))
        if e.get("stroke-linecap") == "round":
            shape._element.spPr.ln.set("cap", "rnd")
    shape.shadow.inherit = False
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)


def text(shapes, e):
    value = e.text or ""
    size = float(e.get("font-size", "20").removesuffix("px"))
    x = float(e.get("x", 0))
    y = float(e.get("y", 0))
    width = sum(1 if ord(c) > 255 else 0.62 for c in value) * size + size * 0.35
    anchor = e.get("text-anchor", "start")
    left = x - width * {"start": 0, "middle": 0.5, "end": 1}[anchor]
    s = shapes.add_textbox(
        px(left), px(y - size * 1.06), px(max(1, width)), px(size * 1.36)
    )
    s.name = "文字 · " + value[:30]
    tf = s.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.space_after = p.space_before = Pt(0)
    p._p.get_or_add_pPr().set(
        "algn", {"start": "l", "middle": "ctr", "end": "r"}[anchor]
    )
    run = p.add_run()
    run.text = value
    f = run.font
    f.name = FONT
    f.size = px(size)
    f.bold = e.get("font-weight", "400") in ("bold", "600", "700", "800", "900")
    f.color.rgb = rgb(e.get("fill", "black"))
    run._r.get_or_add_rPr().append(node("ea", typeface=FONT))
    return s


def parse_path(e):
    d = e.get("d", "")
    m = re.fullmatch(rf"\s*M\s*({NUM})[ ,]+({NUM})\s*L\s*({NUM})[ ,]+({NUM})\s*", d)
    if m:
        return tuple(map(float, m.groups()))
    return None


def freeform(shapes, e):
    # Keep editable quadratic/cubic control points in DrawingML custom geometry.
    d = e.get("d", "")
    tag = e.tag.removeprefix(NS)
    if tag in ("polygon", "polyline"):
        d = "M" + e.get("points", "") + (" Z" if tag == "polygon" else "")
    tokens = re.findall(NUM + "|[A-Za-z]", d)
    ops = []
    xs = []
    ys = []
    i = 0
    op = None
    if re.sub(NUM + "|[MLCQZ,\\s]", "", d):
        raise ValueError("only absolute M/L/C/Q/Z paths supported")
    while i < len(tokens):
        if tokens[i].isalpha():
            op = tokens[i]
            i += 1
        if op == "Z":
            ops.append(("close", []))
            op = None
            continue
        name, count = {
            "M": ("moveTo", 2),
            "L": ("lnTo", 2),
            "C": ("cubicBezTo", 6),
            "Q": ("quadBezTo", 4),
        }[op]
        coords = list(map(float, tokens[i : i + count]))
        i += count
        if len(coords) != count:
            raise ValueError("incomplete path")
        xs.extend(coords[::2])
        ys.extend(coords[1::2])
        ops.append((name, list(zip(coords[::2], coords[1::2]))))
        op = "L" if op == "M" else op
    x = min(xs)
    y = min(ys)
    w = max(1, max(xs) - x)
    h = max(1, max(ys) - y)
    s = shapes.add_shape(MSO_SHAPE.RECTANGLE, px(x), px(y), px(w), px(h))
    sp = s._element.spPr
    geom = node("custGeom")
    for k in ("avLst", "gdLst", "ahLst", "cxnLst"):
        geom.append(node(k))
    geom.append(node("rect", l="l", t="t", r="r", b="b"))
    paths = node("pathLst")
    path = node("path", w=px(w), h=px(h))
    for name, pairs in ops:
        cmd = node(name)
        for a, b in pairs:
            cmd.append(node("pt", x=px(a - x), y=px(b - y)))
        path.append(cmd)
    paths.append(path)
    geom.append(paths)
    sp.replace(sp.prstGeom, geom)
    paint(s, e)
    s.name = "自由曲线"
    return s


def draw(shapes, e, arrow=False):
    t = e.tag.removeprefix(NS)
    get = lambda k: float(e.get(k, 0))
    if t == "text":
        return text(shapes, e)
    if t == "g":
        group = shapes.add_group_shape()
        group.name = e.get("id", "图形组合")
        render(group.shapes, list(e))
        return group
    if t == "image":
        data = e.get("href") or e.get("{http://www.w3.org/1999/xlink}href", "")
        if not re.match("data:image/(png|jpeg);base64,", data):
            raise ValueError("only embedded PNG/JPEG")
        return shapes.add_picture(
            io.BytesIO(base64.b64decode(data.split(",", 1)[1])),
            *[px(get(k)) for k in ("x", "y", "width", "height")],
        )
    if t == "path" and not parse_path(e) or t in ("polygon", "polyline"):
        return freeform(shapes, e)
    if t in ("path", "line"):
        coords = (
            parse_path(e) if t == "path" else [get(k) for k in ("x1", "y1", "x2", "y2")]
        )
        s = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(px, coords))
        paint(s, e, True)
        s.name = "箭头" if arrow else "线段"
        if arrow:
            s._element.spPr.ln.append(node("tailEnd", type="arrow", w="lg", len="lg"))
        return s
    if t == "rect":
        x, y, w, h = [get(k) for k in ("x", "y", "width", "height")]
        r = get("rx") or get("ry")
        kind = MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE
    elif t in ("circle", "ellipse"):
        a = get("r") or get("rx")
        b = get("r") or get("ry")
        x = get("cx") - a
        y = get("cy") - b
        w = 2 * a
        h = 2 * b
        r = 0
        kind = MSO_SHAPE.OVAL
    else:
        raise ValueError("unsupported: " + t)
    s = shapes.add_shape(kind, *map(px, (x, y, w, h)))
    paint(s, e)
    s.name = e.get("id", {"rect": "矩形", "circle": "圆形", "ellipse": "椭圆"}[t])
    if r:
        s.adjustments[0] = min(0.5, r / min(w, h))
        s.name = "圆角矩形"
    return s


def is_arrow(items):
    if len(items) != 3 or any(e.tag != NS + "path" for e in items):
        return False
    if len({(e.get("stroke"), e.get("stroke-width")) for e in items}) != 1:
        return False
    p, q, r = map(parse_path, items)
    if not p or not q or not r or not p[2:] == q[2:] == r[2:]:
        return False
    dx, dy = p[2] - p[0], p[3] - p[1]
    ax, ay = q[0] - p[2], q[1] - p[3]
    bx, by = r[0] - p[2], r[1] - p[3]
    return (
        (ax * dy - ay * dx) * (bx * dy - by * dx) < 0
        and ax * dx + ay * dy < 0
        and bx * dx + by * dy < 0
        and math.hypot(ax, ay) < math.hypot(dx, dy) * 0.6
        and abs(math.hypot(ax, ay) - math.hypot(bx, by)) < 0.1
    )


def render(shapes, items):
    groups = {}
    used = set()
    # Automatically group only non-overlapping, unambiguous card rectangles.
    cards = []
    for e in items:
        if (
            e.tag == NS + "rect"
            and float(e.get("width", 0)) >= 200
            and float(e.get("height", 0)) >= 100
        ):
            x, y, w, h = (float(e.get(k, 0)) for k in ("x", "y", "width", "height"))
            cards.append((e, x, y, x + w, y + h))
    for card, x, y, r, b in cards:
        if any(
            k is not card and a < r and c > x and u < b and v > y
            for k, a, u, c, v in cards
        ):
            continue
        content = [
            e
            for e in items[items.index(card) + 1 :]
            if e.tag == NS + "text"
            and x < float(e.get("x", 0)) < r
            and y < float(e.get("y", 0)) < b
        ]
        if len(content) >= 2:
            groups[card] = content
            used.update(content)
    i = 0
    while i < len(items):
        e = items[i]
        arrow = is_arrow(items[i : i + 3])
        i += 3 if arrow else 1
        if e in used or e.tag in (NS + "title", NS + "desc"):
            continue
        if e in groups:
            group = shapes.add_group_shape()
            group.name = "卡片 · " + (groups[e][0].text or "")[:25]
            draw(group.shapes, e)
            for child in groups[e]:
                draw(group.shapes, child)
        else:
            draw(shapes, e, arrow)


def data_object(slide, obj):
    box = list(map(px, obj["box"]))
    if obj["type"] == "table":
        rows = obj["rows"]
        table = slide.shapes.add_table(len(rows), len(rows[0]), *box).table
        for i, row in enumerate(rows):
            if len(row) != len(rows[0]):
                raise ValueError("ragged table")
            for j, v in enumerate(row):
                table.cell(i, j).text = str(v)
    else:
        kind = {
            "bar": XL_CHART_TYPE.BAR_CLUSTERED,
            "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "line": XL_CHART_TYPE.LINE,
            "pie": XL_CHART_TYPE.PIE,
        }[obj["type"]]
        data = CategoryChartData()
        data.categories = obj["categories"]
        for series in obj["series"]:
            if len(series["values"]) != len(obj["categories"]):
                raise ValueError("invalid series")
            data.add_series(series["name"], series["values"])
        slide.shapes.add_chart(kind, *box, data)


def counts(shapes):
    c = Counter()
    for s in shapes:
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            c["groups"] += 1
            c.update(counts(s.shapes))
        elif s.has_table:
            c["tables"] += 1
        elif s.has_chart:
            c["charts"] += 1
        elif s.shape_type == MSO_SHAPE_TYPE.PICTURE:
            c["pictures"] += 1
        elif s.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
            c["text"] += 1
        else:
            c["graphics"] += 1
    return c


def build(folder):
    files = sorted(folder.glob("slide-*.svg"), key=lambda p: int(p.stem[6:]))
    r = Presentation()
    r.slide_width = px(1280)
    r.slide_height = px(720)
    if not files or [int(p.stem[6:]) for p in files] != list(range(1, len(files) + 1)):
        raise ValueError("missing or unordered slides")
    for path in files:
        root = ET.parse(path).getroot()
        items = list(root)
        if root.tag != NS + "svg" or root.get("viewBox", "").split() != [
            "0",
            "0",
            "1280",
            "720",
        ]:
            raise ValueError(path)
        for e in root.iter():
            if (
                any(
                    k in e.attrib
                    for k in [
                        "style",
                        "transform",
                        "filter",
                        "clip-path",
                        "mask",
                        "marker-end",
                        "class",
                    ]
                )
                or e.tag == NS + "text"
                and len(e)
            ):
                raise ValueError(
                    f"{path.name}: complex SVG; keep original high-fidelity file"
                )
        slide = r.slides.add_slide(r.slide_layouts[6])
        first = items[0] if items else None
        if (
            first is not None
            and first.tag == NS + "rect"
            and [
                float(first.get(k, 0))
                for k in ("x", "y", "width", "height", "rx", "ry")
            ]
            == [0, 0, 1280, 720, 0, 0]
            and first.get("fill", "none") != "none"
            and first.get("stroke", "none") == "none"
            and not {"opacity", "fill-opacity"}.intersection(first.attrib)
        ):
            solid(slide.background.fill, items.pop(0).get("fill"))
        render(slide.shapes, items)
        side = path.with_suffix(".native.json")
        if side.exists():
            for obj in json.loads(side.read_text(encoding="utf-8")):
                data_object(slide, obj)
        notes = path.with_suffix(".txt")
        if notes.exists():
            slide.notes_slide.notes_text_frame.text = notes.read_text(
                encoding="utf-8"
            ).strip()
    dest = folder / "export"
    dest.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dest) as tmp:
        p = Path(tmp) / "native.pptx"
        r.save(p)
        check = Presentation(p)
        pages = [counts(s.shapes) for s in check.slides]
        summary = sum(pages, Counter())
        print("native", pages, summary)
        if len(pages) != len(files):
            raise ValueError("page count")
        p.replace(dest / p.name)
        (dest / "native-report.json").write_text(
            json.dumps({"pages": pages, "total": summary}, indent=2), encoding="utf-8"
        )


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("directory", type=Path)
    build(ap.parse_args().directory.resolve())
