import sys
import os
import argparse
import base64
import io
import json
import re
import tempfile
import math
from pathlib import Path
import xml.etree.ElementTree as ET
from PIL import Image
from playwright.sync_api import sync_playwright
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
import pymupdf as pdf

FONT = os.getenv("PPT_AGENT_FONT") or {
    "darwin": "PingFang SC",
    "win32": "Microsoft YaHei",
}.get(sys.platform, "Noto Sans CJK SC")


def launch(pw):
    custom = os.getenv("PPT_AGENT_BROWSER")
    if custom:
        return pw.chromium.launch(executable_path=custom)
    from playwright.sync_api import Error

    for options in [{"channel": "chrome"}, {"channel": "msedge"}, {}]:
        try:
            return pw.chromium.launch(**options)
        except Error:
            continue
    raise RuntimeError(
        "Install Chrome or Edge, set PPT_AGENT_BROWSER, or reinstall with --chromium"
    )


ap = argparse.ArgumentParser()
ap.add_argument("directory", type=Path)
ap.add_argument("--editable", action="store_true")
args = ap.parse_args()
d = args.directory.resolve()
files = sorted(d.glob("slide-*.svg"), key=lambda p: int(p.stem[6:]))
n = len(files)
if not n or [int(p.stem[6:]) for p in files] != list(range(1, n + 1)):
    raise SystemExit("缺少 SVG 或页码不连续")
ns = "{http://www.w3.org/2000/svg}"


def new():
    r = Presentation()
    r.slide_width = Pt(960)
    r.slide_height = Pt(540)
    return r


def slide(r, img, note):
    s = r.slides.add_slide(r.slide_layouts[6])
    s.shapes.add_picture(io.BytesIO(img), 0, 0, r.slide_width, r.slide_height)
    s.notes_slide.notes_text_frame.text = note
    return s


def edit(s, t):
    q = lambda k: Pt(t[k] * 0.75)
    box = s.shapes.add_textbox(q("x"), q("y"), Pt(t["w"] * 0.75 + 8), q("h"))
    tf = box.text_frame
    tf.word_wrap = False
    tf.auto_size = None
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.space_before = p.space_after = Pt(0)
    p.text = t["value"]
    f = p.font
    f.size = q("size")
    f.name = FONT
    f.bold = t["bold"]
    f.color.rgb = RGBColor.from_string(t["color"][1:])
    p._p.get_or_add_pPr().set("algn", "l")


js = """() => Array.from(document.getElementsByTagNameNS('http://www.w3.org/2000/svg','text'),t=>{let b=t.getBoundingClientRect(),s=getComputedStyle(t);return {x:b.x,y:b.y,w:b.width,h:b.height,size:parseFloat(s.fontSize),bold:Number(s.fontWeight)>=600,color:t.getAttribute('fill'),value:t.textContent}})"""
html = """<!doctype html><html lang="zh"><meta charset=utf-8><meta name="viewport" content="width=device-width"><title>演示文稿</title><style>body{margin:0;background:#111;color:#eee;text-align:center;font:16px system-ui}img{width:100%;height:calc(100vh - 54px);object-fit:contain;display:block}button{margin:7px 20px;background:#333;color:white;border:none;padding:10px 18px;border-radius:6px}</style><img id="page" alt="幻灯片"><button onclick="go(-1)">上一页</button><span id="num"></span><button onclick="go(1)">下一页</button><script>const slides=DATA;let i=0;function go(delta){i=Math.min(slides.length-1,Math.max(0,i+delta));document.getElementById('page').src=slides[i];document.getElementById('num').textContent=`${i+1} / ${slides.length}`}document.onkeydown=e=>{if(['ArrowRight',' ','PageDown'].includes(e.key))go(1);if(['ArrowLeft','PageUp'].includes(e.key))go(-1)};go(0)</script></html>"""
r = new()
er = new()
notes = []
imgs = []
doc = pdf.open()
report = []
cols = min(n, 2 if n <= 8 else 4)
overview = Image.new("RGB", (cols * 492, math.ceil(n / cols) * 282), "#c7cbd1")
with tempfile.TemporaryDirectory(dir=d) as temp, sync_playwright() as pw:
    out = Path(temp)
    browser = launch(pw)
    page = browser.new_page(
        viewport={"width": 1280, "height": 720}, device_scale_factor=1.5, offline=True
    )
    page.route("**/*", lambda route: route.abort())
    for i, path in enumerate(files):
        raw = path.read_text()
        root = ET.fromstring(raw)
        texts = list(root.iter(ns + "text"))
        if root.tag != ns + "svg" or root.get("viewBox", "").split() != [
            "0",
            "0",
            "1280",
            "720",
        ]:
            raise ValueError(f"{path.name}: viewBox")
        if re.search(r"<!DOCTYPE|<\?xml-stylesheet|@import|url\(\s*[^#]", raw, re.I):
            raise ValueError("禁止外部资源")
        for e in root.iter():
            if e.tag.split("}")[-1].lower() in (
                "script",
                "foreignobject",
                "iframe",
                "animate",
                "set",
                "a",
                "animateTransform".lower(),
            ) or any(
                k.split("}")[-1].lower().startswith("on")
                or (
                    k.endswith("href")
                    and not v.startswith(
                        ("#", "data:image/png;base64,", "data:image/jpeg;base64,")
                    )
                )
                for k, v in e.items()
            ):
                raise ValueError("非静态 SVG")
        if args.editable and any(
            t not in list(root)
            or len(t)
            or any(k in t.attrib for k in ("transform", "style", "rotate"))
            or not re.fullmatch("#[0-9a-fA-F]{6}", t.get("fill", ""))
            for t in texts
        ):
            raise ValueError("复杂文字请使用默认模式")
        root.set("width", "1280")
        root.set("height", "720")
        ET.register_namespace("", ns)
        src = ET.tostring(root, encoding="unicode")
        page.set_content(
            """<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:"><style>@page{size:1280px 720px;margin:0}body{margin:0}svg{display:block}</style><body></body>"""
        )
        page.evaluate(
            """raw=>{const xml=new DOMParser().parseFromString(raw,'image/svg+xml');if(xml.documentElement.localName!=='svg')throw Error('bad SVG');document.body.replaceChildren(document.importNode(xml.documentElement,true))}""",
            src,
        )
        page.add_style_tag(
            content="svg{font-family:" + json.dumps(FONT) + ",sans-serif}"
        )
        page.evaluate("document.fonts.ready")
        ts = page.evaluate(js)
        if len(ts) != len(texts) or (args.editable and not ts):
            raise ValueError(f"{path}: source {len(texts)} rendered {len(ts)}")
        if [t["value"] for t in ts] != ["".join(x.itertext()) for x in texts]:
            raise ValueError("文字不一致")
        for t in ts:
            if (
                t["x"] < -0.5
                or t["y"] < -0.5
                or t["x"] + t["w"] > 1280.5
                or t["y"] + t["h"] > 720.5
            ):
                raise ValueError(f"{path.name} 文字越界: {t}")
        img = page.screenshot(path=str(out / (path.stem + ".png")))
        thumb = Image.open(io.BytesIO(img))
        overview.paste(
            thumb.resize((480, 270), Image.Resampling.LANCZOS),
            (i % cols * 492 + 6, i // cols * 282 + 6),
        )
        imgs.append("data:image/png;base64," + base64.b64encode(img).decode())
        part = pdf.open(
            stream=page.pdf(prefer_css_page_size=True, print_background=True),
            filetype="pdf",
        )
        if len(part) != 1:
            raise ValueError("分页错误")
        doc.insert_pdf(part)
        part.close()
        p = path.with_suffix(".txt")
        note = p.read_text().strip() if p.exists() else ""
        notes.append(f"## {i + 1}\n\n{note}")
        slide(r, img, note)
        if args.editable:
            page.evaluate(
                "Array.from(document.getElementsByTagNameNS('http://www.w3.org/2000/svg','text')).forEach(t=>t.remove())"
            )
            s = slide(er, page.screenshot(), note)
            for t in ts:
                edit(s, t)
        report.append(
            dict(
                file=path.name,
                texts=len(ts),
                notes=bool(note),
                small=[t["value"] for t in ts if t["size"] < 16],
            )
        )
    browser.close()
    overview.save(out / "overview.png")
    doc.save(out / "slides.pdf", garbage=4, deflate=True)
    doc.close()
    r.save(out / "slides.pptx")
    if args.editable:
        er.save(out / "editable.pptx")
        for slide_obj, path in zip(Presentation(out / "editable.pptx").slides, files):
            expected = ["".join(x.itertext()) for x in ET.parse(path).iter(ns + "text")]
            if [sh.text for sh in slide_obj.shapes if sh.has_text_frame] != expected:
                raise ValueError(f"{path}: 文本框不一致")
    (out / "index.html").write_text(html.replace("DATA", json.dumps(imgs)))
    (out / "speaker-notes.md").write_text("\n\n".join(notes))
    (out / "check.json").write_text(json.dumps(report, ensure_ascii=False, indent=2))
    for p in out.glob("*.pptx"):
        if len(Presentation(p).slides) != n:
            raise ValueError("PPTX 页数错误")
    with pdf.open(out / "slides.pdf") as check:
        if len(check) != n:
            raise ValueError("PDF 页数错误")
    dest = d / "export"
    dest.mkdir(exist_ok=True)
    for old in list(dest.glob("slide-*.png")) + [dest / "editable.pptx"]:
        if old.is_file() and not (out / old.name).exists():
            backups = d / "previous-exports"
            backups.mkdir(exist_ok=True)
            import uuid

            old.rename(backups / (uuid.uuid4().hex + "-" + old.name))
    for f in out.iterdir():
        f.replace(dest / f.name)
    print(dest, n, "pages")
