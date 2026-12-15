"""Exercise the installed launcher and both presentation variants offline."""

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import pymupdf
from pptx import Presentation
from PIL import Image

skill = Path(sys.argv[1]).resolve()
with tempfile.TemporaryDirectory(prefix="ppt test ") as tmp:
    d = Path(tmp)
    for i in (1, 2):
        (d / f"slide-{i:02}.svg").write_text(
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720"><rect width="1280" height="720" fill="#ffffff"/><text x="90" y="260" font-size="42" fill="#183754">中文测试 {i}</text></svg>',
            encoding="utf-8",
        )
        (d / f"slide-{i:02}.txt").write_text(f"演讲备注 {i}", encoding="utf-8")
    subprocess.run(
        [sys.executable, str(skill / "scripts/run.py"), str(d), "--editable"],
        check=True,
    )
    out = d / "export"
    for file in ["slides.pptx", "editable.pptx"]:
        slides = Presentation(out / file).slides
        assert len(slides) == 2
        for i, s in enumerate(slides, 1):
            assert s.notes_slide.notes_text_frame.text == f"演讲备注 {i}"
            if file == "editable.pptx":
                assert s.shapes[-1].text == f"中文测试 {i}"
    with pymupdf.open(out / "slides.pdf") as doc:
        assert len(doc) == 2
    with Image.open(out / "slide-01.png") as img:
        assert img.size == (1920, 1080)
    assert len(json.loads((out / "check.json").read_text(encoding="utf-8"))) == 2
    assert (out / "index.html").read_text(encoding="utf-8").count(
        "data:image/png;base64,"
    ) == 2
    print("PASS: PNG, PPTX, editable Chinese text, notes, PDF, offline HTML")

    # Exercise the exact same launcher as a user without changing the previous exports.
    original = (out / "slides.pptx").read_bytes()
    subprocess.run(
        [sys.executable, str(skill / "scripts/run.py"), str(d), "--native"], check=True
    )
    native = Presentation(out / "native.pptx")
    assert len(native.slides) == 2
    for i, page in enumerate(native.slides, 1):
        assert page.shapes[-1].text == f"中文测试 {i}"
        assert page.notes_slide.notes_text_frame.text == f"演讲备注 {i}"
    assert (out / "slides.pptx").read_bytes() == original
    print("PASS: native launcher, text, notes, existing files preserved")

    # The default command must deliver both decks, including on a second run.
    subprocess.run([sys.executable, str(skill / "scripts/run.py"), str(d)], check=True)
    assert len(Presentation(out / "native.pptx").slides) == 2
    assert len(Presentation(out / "slides.pptx").slides) == 2
    assert list((d / "previous-exports").glob("*/native.pptx"))
    print("PASS: default dual export and native backup")
