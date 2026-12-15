from pathlib import Path
import sys, tempfile, json, zipfile
from pptx import Presentation
from pptx.dml.color import RGBColor

sys.path.insert(0, str(Path(__file__).parent / "ppt-agent/scripts"))
from native import build, px

with tempfile.TemporaryDirectory() as tmp:
    d = Path(tmp)
    p = d / "slide-01.svg"
    p.write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720"><rect width="1280" height="720" fill="#abcdef"/><path d="M20 10 C20 60 80 60 80 10" fill="none" stroke="#cccccc"/><polygon points="100,20 130,50 100,50" fill="#ff8888"/></svg>'
    )
    data = [
        dict(
            type="table", box=[80, 120, 480, 320], rows=[["季度", "数量"], ["Q1", "8"]]
        ),
        dict(
            type="column",
            box=[640, 120, 540, 320],
            categories=["Q1", "Q2"],
            series=[dict(name="样例", values=[8, 12])],
        ),
    ]
    p.with_suffix(".native.json").write_text(json.dumps(data))
    build(d)
    deck = Presentation(d / "export/native.pptx")
    s = deck.slides[0]
    assert s.shapes[-1].chart.series[0].values == (8.0, 12.0)
    assert s.shapes[-2].table.cell(1, 1).text == "8"
    assert str(s.background.fill.fore_color.rgb) == "ABCDEF"
    if len(sys.argv) > 1:
        f = Path(sys.argv[1]) / "export/native.pptx"
        r = Presentation(f)
        s = r.slides[2]
        groups = [x for x in s.shapes if x.name.startswith("卡片")]
        assert len(groups) == 3
        g = groups[0]
        x = g.left
        g.left += px(10)
        g.shapes[0].fill.fore_color.rgb = RGBColor.from_string("145D50")
        s.background.fill.fore_color.rgb = RGBColor.from_string("14102F")
        a = next(x for x in s.shapes if x.name == "箭头")
        a.line.color.rgb = RGBColor.from_string("FFB244")
        assert not any(
            k.startswith("ppt/media/") for k in zipfile.ZipFile(f).namelist()
        )
        out = f.parent / "native-edit-test.pptx"
        r.save(out)
        second = Presentation(out).slides[2]
        g = next(v for v in second.shapes if v.name.startswith("卡片"))
        assert g.left == x + px(10)
        assert str(g.shapes[0].fill.fore_color.rgb) == "145D50"
        assert str(second.background.fill.fore_color.rgb) == "14102F"
        assert (
            str(next(v for v in second.shapes if v.name == "箭头").line.color.rgb)
            == "FFB244"
        )
        assert g.shapes[1].text == "语音终端"
        print("roundtrip OK", out)
