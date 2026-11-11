import polars as pl
from pptx import Presentation
from pptx.util import Inches

from hansel import checks as c
from hansel.metrics import fmt
from hansel.office import count_in_textframe, replace_in_textframe


def _tf(parts):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    p = s.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1)).text_frame.paragraphs[0]
    for t in parts:
        p.add_run().text = t
    return p._parent if hasattr(p, "_parent") else s.shapes[0].text_frame, s.shapes[0].text_frame


def test_replace_across_runs():
    _, tf = _tf(["Revenue was ", "$1", "2.5M", " this year"])
    assert count_in_textframe(tf, "$12.5M") == 1
    assert replace_in_textframe(tf, "$12.5M", "$13.0M") == 1
    assert tf.text == "Revenue was $13.0M this year"
    assert [r.text for r in tf.paragraphs[0].runs][0] == "Revenue was "


def test_fmt():
    m = {"format": "${:,.1f}M", "scale": 1_000_000}
    assert fmt(42_300_000, m) == "$42.3M"
    assert fmt(None, m) == "–"
    assert fmt(0.123, {"columns": {"pct": {"format": "{:.1%}"}}}, "pct") == "12.3%"


def test_checks():
    df = pl.DataFrame({"id": [1, 1, 2], "m": ["a", None, "b"]})
    assert c.unique("id")(df)[0] is False
    assert c.all_mapped("m")(df) == (False, "1 unmapped rows in m")
    assert c.rows_between(1, 5)(df)[0]
    assert c.same_total("id", 4)(df)[0]
