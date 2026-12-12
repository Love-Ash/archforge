"""Coverage for PowerPoint fields and explicitly unpainted dividers."""
import pytest
from helpers import _add_fld, add_slide, new_prs, png, rect, tb
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.oxml.ns import qn
from pptx.util import Inches

from archforge.detectors_geometry import footer_zone_check
from archforge.detectors_visual import contrast_check


@pytest.mark.parametrize("ink, expected", [("283C5A", ["W7"]), ("FFFFFF", [])])
def test_w7_slide_number_on_picture(tmp_path, ink, expected):
    p = new_prs()
    s = add_slide(p)
    image = png(tmp_path, "p01.png")
    s.shapes.add_picture(image, 0, 0, p.slide_width, p.slide_height)
    box = s.shapes.add_textbox(Inches(3), Inches(2), Inches(4), Inches(2))
    para = box.text_frame.paragraphs[0]
    para.add_line_break()
    field = _add_fld(para, "01", sz=2400)
    props = field.find(qn("a:rPr"))
    fill = props.makeelement(qn("a:solidFill"), {})
    fill.append(fill.makeelement(qn("a:srgbClr"), {"val": ink}))
    props.append(fill)

    warns = []
    assert contrast_check(s, 1, p.slide_width, p.slide_height, tmp_path, warns) == "ok"
    assert [f.code for f in warns] == expected


@pytest.mark.parametrize("ink, stripe", [("FFFFFF", "black"), ("000000", "white")])
def test_w7_narrow_stripe_in_matching_picture(tmp_path, ink, stripe):
    p = new_prs()
    s = add_slide(p)
    image = tmp_path / "p01.png"
    render = Image.new("RGB", (800, 450), "#" + ink)
    # The lettering is at the left. A strip occupies only the last 22 of 240 pixels.
    render.paste(stripe, (398, 120, 420, 300))
    render.save(image)
    s.shapes.add_picture(str(image), 0, 0, p.slide_width, p.slide_height)
    tb(s, 3, 2, 4, 3, "01", size=12, color=ink)

    warns = []
    assert contrast_check(s, 1, p.slide_width, p.slide_height, tmp_path, warns) == "ok"
    assert [f.code for f in warns] == ["W7"]


@pytest.mark.parametrize("connector", [True, False])
def test_w23_divider_needs_visible_fill_or_stroke(connector):
    p = new_prs()
    s = add_slide(p)
    if connector:
        divider = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(1), Inches(7),
                                         Inches(9), Inches(7))
    else:
        divider = rect(s, 1, 7, 8, 0.02, "222222")
        divider.fill.background()
    tb(s, 2, 6.91, 4, 0.5, "Final line", size=16)
    tb(s, 1, 7.18, 4, 0.2, "Footer", size=9)

    divider.line.fill.background()
    warns = []
    footer_zone_check(s, 1, 13.333, 7.5, warns)
    assert not warns

    divider.line.color.rgb = RGBColor.from_string("222222")
    footer_zone_check(s, 1, 13.333, 7.5, warns)
    assert [f.code for f in warns] == ["W23"]
