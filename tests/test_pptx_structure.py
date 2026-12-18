"""PPTX structure: nested groups, group coordinates, charts in groups, hidden slides, cell fill."""
import re

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.oxml.ns import qn
from pptx.util import Inches

from xgen_doc2chunk.core.processor.ppt_helper import ppt_shape, ppt_table


def _blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _textbox(shapes, text, left, top):
    box = shapes.add_textbox(left, top, Inches(2), Inches(0.5))
    box.text_frame.text = text
    return box


def _slides(text):
    """{slide number: slide text} from extracted text."""
    parts = re.split(r"\[Slide Number:\s*(\d+)\]", text)
    return {int(parts[i]): parts[i + 1] for i in range(1, len(parts) - 1, 2)}


def _pptx_handler(processor):
    # The registry keeps bound extract_text methods; the handler object is their __self__.
    return processor._get_handler("pptx").__self__


def _fast_text(processor, path):
    """PPTHandler.extract_text_fast (the plain-text pass used before PII checks)."""
    return _pptx_handler(processor).extract_text_fast(processor._create_current_file(path, "pptx"))


def _save(prs, tmp_path, name):
    path = tmp_path / name
    prs.save(path)
    return str(path)


# --- groups -----------------------------------------------------------------

def test_nested_group_text_is_extracted(tmp_path, processor):
    prs = Presentation()
    slide = _blank(prs)
    outer = slide.shapes.add_group_shape()
    _textbox(outer.shapes, "OUTER_TEXT", Inches(1), Inches(1))
    inner = outer.shapes.add_group_shape()
    _textbox(inner.shapes, "INNER_TEXT", Inches(1), Inches(2))
    deepest = inner.shapes.add_group_shape()
    _textbox(deepest.shapes, "DEEPEST_TEXT", Inches(1), Inches(3))
    path = _save(prs, tmp_path, "nested.pptx")

    text = processor.extract_text(path)
    assert text.index("OUTER_TEXT") < text.index("INNER_TEXT") < text.index("DEEPEST_TEXT")

    fast = _fast_text(processor, path)
    for word in ("OUTER_TEXT", "INNER_TEXT", "DEEPEST_TEXT"):
        assert word in fast


def test_moved_group_is_ordered_by_slide_position(tmp_path, processor):
    prs = Presentation()
    slide = _blank(prs)
    _textbox(slide.shapes, "MIDDLE_OF_SLIDE", Inches(1), Inches(3))
    group = slide.shapes.add_group_shape()
    _textbox(group.shapes, "TOP_OF_SLIDE", Inches(1), Inches(5))
    # Moving a group changes its offset only; children keep their own coordinates.
    group.top = Inches(1)
    xfrm = group._element.grpSpPr.xfrm
    assert xfrm.chOff.y != xfrm.off.y
    path = _save(prs, tmp_path, "moved.pptx")

    text = processor.extract_text(path)
    assert text.index("TOP_OF_SLIDE") < text.index("MIDDLE_OF_SLIDE")


def test_scaled_group_children_get_slide_positions():
    prs = Presentation()
    slide = _blank(prs)
    group = slide.shapes.add_group_shape()
    _textbox(group.shapes, "A", Inches(2), Inches(2))
    _textbox(group.shapes, "B", Inches(4), Inches(4))
    group.left, group.top = Inches(0), Inches(0)
    group.width, group.height = group.width // 2, group.height // 2

    elements = ppt_shape.process_group_shape(group, set(), None)
    left, top, width, height = group.left, group.top, group.width, group.height
    assert [e.content for e in elements] == ["A", "B"]
    for e in elements:
        x, y, w, h = e.position
        assert left <= x and x + w <= left + width + 1
        assert top <= y and y + h <= top + height + 1


def test_chart_in_group_does_not_shift_later_charts(tmp_path, processor):
    def chart(shapes, name, values):
        data = CategoryChartData()
        data.categories = ["Q1", "Q2"]
        data.add_series(name, values)
        shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1),
                         Inches(4), Inches(3), data)

    prs = Presentation()
    group = _blank(prs).shapes.add_group_shape()
    chart(group.shapes, "GROUPED_SERIES", (11, 22))
    chart(_blank(prs).shapes, "PLAIN_SERIES", (33, 44))
    path = _save(prs, tmp_path, "charts.pptx")

    slides = _slides(processor.extract_text(path))
    assert "GROUPED_SERIES" in slides[1]
    assert "PLAIN_SERIES" in slides[2]
    assert "GROUPED_SERIES" not in slides[2]


class _BrokenShape:
    shape_id = 99
    left = top = width = height = 0

    @property
    def has_table(self):
        raise RuntimeError("broken shape")


class _FakeGroup:
    def __init__(self, shapes):
        self.shapes = shapes


def test_error_in_one_shape_keeps_the_rest_of_the_group():
    prs = Presentation()
    slide = _blank(prs)
    ok = _textbox(slide.shapes, "STILL_HERE", Inches(1), Inches(1))
    elements = ppt_shape.process_group_shape(_FakeGroup([_BrokenShape(), ok]), set(), None)
    assert [e.content for e in elements] == ["STILL_HERE"]


def test_group_nesting_is_capped():
    leaf = object()
    deep = leaf
    for _ in range(ppt_shape.MAX_GROUP_DEPTH + 8):
        deep = _FakeGroup([deep])
    top = object()
    assert list(ppt_shape.iter_leaf_shapes([top, deep])) == [top]
    assert ppt_shape.process_group_shape(deep, set(), None) == []


# --- hidden slides ----------------------------------------------------------

def _hidden_deck(tmp_path):
    prs = Presentation()
    for word in ("VISIBLE_ONE", "HIDDEN_TWO", "VISIBLE_THREE"):
        _textbox(_blank(prs).shapes, word, Inches(1), Inches(1))
    prs.slides[1]._element.set("show", "0")
    return _save(prs, tmp_path, "hidden.pptx")


def test_hidden_slides_are_kept_by_default(tmp_path, processor):
    slides = _slides(processor.extract_text(_hidden_deck(tmp_path)))
    assert "HIDDEN_TWO" in slides[2]
    assert sorted(slides) == [1, 2, 3]


def test_hidden_slides_can_be_left_out(tmp_path, make_processor):
    path = _hidden_deck(tmp_path)
    processor = make_processor({"presentation": {"include_hidden_slides": False}})

    text = processor.extract_text(path)
    assert "HIDDEN_TWO" not in text
    assert sorted(_slides(text)) == [1, 3]  # the file's slide numbers are kept

    simple = _pptx_handler(processor)._extract_ppt_simple(processor._create_current_file(path, "pptx"))
    assert "HIDDEN_TWO" not in simple and "VISIBLE_THREE" in simple

    # The plain-text pass still reads every slide.
    assert "HIDDEN_TWO" in _fast_text(processor, path)


# --- table cell fill --------------------------------------------------------

def _fill_deck(tmp_path):
    prs = Presentation()
    table = _blank(prs).shapes.add_table(3, 3, Inches(1), Inches(1), Inches(6), Inches(2)).table
    for r in range(3):
        for c in range(3):
            table.cell(r, c).text = f"r{r}c{c}"
    rgb = table.cell(0, 0)
    rgb.fill.solid()
    rgb.fill.fore_color.rgb = RGBColor(0x12, 0xAB, 0xEF)
    theme = table.cell(0, 1)
    theme.fill.solid()
    theme.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_2
    # A value that is not a color must never reach the HTML attribute.
    odd = table.cell(1, 1)
    odd.fill.solid()
    odd.fill.fore_color.rgb = RGBColor(0, 0, 0)
    srgb = odd._tc.tcPr.find(qn("a:solidFill"))[0]
    srgb.set("val", "12'><b>x")
    return _save(prs, tmp_path, "fill.pptx"), odd


def test_cell_fill_is_off_by_default(tmp_path, processor):
    path, _ = _fill_deck(tmp_path)
    assert "data-fill" not in processor.extract_text(path)


def test_cell_fill_option(tmp_path, make_processor):
    path, odd = _fill_deck(tmp_path)
    text = make_processor({"presentation": {"cell_fill": True}}).extract_text(path)
    assert "data-fill='#12ABEF'" in text
    assert "data-fill='accent2'" in text
    assert text.count("data-fill") == 2
    assert "<b>" not in text
    assert ppt_table.get_cell_fill(odd) is None


def test_cell_fill_scheme_and_system_colors():
    def cell_with(xml):
        tc = etree.fromstring(
            '<a:tc xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f"<a:txBody/><a:tcPr><a:solidFill>{xml}</a:solidFill></a:tcPr></a:tc>"
        )

        class Cell:
            _tc = type("Tc", (), {"tcPr": tc.find(qn("a:tcPr"))})()

        return Cell()

    get_cell_fill = ppt_table.get_cell_fill
    assert get_cell_fill(cell_with('<a:schemeClr val="bg1"/>')) == "bg1"
    assert get_cell_fill(cell_with('<a:schemeClr val="onclick"/>')) is None
    assert get_cell_fill(cell_with('<a:sysClr val="window" lastClr="ffffff"/>')) == "#FFFFFF"
    assert get_cell_fill(cell_with('<a:prstClr val="red"/>')) is None
