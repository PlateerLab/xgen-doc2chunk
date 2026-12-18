"""PPTX layout IR: extract_layout, layout rules, the layout_text option and failure codes."""
import io
import re
from collections import Counter

import pytest
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches

from xgen_doc2chunk import LayoutExtractionError, detect_failure_marker
from xgen_doc2chunk.core.failure import OLE_SIGNATURE
from xgen_doc2chunk.core.processor.ppt_helper import RuleConfig, render_slide_text
from xgen_doc2chunk.core.processor.ppt_helper.ppt_layout_rules import unwrap_brackets, xy_cut

TAG = re.compile(r"\[Image:[^\]]+\]")
SLIDE_TAG = re.compile(r"\[Slide Number:\s*\d+\]")
LAYOUT_ON = {"presentation": {"layout_text": True}}


# --- helpers ----------------------------------------------------------------

def _blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _titled(prs, title):
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # "Title Only"
    slide.shapes.title.text = title
    return slide


def _textbox(shapes, text, left, top, width=Inches(2), height=Inches(0.5)):
    box = shapes.add_textbox(left, top, width, height)
    box.text_frame.text = text
    return box


def _png(color, size=(40, 40)):
    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, format="PNG")
    buf.seek(0)
    return buf


def _picture(shapes, color, left, top, width=Inches(2), height=Inches(2), size=(40, 40)):
    return shapes.add_picture(_png(color, size), left, top, width, height)


def _box(shapes, text, left, top, width=Inches(1.5), height=Inches(1)):
    shape = shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    if text:
        shape.text_frame.text = text
    return shape


def _arrowhead(connector, name):
    etree.SubElement(connector.get_or_add_ln(), qn(name), type="triangle")


def _save(prs, tmp_path, name):
    path = tmp_path / name
    prs.save(path)
    return str(path)


def _slide(layout, number=1):
    return next(s for s in layout["slides"] if s["number"] == number)


def _by_text(slide, text):
    return next(e for e in slide["elements"] if (e.get("text") or "").strip() == text)


def _by_shape(slide, shape):
    return next(e for e in slide["elements"] if e.get("shape_id") == shape.shape_id)


def _rels(slide, rtype):
    return [r for r in slide["relations"] if r["type"] == rtype]


def _codes(slide):
    return [w["code"] for w in slide["warnings"]]


def _words(text):
    return Counter(re.findall(r"\w+", TAG.sub(" ", text)))


# --- IR basics --------------------------------------------------------------

def test_layout_ir_format_and_coordinates(tmp_path, processor):
    prs = Presentation()
    _textbox(_blank(prs).shapes, "HELLO_BOX", Inches(1), Inches(2))
    layout = processor.extract_layout(_save(prs, tmp_path, "basic.pptx"))

    assert (layout["format"], layout["version"], layout["unit"]) == ("xgen-layout", 1, "emu")
    assert layout["slide_count"] == 1 and layout["slide_width"] == Inches(10)
    e = _by_text(_slide(layout), "HELLO_BOX")
    assert e["kind"] == "text"
    assert e["bbox"] == [Inches(1), Inches(2), Inches(2), Inches(0.5)]
    assert layout["stats"]["slides"] == 1


def test_group_children_get_slide_coordinates(tmp_path, processor):
    prs = Presentation()
    slide = _blank(prs)
    group = slide.shapes.add_group_shape()
    _picture(group.shapes, "red", Inches(1), Inches(5), Inches(2), Inches(1))
    # Moving and stretching a group changes its off/ext only; children keep their own numbers.
    group.top = Inches(1)
    group.width = Inches(4)
    layout = processor.extract_layout(_save(prs, tmp_path, "group.pptx"))

    pic = next(e for e in _slide(layout)["elements"] if e["kind"] == "picture")
    assert pic["depth"] == 1 and pic["group_path"]
    assert pic["bbox"][1] == Inches(1)
    assert pic["bbox"][2] == Inches(4)


def test_hidden_slides_can_be_left_out_of_the_layout(tmp_path, make_processor):
    prs = Presentation()
    for word in ("VISIBLE_ONE", "HIDDEN_TWO", "VISIBLE_THREE"):
        _textbox(_blank(prs).shapes, word, Inches(1), Inches(1))
    prs.slides[1]._element.set("show", "0")
    path = _save(prs, tmp_path, "hidden.pptx")

    kept = make_processor().extract_layout(path)
    assert [s["number"] for s in kept["slides"]] == [1, 2, 3] and kept["slides"][1]["hidden"]
    left_out = make_processor({"presentation": {"include_hidden_slides": False}}).extract_layout(path)
    assert [s["number"] for s in left_out["slides"]] == [1, 3]
    assert left_out["hidden_slides_skipped"] == 1


def test_chart_data_is_kept(tmp_path, processor):
    prs = Presentation()
    data = CategoryChartData()
    data.categories = ["Q1", "Q2", "Q3"]
    data.add_series("SERIES_A", (1, 2, 3))
    _blank(prs).shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(6), Inches(4), data)
    layout = processor.extract_layout(_save(prs, tmp_path, "chart.pptx"))

    chart = next(e for e in _slide(layout)["elements"] if e["kind"] == "chart")["chart"]
    assert chart["has_data"] and chart["categories"] == ["Q1", "Q2", "Q3"]
    assert chart["series"][0]["name"] == "SERIES_A"
    assert [float(v) for v in chart["series"][0]["values"]] == [1.0, 2.0, 3.0]
    assert "chart_no_data" not in _codes(_slide(layout))


# --- connectors -------------------------------------------------------------

def _connector_deck(tmp_path, *, bind=True, head=None, tail="a:tailEnd", name="arrow.pptx"):
    prs = Presentation()
    slide = _blank(prs)
    a = _box(slide.shapes, "NODE_A", Inches(1), Inches(3))
    b = _box(slide.shapes, "NODE_B", Inches(6), Inches(3))
    if bind:
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, Inches(1), Inches(1))
        c.begin_connect(a, 3)
        c.end_connect(b, 1)
    else:  # ends close to the boxes, not attached
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(2.6), Inches(3.5), Inches(5.9), Inches(3.5))
    for end in (head, tail):
        if end:
            _arrowhead(c, end)
    return _save(prs, tmp_path, name), a, b


def test_bound_connector_with_arrowhead(tmp_path, make_processor):
    path, a, b = _connector_deck(tmp_path)
    processor = make_processor(LAYOUT_ON)
    slide = _slide(processor.extract_layout(path))

    (arrow,) = _rels(slide, "arrow")
    assert arrow["source"] == _by_shape(slide, a)["id"] and arrow["target"] == _by_shape(slide, b)["id"]
    assert (arrow["source_method"], arrow["target_method"]) == ("bound", "bound")
    assert arrow["directed"] and not arrow["bidirectional"] and arrow["confidence"] == 1.0
    assert slide["stats"]["connectors_bound_both"] == 1 and slide["stats"]["connectors_with_arrowhead"] == 1

    text = processor.extract_text(path)
    assert re.search(r"\[Arrow\] NODE_A -> NODE_B", text)


def test_head_end_arrow_points_to_the_begin_shape(tmp_path, processor):
    path, a, b = _connector_deck(tmp_path, head="a:headEnd", tail=None)
    slide = _slide(processor.extract_layout(path))
    (arrow,) = _rels(slide, "arrow")
    assert arrow["source"] == _by_shape(slide, b)["id"] and arrow["target"] == _by_shape(slide, a)["id"]


def test_both_arrowheads_are_bidirectional(tmp_path, processor):
    path, _, _ = _connector_deck(tmp_path, head="a:headEnd", tail="a:tailEnd")
    (arrow,) = _rels(_slide(processor.extract_layout(path)), "arrow")
    assert arrow["bidirectional"] and not arrow["directed"]


def test_unattached_connector_is_inferred_with_lower_confidence(tmp_path, make_processor):
    path, a, b = _connector_deck(tmp_path, bind=False)
    processor = make_processor(LAYOUT_ON)
    slide = _slide(processor.extract_layout(path))

    (arrow,) = _rels(slide, "arrow")
    assert arrow["source"] == _by_shape(slide, a)["id"] and arrow["target"] == _by_shape(slide, b)["id"]
    assert arrow["source_method"] == "nearest"
    assert 0.3 <= arrow["confidence"] < 0.9
    assert "connector_inferred" in _codes(slide)
    assert re.search(r"\[Arrow\] NODE_A -> NODE_B \[inferred 0\.\d+\]", processor.extract_text(path))


def test_flipped_connector_keeps_its_begin_and_end_points(tmp_path, processor):
    prs = Presentation()
    _blank(prs).shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(7), Inches(2), Inches(2), Inches(5))
    slide = _slide(processor.extract_layout(_save(prs, tmp_path, "flip.pptx")))
    info = next(e for e in slide["elements"] if e["kind"] == "connector")["connector"]
    assert info["begin"] == [Inches(7), Inches(2)]
    assert info["end"] == [Inches(2), Inches(5)]


# --- pictures: labels, marks, fragments, captions -----------------------------

def test_label_and_outline_box_on_a_picture(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    pic = _picture(slide.shapes, (200, 200, 200), Inches(1), Inches(1.5), Inches(4), Inches(3), size=(400, 300))
    _textbox(slide.shapes, "LABEL_X1", Inches(1.2), Inches(1.7), Inches(1.5), Inches(0.4))
    mark = _box(slide.shapes, None, Inches(3), Inches(3), Inches(1), Inches(1))
    mark.fill.background()
    mark.line.color.rgb = RGBColor(0xFF, 0x00, 0x00)
    path = _save(prs, tmp_path, "label.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    pid = _by_shape(s, pic)["id"]
    label = _by_text(s, "LABEL_X1")
    assert label["label_of"] == pid and label["over_picture"]
    (marks,) = _rels(s, "marks")
    assert marks["target"] == pid and marks["color"] == "#FF0000"
    assert marks["region"] == pytest.approx([0.5, 0.5, 0.75, 0.833], abs=0.001)
    (fig,) = s["figures"]
    assert fig["labels"] == [label["id"]] and fig["marks"] == [_by_shape(s, mark)["id"]]

    text = processor.extract_text(path)
    assert "[Figure Label] LABEL_X1" in text
    assert "[Figure Mark] region (0.50,0.50)-(0.75,0.83) #FF0000" in text
    assert text.index("[Figure ") < text.index("[Figure Label]")


def _fragment_deck(tmp_path):
    prs = Presentation()
    slide = _blank(prs)
    for i, color in enumerate(("red", "green", "blue")):
        _picture(slide.shapes, color, Inches(1 + i), Inches(2), Inches(1), Inches(1))
    return _save(prs, tmp_path, "pieces.pptx")


def test_picture_fragments_form_one_figure(tmp_path, make_processor):
    path = _fragment_deck(tmp_path)
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    (fig,) = s["figures"]
    assert len(fig["members"]) == 3 and "composite" not in fig
    assert "image_fragmented" in _codes(s)
    text = processor.extract_text(path)
    assert "· 3 pieces]" in text
    # Without compose_figures every piece keeps its own image tag.
    tags = {e["image"]["tag"] for e in s["elements"] if e["kind"] == "picture"}
    assert len(tags) == 3 and tags <= set(TAG.findall(text))


def test_compose_figures_writes_one_picture_per_group(tmp_path, make_processor):
    path = _fragment_deck(tmp_path)
    processor = make_processor({"presentation": {"layout_text": True, "compose_figures": True}})
    (fig,) = _slide(processor.extract_layout(path))["figures"]
    composite = fig["composite"]
    assert composite["tag"] and composite["width_px"] > 0 and composite["height_px"] > 0

    text = processor.extract_text(path)
    assert TAG.findall(text) == [composite["tag"]]


def test_caption_below_a_picture(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    _picture(slide.shapes, "gray", Inches(1), Inches(1.5), Inches(4), Inches(3))
    _textbox(slide.shapes, "Figure 1. Sample result", Inches(1), Inches(4.55), Inches(4), Inches(0.4))
    path = _save(prs, tmp_path, "caption.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    (cap,) = _rels(s, "caption")
    assert cap["target"] == s["figures"][0]["id"] and cap["side"] == "below"
    assert "[Caption] Figure 1. Sample result" in processor.extract_text(path)


def test_text_in_the_title_band_is_not_a_caption(tmp_path, make_processor):
    prs = Presentation()
    slide = _titled(prs, "Review notes")
    slide.shapes.title.top, slide.shapes.title.height = Inches(0.2), Inches(0.6)
    # 오른쪽 그림 바로 위(0.2in)에 작성자 줄이 있지만 제목과 같은 띠다 — 캡션이 아니다
    _textbox(slide.shapes, "[Author: Kim]", Inches(6.5), Inches(0.3), Inches(3), Inches(0.4))
    _picture(slide.shapes, "gray", Inches(5.5), Inches(0.9), Inches(4), Inches(3))
    # 왼쪽 그림 아래 글은 여전히 캡션이다
    left = _picture(slide.shapes, "blue", Inches(0.5), Inches(1.5), Inches(4), Inches(2.5))
    _textbox(slide.shapes, "Sample result", Inches(0.5), Inches(4.05), Inches(4), Inches(0.4))
    path = _save(prs, tmp_path, "title_band.pptx")
    s = _slide(make_processor(LAYOUT_ON).extract_layout(path))

    (cap,) = _rels(s, "caption")
    assert cap["source"] == _by_text(s, "Sample result")["id"] and cap["side"] == "below"
    assert cap["target"] == _by_shape(s, left)["figure"]
    assert not _by_text(s, "[Author: Kim]").get("caption_of")
    # 괄호로 감싼 '키: 값' 도 필드로 읽는다(괄호는 키 · 값에 남기지 않는다)
    assert {"key": "Author", "value": "Kim"}.items() <= next(f for f in s["fields"] if f["key"] == "Author").items()


@pytest.mark.parametrize("text, expected", [
    ("[Author: Kim]", "Author: Kim"),
    ("【 Note: A 】", "Note: A"),
    ("(Lot: AB1(2))", "Lot: AB1(2)"),
    ("(a) value: (b)", "(a) value: (b)"),
    ("[x] y [z]", "[x] y [z]"),
    ("Key: [v]", "Key: [v]"),
    ("[", "["),
])
def test_unwrap_brackets(text, expected):
    assert unwrap_brackets(text) == expected


# --- tables -----------------------------------------------------------------

def test_one_row_table_stays_a_table(tmp_path, processor):
    prs = Presentation()
    table = _blank(prs).shapes.add_table(1, 3, Inches(1), Inches(1), Inches(6), Inches(0.5)).table
    for c, word in enumerate(("CELL_A", "CELL_B", "CELL_C")):
        table.cell(0, c).text = word
    s = _slide(processor.extract_layout(_save(prs, tmp_path, "row.pptx")))
    (t,) = [e for e in s["elements"] if e["kind"] == "table"]
    assert (t["table"]["rows"], t["table"]["cols"]) == (1, 3)
    assert [c["text"] for c in t["table"]["cells"]] == ["CELL_A", "CELL_B", "CELL_C"]


def test_merged_header_paths(tmp_path, processor):
    prs = Presentation()
    table = _blank(prs).shapes.add_table(4, 3, Inches(1), Inches(1), Inches(6), Inches(2)).table
    table.cell(0, 0).merge(table.cell(1, 0))
    table.cell(0, 0).text = "Name"
    table.cell(0, 1).merge(table.cell(0, 2))
    table.cell(0, 1).text = "Score"
    table.cell(1, 1).text = "Math"
    table.cell(1, 2).text = "Art"
    for r, row in ((2, ("P1", "90", "80")), (3, ("P2", "70", "60"))):
        for c, word in enumerate(row):
            table.cell(r, c).text = word
    s = _slide(processor.extract_layout(_save(prs, tmp_path, "merged.pptx")))
    info = next(e for e in s["elements"] if e["kind"] == "table")["table"]
    assert info["merged"] == 2 and info["header_rows"] == 2
    assert info["header_paths"] == ["Name", "Score > Math", "Score > Art"]
    origin = next(c for c in info["cells"] if (c["r"], c["c"]) == (0, 1))
    assert (origin["rowspan"], origin["colspan"]) == (1, 2)


def test_text_on_a_table_cell_is_a_note(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    slide.shapes.add_table(3, 3, Inches(1), Inches(1), Inches(6), Inches(1.5))
    _textbox(slide.shapes, "NOTE_A", Inches(3.5), Inches(1.6), Inches(0.8), Inches(0.3))
    path = _save(prs, tmp_path, "note.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    (note,) = _rels(s, "annotates")
    assert note["source"] == _by_text(s, "NOTE_A")["id"] and note["cell"] == [1, 1]
    assert re.search(r"\[Table Note[^\]]*\] NOTE_A", processor.extract_text(path))


def test_table_continued_on_the_next_slide(tmp_path, processor):
    prs = Presentation()
    for title, rows in (("Results", ("r1", "r2")), ("Results (continued)", ("r3", "r4"))):
        table = _titled(prs, title).shapes.add_table(3, 3, Inches(1), Inches(2), Inches(6), Inches(1.5)).table
        for c, word in enumerate(("Col A", "Col B", "Col C")):
            table.cell(0, c).text = word
        for r, word in enumerate(rows, 1):
            table.cell(r, 0).text = word
    layout = processor.extract_layout(_save(prs, tmp_path, "continued.pptx"))

    kinds = {(link["kind"], link["reason"]) for link in layout["links"]}
    assert ("section", "continued_marker") in kinds and ("table", "same_header") in kinds
    first = next(e for e in _slide(layout, 1)["elements"] if e["kind"] == "table")
    second = next(e for e in _slide(layout, 2)["elements"] if e["kind"] == "table")
    assert second["table"]["continues"] == first["id"]


# --- headings, reading order, grids, legend, fields ---------------------------

def test_title_and_numbered_sections(tmp_path, make_processor):
    prs = Presentation()
    slide = _titled(prs, "DECK_TITLE")
    _textbox(slide.shapes, "1. Overview", Inches(1), Inches(1.6), Inches(6))
    _textbox(slide.shapes, "overview body", Inches(1), Inches(2.1), Inches(6))
    _textbox(slide.shapes, "1.1 Detail", Inches(1), Inches(3.0), Inches(6))
    _textbox(slide.shapes, "detail body", Inches(1), Inches(3.5), Inches(6))
    _textbox(slide.shapes, "\u3010Notice\u3011", Inches(1), Inches(4.6), Inches(6))
    path = _save(prs, tmp_path, "sections.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    assert s["title"] == "DECK_TITLE"
    heads = {h["title"]: h for h in s["sections"]}
    assert (heads["DECK_TITLE"]["level"], heads["DECK_TITLE"]["rule"]) == (0, "placeholder")
    assert (heads["Overview"]["level"], heads["Overview"]["rule"]) == (1, "number")
    assert (heads["Detail"]["level"], heads["Detail"]["parent"]) == (2, heads["Overview"]["id"])
    assert heads["Notice"]["rule"] == "bracket"
    assert _by_text(s, "detail body")["section"] == heads["Detail"]["id"]

    text = processor.extract_text(path)
    assert re.search(r"^# DECK_TITLE$", text, re.M) and re.search(r"^### 1\.1 Detail$", text, re.M)


def test_custom_section_pattern(tmp_path, make_processor):
    prs = Presentation()
    _textbox(_blank(prs).shapes, "STEP 2 Prepare", Inches(1), Inches(3), Inches(6))
    path = _save(prs, tmp_path, "step.pptx")
    rules = {"section_patterns": [("step", r"^STEP\s*(?P<num>\d+)\s+(?P<title>.+)$", 1)], "unknown_key": 3}
    s = _slide(make_processor({"presentation": {"layout_rules": rules}}).extract_layout(path))
    assert [(h["rule"], h["title"], h["level"]) for h in s["sections"]] == [("step", "Prepare", 1)]


def test_rule_config_ignores_bad_values():
    cfg = RuleConfig.from_options({"connector_snap": -1, "caption_gap": "x", "grid_min_cells": 4,
                                   "label_min_ratio": True, "nope": 1,
                                   "section_patterns": [("bad", "(", 1), ("ok", "^A$", None)]})
    assert cfg.connector_snap == RuleConfig().connector_snap
    assert cfg.caption_gap == RuleConfig().caption_gap and cfg.label_min_ratio == RuleConfig().label_min_ratio
    assert cfg.grid_min_cells == 4
    assert [p[0] for p in cfg.section_patterns] == ["ok"]


def test_xy_cut_reads_columns_before_rows():
    def block(x, y, key):
        return ((Inches(x), Inches(y), Inches(x + 2), Inches(y + 1)), key)

    blocks = [block(5, 0, "R1"), block(0, 2, "L2"), block(5, 2, "R2"), block(0, 0, "L1")]
    assert xy_cut(blocks) == ["L1", "L2", "R1", "R2"]
    rows = [block(0, 0, "A"), block(2.5, 0, "B"), block(0, 4, "C"), block(2.5, 4, "D")]
    assert xy_cut(rows) == ["A", "B", "C", "D"]


def test_two_column_slide_reading_order(tmp_path, processor):
    prs = Presentation()
    slide = _blank(prs)
    for x, y, word in ((5.5, 2, "RIGHT_TOP"), (0.5, 3.5, "LEFT_BOTTOM"), (0.5, 2, "LEFT_TOP"), (5.5, 3.5, "RIGHT_BOTTOM")):
        _textbox(slide.shapes, word + " with some longer sentence text here", Inches(x), Inches(y),
                 Inches(3.5), Inches(1))
    s = _slide(processor.extract_layout(_save(prs, tmp_path, "columns.pptx")))
    by_id = {e["id"]: e["text"].split()[0] for e in s["elements"]}
    assert [by_id[k] for k in s["reading_order"]] == ["LEFT_TOP", "LEFT_BOTTOM", "RIGHT_TOP", "RIGHT_BOTTOM"]


def test_borderless_grid_becomes_a_table(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    for r in range(3):
        for c in range(3):
            _textbox(slide.shapes, f"g{r}{c}", Inches(1 + 2.5 * c), Inches(2 + 0.6 * r), Inches(1.5), Inches(0.4))
    path = _save(prs, tmp_path, "grid.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    (grid,) = s["grids"]
    assert (grid["rows"], grid["cols"]) == (3, 3) and grid["fill"] == 1.0
    assert _by_text(s, "g12")["grid"] == {"id": grid["id"], "row": 1, "col": 2}
    text = processor.extract_text(path)
    assert "<table data-layout='grid'><tr><td>g00</td><td>g01</td><td>g02</td></tr>" in text


def test_color_legend(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    for y, rgb, word in ((2.0, (0xFF, 0, 0), "Pass"), (2.6, (0, 0, 0xFF), "Fail")):
        swatch = _box(slide.shapes, None, Inches(1), Inches(y), Inches(0.3), Inches(0.3))
        swatch.fill.solid()
        swatch.fill.fore_color.rgb = RGBColor(*rgb)
        _textbox(slide.shapes, word, Inches(1.4), Inches(y - 0.05), Inches(1), Inches(0.4))
    marked = _box(slide.shapes, "MARKED_SHAPE", Inches(5), Inches(4))
    marked.fill.solid()
    marked.fill.fore_color.rgb = RGBColor(0xFF, 0, 0)
    path = _save(prs, tmp_path, "legend.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    assert [(e["color"], e["label"]) for e in s["legend"]] == [("#FF0000", "Pass"), ("#0000FF", "Fail")]
    assert {"where": "fill", "color": "#FF0000", "label": "Pass"} in _by_shape(s, marked)["legend_matches"]
    assert "[Legend] #FF0000 = Pass" in processor.extract_text(path)


def test_fields_from_text_and_tables(tmp_path, processor):
    prs = Presentation()
    slide = _blank(prs)
    _textbox(slide.shapes, "Owner: Team One", Inches(1), Inches(1), Inches(4))
    kv = slide.shapes.add_table(3, 2, Inches(1), Inches(2), Inches(4), Inches(1.2)).table
    for r, (k, v) in enumerate((("Item", "Value"), ("Color", "Red"), ("Size", "Large"))):
        kv.cell(r, 0).text, kv.cell(r, 1).text = k, v
    rec = slide.shapes.add_table(2, 3, Inches(1), Inches(4), Inches(6), Inches(0.8)).table
    for c, (k, v) in enumerate((("Width", "10"), ("Height", "20"), ("Depth", "30"))):
        rec.cell(0, c).text, rec.cell(1, c).text = k, v
    s = _slide(processor.extract_layout(_save(prs, tmp_path, "fields.pptx")))

    got = {(f["source"], f["key"], f["value"]) for f in s["fields"]}
    assert ("text", "Owner", "Team One") in got
    assert {("table_kv", "Color", "Red"), ("table_kv", "Size", "Large")} <= got
    assert ("table_kv", "Item", "Value") not in got  # header row
    assert {("table_record", "Width", "10"), ("table_record", "Depth", "30")} <= got


# --- layout_text and the default path -----------------------------------------

def _mixed_deck(tmp_path):
    prs = Presentation()
    slide = _titled(prs, "MIXED_TITLE")
    _picture(slide.shapes, "gray", Inches(1), Inches(1.5), Inches(4), Inches(3))
    _textbox(slide.shapes, "PIC_LABEL", Inches(1.2), Inches(1.7), Inches(1.5), Inches(0.4))
    _textbox(slide.shapes, "Side note: kept as text", Inches(6), Inches(2), Inches(3))
    slide.notes_slide.notes_text_frame.text = "SPEAKER_NOTE"
    _blank(prs)
    _textbox(_blank(prs).shapes, "LAST_SLIDE_TEXT", Inches(1), Inches(1))
    return _save(prs, tmp_path, "mixed.pptx")


def test_default_text_has_no_layout_markers(tmp_path, processor, make_processor):
    path = _mixed_deck(tmp_path)
    default = processor.extract_text(path)
    assert "[Figure" not in default and "[Image:" in default
    assert make_processor({"presentation": {"layout_text": False}}).extract_text(path) == default


def test_layout_text_keeps_every_word_and_slide_tag(tmp_path, processor, make_processor):
    path = _mixed_deck(tmp_path)
    default = processor.extract_text(path)
    layout = make_processor(LAYOUT_ON).extract_text(path)

    assert SLIDE_TAG.findall(layout) == SLIDE_TAG.findall(default)
    assert set(TAG.findall(layout)) == set(TAG.findall(default))
    assert not (_words(default) - _words(layout))
    assert layout.count("[Slide Notes]") == default.count("[Slide Notes]") == 1
    assert layout.count("[Empty Slide]") == default.count("[Empty Slide]") == 1
    assert "[Figure Label] PIC_LABEL" in layout


def test_layout_text_falls_back_to_the_default_path(tmp_path, processor, make_processor, monkeypatch):
    path = _mixed_deck(tmp_path)
    layout_processor = make_processor(LAYOUT_ON)
    handler = layout_processor._get_handler("pptx").__self__

    def broken(*args, **kwargs):
        raise RuntimeError("boom")

    monkeypatch.setattr(handler, "_build_layout", broken)
    assert layout_processor.extract_text(path) == processor.extract_text(path)


def test_content_left_out_by_the_rules_is_still_written(tmp_path, processor):
    prs = Presentation()
    _textbox(_blank(prs).shapes, "ORPHAN_TEXT", Inches(1), Inches(3))
    s = _slide(processor.extract_layout(_save(prs, tmp_path, "orphan.pptx")))
    s["reading_order"] = []
    assert "ORPHAN_TEXT" in render_slide_text(s)


# --- failures -----------------------------------------------------------------

def test_binary_ppt_is_a_legacy_format_error(tmp_path, processor):
    path = tmp_path / "old.ppt"
    path.write_bytes(OLE_SIGNATURE + b"\x00" * 504)
    with pytest.raises(LayoutExtractionError) as err:
        processor.extract_layout(str(path))
    assert err.value.code == "legacy_format"


def test_broken_package_is_corrupt(tmp_path, processor):
    path = tmp_path / "broken.pptx"
    path.write_bytes(b"this is not a zip package")
    with pytest.raises(LayoutExtractionError) as err:
        processor.extract_layout(str(path))
    assert err.value.code == "corrupt"


def test_other_formats_are_unsupported(tmp_path, processor):
    path = tmp_path / "notes.txt"
    path.write_text("plain")
    with pytest.raises(ValueError) as err:
        processor.extract_layout(str(path))
    assert isinstance(err.value, LayoutExtractionError) and err.value.code == "unsupported_format"
    with pytest.raises(FileNotFoundError):
        processor.extract_layout(str(tmp_path / "missing.pptx"))


@pytest.mark.parametrize("text, expected", [
    ("[PPT file processing failed: boom]", "[PPT file processing failed: boom]"),
    ("\n  [DOC file processing failed: bad header]\n", "[DOC file processing failed: bad header]"),
    ("[DOCX processing failed: x]", "[DOCX processing failed: x]"),
    ("Report\n[PPT file processing failed: quoted in the body]", None),
    ("The step processing failed: retry later", None),
    ("", None),
    (None, None),
])
def test_detect_failure_marker(text, expected):
    assert detect_failure_marker(text) == expected


# --- 0.6.1: connectors and figure pieces in the layout text --------------------

def test_zero_length_connector_makes_no_relation(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    a = _box(slide.shapes, "NODE_A", Inches(1), Inches(3))
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, Inches(1), Inches(1))
    c.begin_connect(a, 3)
    c.end_connect(a, 3)  # both ends on the same site: a stray zero-length line
    _arrowhead(c, "a:tailEnd")
    path = _save(prs, tmp_path, "zero.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    assert _rels(s, "arrow") == [] and _rels(s, "line") == []
    assert "[Arrow]" not in processor.extract_text(path)


def test_arrow_between_pieces_of_one_figure_names_the_pieces(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    top = _picture(slide.shapes, "red", Inches(2), Inches(1), Inches(4), Inches(2))
    bottom = _picture(slide.shapes, "blue", Inches(2), Inches(3), Inches(4), Inches(2))
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, Inches(1), Inches(1))
    c.begin_connect(top, 1)
    c.end_connect(bottom, 1)
    _arrowhead(c, "a:tailEnd")
    path = _save(prs, tmp_path, "pieces_arrow.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    (fig,) = s["figures"]
    top_id, bottom_id = _by_shape(s, top)["id"], _by_shape(s, bottom)["id"]
    assert set(fig["members"]) == {top_id, bottom_id}
    (arrow,) = _rels(s, "arrow")
    assert (arrow["source"], arrow["target"]) == (top_id, bottom_id)
    (line,) = [l for l in processor.extract_text(path).splitlines() if l.startswith("[Arrow]")]
    name = f"figure {fig['id']}"
    assert line == f"[Arrow] {name} piece (0.00,0.00)-(1.00,0.50) -> {name} piece (0.00,0.50)-(1.00,1.00)"


def test_arrow_with_a_missing_end_is_unresolved_not_inferred(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    _box(slide.shapes, "NODE_A", Inches(1), Inches(3))
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(2.6), Inches(3.5), Inches(9.6), Inches(7.2))
    _arrowhead(c, "a:tailEnd")
    path = _save(prs, tmp_path, "dangling.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    assert "connector_unresolved" in _codes(s)
    (line,) = [l for l in processor.extract_text(path).splitlines() if l.startswith("[Arrow]")]
    assert line == "[Arrow] NODE_A -> ? [unresolved]"


# --- 0.6.3: arrows drawn on a picture ------------------------------------------

def _arrow_lines(processor, path):
    return [l for l in processor.extract_text(path).splitlines() if l.startswith("[Arrow]")]


def test_arrow_drawn_on_a_picture_points_into_it(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    pic = _picture(slide.shapes, "red", Inches(2), Inches(1), Inches(4), Inches(2))
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(3), Inches(1.5), Inches(4), Inches(2.5))
    _arrowhead(c, "a:tailEnd")
    path = _save(prs, tmp_path, "on_picture.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    pic_id = _by_shape(s, pic)["id"]
    (arrow,) = _rels(s, "arrow")
    assert (arrow["source"], arrow["target"]) == (pic_id, pic_id)
    assert (arrow["source_method"], arrow["target_method"]) == ("inside", "inside")
    assert arrow["source_at"] == [0.25, 0.25] and arrow["target_at"] == [0.5, 0.75]
    assert arrow["confidence"] == 0.5
    assert "connector_inferred" in _codes(s) and "connector_unresolved" not in _codes(s)
    (fig,) = s["figures"]
    name = f"figure {fig['id']}"
    assert _arrow_lines(processor, path) == [f"[Arrow] {name} at (0.25,0.25) -> {name} at (0.50,0.75) [inferred 0.50]"]


def test_arrow_from_a_label_on_a_picture_to_a_spot_in_it(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    pic = _picture(slide.shapes, "red", Inches(2), Inches(1), Inches(6), Inches(5))
    _box(slide.shapes, "NODE_A", Inches(3), Inches(2))
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(4.5), Inches(2.5), Inches(6.5), Inches(4.5))
    _arrowhead(c, "a:tailEnd")
    path = _save(prs, tmp_path, "label_on_picture.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    (arrow,) = _rels(s, "arrow")
    assert arrow["source"] == _by_text(s, "NODE_A")["id"] and arrow["source_method"] == "nearest"
    assert arrow["target"] == _by_shape(s, pic)["id"] and arrow["target_method"] == "inside"
    assert arrow["target_at"] == [0.75, 0.7] and "source_at" not in arrow
    assert arrow["confidence"] == 0.5
    (fig,) = s["figures"]
    assert _arrow_lines(processor, path) == [f"[Arrow] NODE_A -> figure {fig['id']} at (0.75,0.70) [inferred 0.50]"]


def test_short_arrow_from_a_label_still_reaches_the_picture(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    pic = _picture(slide.shapes, "red", Inches(2), Inches(1), Inches(6), Inches(5))
    _box(slide.shapes, "NODE_A", Inches(3), Inches(2))
    # both ends lie within the snap distance of the label; the far one points into the picture
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(4.5), Inches(2.5), Inches(4.75), Inches(2.5))
    _arrowhead(c, "a:tailEnd")
    path = _save(prs, tmp_path, "short_on_picture.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    (arrow,) = _rels(s, "arrow")
    assert arrow["source"] == _by_text(s, "NODE_A")["id"]
    assert arrow["target"] == _by_shape(s, pic)["id"] and arrow["target_at"] == [0.458, 0.3]
    assert "connector_unresolved" not in _codes(s)
    (fig,) = s["figures"]
    assert _arrow_lines(processor, path) == [f"[Arrow] NODE_A -> figure {fig['id']} at (0.46,0.30) [inferred 0.50]"]


def test_plain_lines_and_arrows_inside_text_boxes_do_not_point_inside(tmp_path, make_processor):
    prs = Presentation()
    slide = _blank(prs)
    _picture(slide.shapes, "red", Inches(1), Inches(1), Inches(3), Inches(3))
    slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(1.5), Inches(2), Inches(3.5), Inches(2))  # no arrowhead
    _box(slide.shapes, "WIDE_BOX", Inches(5), Inches(1), Inches(4), Inches(3))
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(6), Inches(2), Inches(8), Inches(2))
    _arrowhead(c, "a:tailEnd")  # e.g. a dimension mark drawn inside a text box
    path = _save(prs, tmp_path, "not_inside.pptx")
    processor = make_processor(LAYOUT_ON)
    s = _slide(processor.extract_layout(path))

    assert _rels(s, "line") == []
    (arrow,) = _rels(s, "arrow")
    assert (arrow["source"], arrow["target"]) == (None, None)
    assert "connector_unresolved" in _codes(s)
    assert _arrow_lines(processor, path) == []


# --- 0.6.1: lines that look like headings but are not -------------------------

def _bold(shape):
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            r.font.bold = True
    return shape


def test_diagram_nodes_dates_meta_and_sentences_are_not_headings(tmp_path, make_processor):
    prs = Presentation()
    slide = _titled(prs, "FLOW_TITLE")
    keep = _box(slide.shapes, "【Flow step】", Inches(0.3), Inches(5.6))
    check = _bold(_box(slide.shapes, "CHECK NODE", Inches(3.5), Inches(5.6)))
    done = _bold(_box(slide.shapes, "NEXT NODE", Inches(6.7), Inches(5.6)))
    for begin, end in ((keep, check), (check, done)):
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, Inches(1), Inches(1))
        c.begin_connect(begin, 3)
        c.end_connect(end, 1)
        _arrowhead(c, "a:tailEnd")
    _bold(_textbox(slide.shapes, "2024. 01. 15", Inches(7), Inches(1.8)))
    _textbox(slide.shapes, "[Author: Someone]", Inches(7), Inches(2.4))
    _textbox(slide.shapes, "1. Overview", Inches(0.3), Inches(1.8), Inches(5))
    _textbox(slide.shapes, "-. The two lots showed no difference.", Inches(0.3), Inches(2.5), Inches(6))
    _textbox(slide.shapes, "-. Next step", Inches(0.3), Inches(3.2), Inches(5))
    _bold(_textbox(slide.shapes, "Summary notes", Inches(0.3), Inches(4.2), Inches(5)))
    path = _save(prs, tmp_path, "not_headings.pptx")
    s = _slide(make_processor(LAYOUT_ON).extract_layout(path))

    titles = {h["title"]: h["rule"] for h in s["sections"]}
    assert titles == {"FLOW_TITLE": "placeholder", "Overview": "number", "Next step": "dash_dot",
                      "Summary notes": "bold_line", "Flow step": "bracket"}


@pytest.mark.parametrize("text, expected", [
    ("2024. 10. 15", True), ("2024-01-05 kickoff", True), ("24.01.15", True), ("22.00.11 note", True),
    ("1.2.3 Detail", False), ("13.1.2 Section", False), ("1.0.1 Release", False), ("2.1 Detail", False),
])
def test_looks_like_date(text, expected):
    from xgen_doc2chunk.core.processor.ppt_helper.ppt_layout_rules import looks_like_date

    assert looks_like_date(text) is expected


# --- 0.6.1: DocumentProcessor.extract_text_fast -------------------------------

def test_public_extract_text_fast_reads_pptx_and_docx(tmp_path, processor):
    from docx import Document

    prs = Presentation()
    _textbox(_titled(prs, "FAST_TITLE").shapes, "FAST_BODY", Inches(1), Inches(3))
    pptx_path = _save(prs, tmp_path, "fast.pptx")
    doc = Document()
    doc.add_paragraph("FAST_DOCX")
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "FAST_CELL"
    docx_path = str(tmp_path / "fast.docx")
    doc.save(docx_path)

    pptx_text = processor.extract_text_fast(pptx_path)
    assert "FAST_TITLE" in pptx_text and "FAST_BODY" in pptx_text and "[Image:" not in pptx_text
    docx_text = processor.extract_text_fast(docx_path)
    assert "FAST_DOCX" in docx_text and "FAST_CELL" in docx_text
