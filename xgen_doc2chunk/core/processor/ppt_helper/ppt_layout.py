# xgen_doc2chunk/core/processor/ppt_helper/ppt_layout.py
"""
레이아웃 IR — 슬라이드 도형을 요소(dict) 목록으로 읽고 규칙(ppt_layout_rules)을 적용합니다.

기존 extract_text 경로(process_shape · merge_slide_elements)와 따로 돌며, 그 출력은 바꾸지
않습니다. 요소에 남기는 것:

- 종류(kind): text · picture · table · chart · diagram · ole · media · connector · shape · group ·
  ink · other · empty_placeholder
- bbox(슬라이드 EMU, 그룹 좌표 변환 반영) · z(문서 순서 = 쌓임 순서) · depth · group_path
- placeholder 종류 · 회전 · 뒤집기 · 도형 모양(prstGeom)
- 글: 글머리 포함 본문, 문단별 run 서식(굵게 · 기울임 · 밑줄 · 크기 · 색 · 형광펜)
- 채우기 · 선(색 · 두께)
- 그림: 태그 · sha256 · 픽셀 크기 · 자르기
- 표: 셀(병합 · 채움 · 글) · 머리글 행 · 열별 머리글 경로 · HTML
- 차트: 종류 · 제목 · 항목 · 계열 · 기존 글 형식
- 커넥터: 양 끝 좌표 · 연결된 도형(stCxn/endCxn) · 화살촉(headEnd = 시작, tailEnd = 끝)
"""
from __future__ import annotations

import hashlib
import io
import logging
import math
import re
from typing import Any, Callable, Dict, Iterator, List, Optional, Sequence, Set, Tuple

from pptx.oxml.ns import qn

from xgen_doc2chunk.core.processor.ppt_helper import ppt_shape as _ppt_shape
from xgen_doc2chunk.core.processor.ppt_helper.ppt_bullet import extract_text_with_bullets
from xgen_doc2chunk.core.processor.ppt_helper.ppt_layout_rules import (
    CONTENT_KINDS,
    RuleConfig,
    apply_slide_rules,
    first_line,
    link_slides,
    rect_of,
)
from xgen_doc2chunk.core.processor.ppt_helper.ppt_slide import extract_slide_notes
from xgen_doc2chunk.core.processor.ppt_helper.ppt_table import (
    _SCHEME_COLORS,
    convert_table_to_html,
    get_cell_fill,
    is_simple_table,
)

logger = logging.getLogger("document-processor")

LAYOUT_FORMAT = "xgen-layout"
LAYOUT_VERSION = 1

_SHAPE_TAGS = frozenset({"sp", "pic", "graphicFrame", "grpSp", "cxnSp", "contentPart"})
_HEX = re.compile(r"[0-9A-Fa-f]{6}")
_NAME = re.compile(r"[A-Za-z][A-Za-z0-9]{0,30}")
_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_MAX_SERIES_VALUES = 500

Position = Tuple[int, int, int, int]


def _local(tag: Any) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


# ---------------------------------------------------------------------------
# 색 · 채우기 · 선
# ---------------------------------------------------------------------------

def _color_value(color_el) -> Optional[str]:
    """a:srgbClr · a:schemeClr · a:sysClr · a:prstClr → '#RRGGBB' · 테마 색 이름 · 'prst:이름'."""
    if color_el is None:
        return None
    tag = _local(color_el.tag)
    if tag == "srgbClr":
        value = color_el.get("val") or ""
        return "#" + value.upper() if _HEX.fullmatch(value) else None
    if tag == "schemeClr":
        value = color_el.get("val") or ""
        return value if value in _SCHEME_COLORS else None
    if tag == "sysClr":
        value = color_el.get("lastClr") or ""
        return "#" + value.upper() if _HEX.fullmatch(value) else None
    if tag == "prstClr":
        value = color_el.get("val") or ""
        return "prst:" + value if _NAME.fullmatch(value) else None
    return None


def _first_color(parent) -> Optional[str]:
    if parent is None or len(parent) == 0:
        return None
    return _color_value(parent[0])


def _sp_pr(el):
    for name in ("p:spPr", "p:grpSpPr"):
        found = el.find(qn(name))
        if found is not None:
            return found
    return None


def _style_ref(el, name: str):
    style = el.find(qn("p:style"))
    return None if style is None else style.find(qn(name))


def _fill(el) -> Optional[str]:
    sp_pr = _sp_pr(el)
    if sp_pr is not None:
        for child in sp_pr:
            tag = _local(child.tag)
            if tag == "noFill":
                return "none"
            if tag == "solidFill":
                return _first_color(child) or "solid"
            if tag == "gradFill":
                return "gradient"
            if tag == "blipFill":
                return "picture"
            if tag == "pattFill":
                return "pattern"
            if tag == "grpFill":
                return "group"
    ref = _style_ref(el, "a:fillRef")
    if ref is not None:
        if (ref.get("idx") or "0") == "0":
            return "none"
        return _first_color(ref) or "solid"
    return None


def _line(el) -> Optional[Dict[str, Any]]:
    sp_pr = _sp_pr(el)
    ln = sp_pr.find(qn("a:ln")) if sp_pr is not None else None
    width = None
    if ln is not None:
        try:
            width = int(ln.get("w")) if ln.get("w") else None
        except ValueError:
            width = None
        for child in ln:
            tag = _local(child.tag)
            if tag == "noFill":
                return None
            if tag == "solidFill":
                return {"color": _first_color(child), "width": width}
            if tag in ("gradFill", "pattFill"):
                return {"color": None, "width": width}
    ref = _style_ref(el, "a:lnRef")
    if ref is not None and (ref.get("idx") or "0") != "0":
        return {"color": _first_color(ref), "width": width}
    return None


def _arrowheads(el) -> Tuple[Optional[str], Optional[str]]:
    sp_pr = _sp_pr(el)
    ln = sp_pr.find(qn("a:ln")) if sp_pr is not None else None
    if ln is None:
        return None, None

    def kind(name):
        end = ln.find(qn(name))
        value = None if end is None else (end.get("type") or "none")
        return value if value and value != "none" and _NAME.fullmatch(value) else None

    return kind("a:headEnd"), kind("a:tailEnd")


def _xfrm(el):
    for path in ("p:spPr/a:xfrm", "p:grpSpPr/a:xfrm", "p:xfrm"):
        parts = path.split("/")
        node = el
        for part in parts:
            node = node.find(qn(part)) if node is not None else None
        if node is not None:
            return node
    return None


def _geometry(el) -> Optional[str]:
    sp_pr = _sp_pr(el)
    if sp_pr is None:
        return None
    prst = sp_pr.find(qn("a:prstGeom"))
    if prst is not None:
        value = prst.get("prst") or ""
        return value if _NAME.fullmatch(value) else None
    if sp_pr.find(qn("a:custGeom")) is not None:
        return "custom"
    return None


def _nv_pr(el):
    if len(el) == 0:
        return None
    return el[0].find(qn("p:nvPr"))


def _placeholder(el) -> Optional[Dict[str, Any]]:
    nv = _nv_pr(el)
    ph = nv.find(qn("p:ph")) if nv is not None else None
    if ph is None:
        return None
    kind = ph.get("type") or "obj"
    out: Dict[str, Any] = {"type": kind if _NAME.fullmatch(kind) else "obj"}
    try:
        if ph.get("idx") is not None:
            out["idx"] = int(ph.get("idx"))
    except ValueError:
        pass
    return out


def _is_hidden_shape(el) -> bool:
    if len(el) == 0:
        return False
    c_nv = el[0].find(qn("p:cNvPr"))
    return c_nv is not None and (c_nv.get("hidden") or "") in ("1", "true")


# ---------------------------------------------------------------------------
# 글
# ---------------------------------------------------------------------------

def _run_format(run) -> Dict[str, Any]:
    out: Dict[str, Any] = {"text": run.text}
    r_pr = run._r.find(qn("a:rPr"))
    if r_pr is None:
        return out
    for attr, key in (("b", "bold"), ("i", "italic")):
        value = r_pr.get(attr)
        if value is not None:
            out[key] = value in ("1", "true")
    underline = r_pr.get("u")
    if underline and underline != "none":
        out["underline"] = True
    strike = r_pr.get("strike")
    if strike and strike != "noStrike":
        out["strike"] = True
    try:
        if r_pr.get("sz"):
            out["size"] = int(r_pr.get("sz")) / 100.0
    except ValueError:
        pass
    color = _first_color(r_pr.find(qn("a:solidFill")))
    if color:
        out["color"] = color
    highlight = r_pr.find(qn("a:highlight"))
    if highlight is not None:
        out["highlight"] = _first_color(highlight) or True
    return out


def _paragraphs(text_frame) -> List[Dict[str, Any]]:
    out = []
    for paragraph in text_frame.paragraphs:
        text = (paragraph.text or "").replace("\v", "\n")
        item: Dict[str, Any] = {"text": text, "level": paragraph.level}
        runs = [_run_format(r) for r in paragraph.runs if r.text]
        if runs:
            item["runs"] = runs
        out.append(item)
    return out


def _frame_text(text_frame) -> str:
    try:
        return extract_text_with_bullets(text_frame)
    except Exception:
        return text_frame.text or ""


# ---------------------------------------------------------------------------
# 표 · 차트 · 다이어그램
# ---------------------------------------------------------------------------

def _table_info(table, cell_fill: bool) -> Dict[str, Any]:
    rows, cols = len(table.rows), len(table.columns)
    cells: List[Dict[str, Any]] = []
    merged = 0
    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r, c)
            if getattr(cell, "is_spanned", False):
                continue
            item: Dict[str, Any] = {"r": r, "c": c, "text": (cell.text or "").replace("\v", "\n").strip()}
            if getattr(cell, "is_merge_origin", False):
                merged += 1
                item["rowspan"] = max(1, int(cell.span_height))
                item["colspan"] = max(1, int(cell.span_width))
            fill = get_cell_fill(cell)
            if fill:
                item["fill"] = fill
            runs = [_run_format(run) for p in cell.text_frame.paragraphs for run in p.runs if run.text.strip()]
            if runs and all(run.get("bold") is True for run in runs):
                item["bold"] = True
            colors = sorted({run["color"] for run in runs if run.get("color")})
            if colors:
                item["text_colors"] = colors
            cells.append(item)
    header_rows = _header_rows(table, cells, rows)
    info: Dict[str, Any] = {
        "rows": rows, "cols": cols, "cells": cells, "merged": merged,
        "col_widths": [int(col.width or 0) for col in table.columns],
        "row_heights": [int(row.height or 0) for row in table.rows],
        "header_rows": header_rows,
        "header_paths": _header_paths(cells, cols, header_rows),
        "simple": bool(is_simple_table(table)),
    }
    try:
        info["html"] = convert_table_to_html(table, cell_fill=cell_fill)
    except Exception as e:  # 표 HTML 이 실패해도 셀 정보는 남긴다
        logger.warning("Table HTML conversion failed: %s", e)
        info["html"] = ""
    return info


def _header_rows(table, cells: List[Dict[str, Any]], rows: int) -> int:
    if rows < 2:
        return 0
    first = [c for c in cells if c["r"] == 0]
    span = max((c.get("rowspan", 1) for c in first), default=1)
    flagged = False
    try:
        tbl_pr = table._tbl.tblPr
        flagged = tbl_pr is not None and (tbl_pr.get("firstRow") or "") in ("1", "true")
    except Exception:
        flagged = False
    second = [c for c in cells if c["r"] == span]
    filled = [c for c in first if c["text"]]
    styled = bool(filled) and (
        all(c.get("bold") for c in filled)
        or ({c.get("fill") for c in first} != {c.get("fill") for c in second} and all(c.get("fill") for c in first))
    )
    spans_cols = any(c.get("colspan", 1) > 1 for c in first)
    if flagged or styled or spans_cols:
        return min(span, rows - 1)
    return 0


def _header_paths(cells: List[Dict[str, Any]], cols: int, header_rows: int) -> List[str]:
    if not header_rows:
        return []
    paths = []
    for c in range(cols):
        parts: List[str] = []
        for cell in sorted(cells, key=lambda x: x["r"]):
            if cell["r"] >= header_rows:
                continue
            if cell["c"] <= c < cell["c"] + cell.get("colspan", 1):
                text = re.sub(r"\s+", " ", cell["text"]).strip()
                if text and (not parts or parts[-1] != text):
                    parts.append(text)
        paths.append(" > ".join(parts))
    return paths


def _diagram_text(shape) -> str:
    """SmartArt 데이터 파트의 글을 점(pt) 순서대로 모읍니다."""
    try:
        graphic_data = shape._element.find(qn("a:graphic")).find(qn("a:graphicData"))
        rel_ids = graphic_data.find("{%s}relIds" % _DGM_NS)
        rid = rel_ids.get("{%s}dm" % _R_NS)
        part = shape.part.related_part(rid)
        from lxml import etree
        parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
        root = etree.fromstring(part.blob, parser=parser)
    except Exception:
        return ""
    lines = []
    for pt in root.iter("{%s}pt" % _DGM_NS):
        if (pt.get("type") or "node") in ("pres", "parTrans", "sibTrans", "doc"):
            continue
        text = "".join(t.text or "" for t in pt.iter("{%s}t" % _A_NS)).strip()
        if text:
            lines.append(text)
    return "\n".join(lines)


def _graphic_uri(el) -> str:
    graphic = el.find(qn("a:graphic"))
    data = graphic.find(qn("a:graphicData")) if graphic is not None else None
    return (data.get("uri") or "") if data is not None else ""


# ---------------------------------------------------------------------------
# 도형 순회
# ---------------------------------------------------------------------------

def _children(shapes) -> Iterator[Any]:
    """slide.shapes · group.shapes 의 도형. mc:AlternateContent 안 도형(Fallback 우선)도 냅니다."""
    tree = getattr(shapes, "_spTree", None)
    factory = getattr(shapes, "_shape_factory", None)
    if tree is None or factory is None:
        yield from shapes
        return
    for child in tree.iterchildren():
        tag = _local(child.tag)
        if tag in _SHAPE_TAGS:
            yield factory(child)
        elif tag == "AlternateContent":
            branch = child.find("{%s}Fallback" % _MC_NS)
            if branch is None or not any(_local(x.tag) in _SHAPE_TAGS for x in branch):
                branch = child.find("{%s}Choice" % _MC_NS)
            for inner in (branch if branch is not None else []):
                if _local(inner.tag) in _SHAPE_TAGS:
                    try:
                        yield factory(inner)
                    except Exception as e:
                        logger.warning("Skipped alternate content shape: %s", e)


def _position(shape) -> Tuple[Position, bool]:
    try:
        values = (shape.left, shape.top, shape.width, shape.height)
    except Exception:
        values = (None, None, None, None)
    if any(v is None for v in values):
        return (0, 0, 0, 0), False
    return tuple(int(v) for v in values), True  # type: ignore[return-value]


def _rotate(point: Tuple[float, float], center: Tuple[float, float], degrees: float) -> Tuple[float, float]:
    if not degrees:
        return point
    rad = math.radians(degrees)
    x, y = point[0] - center[0], point[1] - center[1]
    return (center[0] + x * math.cos(rad) - y * math.sin(rad), center[1] + x * math.sin(rad) + y * math.cos(rad))


class LayoutBuilder:
    """Presentation → 레이아웃 IR(dict)."""

    def __init__(self, image_processor=None, chart_reader: Optional[Callable[[Any], Dict[str, Any]]] = None,
                 options: Optional[Dict[str, Any]] = None, processed_images: Optional[Set[str]] = None) -> None:
        self.image_processor = image_processor
        self.chart_reader = chart_reader
        self.options = options or {}
        self.processed_images = processed_images if processed_images is not None else set()
        self.rules = RuleConfig.from_options(self.options.get("layout_rules"))
        self.blobs: Dict[str, bytes] = {}

    # 문서 ------------------------------------------------------------------
    def build(self, prs, file_name: Optional[str] = None) -> Dict[str, Any]:
        width, height = int(prs.slide_width or 0), int(prs.slide_height or 0)
        include_hidden = self.options.get("include_hidden_slides", True)
        slides: List[Dict[str, Any]] = []
        skipped = 0
        from xgen_doc2chunk.core.processor.ppt_handler import is_hidden_slide
        for index, slide in enumerate(prs.slides, 1):
            hidden = bool(is_hidden_slide(slide))
            if hidden and not include_hidden:
                skipped += 1
                continue
            data = self._slide(slide, index, hidden)
            apply_slide_rules(data, width, height, self.rules)
            if self.options.get("compose_figures"):
                compose_figures(data, self.blobs, self.image_processor, self.processed_images)
            slides.append(data)
        doc: Dict[str, Any] = {
            "format": LAYOUT_FORMAT, "version": LAYOUT_VERSION, "unit": "emu",
            "file_name": file_name, "slide_width": width, "slide_height": height,
            "slide_count": len(prs.slides), "hidden_slides_skipped": skipped, "slides": slides,
        }
        doc["links"] = link_slides(slides)
        doc["stats"] = document_stats(slides)
        return doc

    # 슬라이드 --------------------------------------------------------------
    def _slide(self, slide, number: int, hidden: bool) -> Dict[str, Any]:
        data: Dict[str, Any] = {"number": number, "hidden": hidden, "elements": [], "warnings": []}
        try:
            data["layout"] = slide.slide_layout.name
        except Exception:
            data["layout"] = None
        self._counter = 0
        self._walk(slide.shapes, data, _ppt_shape._identity, [], 0)
        notes = extract_slide_notes(slide)
        if notes:
            data["notes"] = notes
        return data

    def _walk(self, shapes, data, to_slide, group_path: List[str], depth: int) -> None:
        try:
            children = list(_children(shapes))
        except Exception as e:
            logger.warning("Error reading shapes on slide %s: %s", data["number"], e)
            data["warnings"].append({"code": "shape_error", "level": "warning", "slide": data["number"],
                                     "element": group_path[-1] if group_path else None,
                                     "detail": {"error": type(e).__name__}})
            return
        for shape in children:
            try:
                element = self._element(shape, data, to_slide, group_path, depth)
            except Exception as e:
                logger.warning("Error reading shape on slide %s: %s", data["number"], e)
                data["warnings"].append({"code": "shape_error", "level": "warning", "slide": data["number"],
                                         "element": None, "detail": {"error": type(e).__name__,
                                                                     "shape_id": getattr(shape, "shape_id", None)}})
                continue
            if element is not None and element["kind"] == "group":
                if depth + 1 > _ppt_shape.MAX_GROUP_DEPTH:
                    data["warnings"].append({"code": "group_too_deep", "level": "warning",
                                             "slide": data["number"], "element": element["id"]})
                    continue
                transform = _ppt_shape._group_child_transform(shape)
                child_to_slide = (lambda t, parent: (lambda pos: parent(t(pos))))(transform, to_slide)
                before = len(data["elements"])
                self._walk(shape.shapes, data, child_to_slide, group_path + [element["id"]], depth + 1)
                element["children"] = [e["id"] for e in data["elements"][before:] if e.get("parent") == element["id"]]

    def _next_id(self, number: int) -> str:
        self._counter += 1
        return f"{number}-e{self._counter}"

    def _element(self, shape, data, to_slide, group_path: List[str], depth: int) -> Optional[Dict[str, Any]]:
        el = shape._element
        tag = _local(el.tag)
        local_pos, positioned = _position(shape)
        left, top, w, h = to_slide(local_pos)
        e: Dict[str, Any] = {
            "id": self._next_id(data["number"]), "shape_id": getattr(shape, "shape_id", None),
            "name": (getattr(shape, "name", "") or "")[:120], "kind": "other",
            "bbox": [left, top, w, h], "z": self._counter - 1, "depth": depth,
            "group_path": list(group_path),
        }
        if group_path:
            e["parent"] = group_path[-1]
        if not positioned:
            e["no_position"] = True
        if _is_hidden_shape(el):
            e["hidden"] = True
        placeholder = _placeholder(el)
        if placeholder:
            e["placeholder"] = placeholder
        try:
            rotation = float(shape.rotation or 0.0)
        except Exception:
            rotation = 0.0
        if rotation:
            e["rotation"] = round(rotation, 2)
        xfrm = _xfrm(el)
        if xfrm is not None:
            if (xfrm.get("flipH") or "") in ("1", "true"):
                e["flip_h"] = True
            if (xfrm.get("flipV") or "") in ("1", "true"):
                e["flip_v"] = True
        geometry = _geometry(el)
        if geometry:
            e["geometry"] = geometry
        if tag in ("sp", "cxnSp", "pic", "grpSp"):
            fill, line = _fill(el), _line(el)
            if fill:
                e["fill"] = fill
            if line:
                e["line"] = line

        if tag == "grpSp":
            e["kind"] = "group"
        elif tag == "cxnSp" or (tag == "sp" and _is_line_geometry(geometry) and not _has_text(shape)):
            e["kind"] = "connector"
            e["connector"] = self._connector(el, local_pos, to_slide, rotation, e, "cxnSp" if tag == "cxnSp" else "line")
        elif tag == "pic":
            self._picture(shape, el, e, data)
        elif tag == "graphicFrame":
            self._graphic_frame(shape, el, e, data)
        elif tag == "contentPart":
            e["kind"] = "ink"
        elif tag == "sp":
            if _has_text(shape):
                e["kind"] = "text"
                e["text"] = _frame_text(shape.text_frame)
                e["paragraphs"] = _paragraphs(shape.text_frame)
            elif e.get("fill") == "picture" and self._fill_picture(shape, el, e, data):
                pass
            elif placeholder and e.get("fill") in (None, "none") and not e.get("line"):
                e["kind"] = "empty_placeholder"
            else:
                e["kind"] = "shape"
        data["elements"].append(e)
        return e

    # 종류별 ---------------------------------------------------------------
    def _connector(self, el, local_pos: Position, to_slide, rotation: float, e: Dict[str, Any],
                   source_kind: str) -> Dict[str, Any]:
        left, top, w, h = local_pos
        x0, x1 = (left + w, left) if e.get("flip_h") else (left, left + w)
        y0, y1 = (top + h, top) if e.get("flip_v") else (top, top + h)
        center = (left + w / 2.0, top + h / 2.0)
        points = []
        for p in ((x0, y0), (x1, y1)):
            px, py = _rotate(p, center, rotation)
            tx, ty, _, _ = to_slide((int(round(px)), int(round(py)), 0, 0))
            points.append([tx, ty])
        head, tail = _arrowheads(el)
        info: Dict[str, Any] = {"source_kind": source_kind, "begin": points[0], "end": points[1],
                                "head": head, "tail": tail}
        nv = el.find(qn("p:nvCxnSpPr"))
        c_nv = nv.find(qn("p:cNvCxnSpPr")) if nv is not None else None
        for name, key in (("a:stCxn", "begin_ref"), ("a:endCxn", "end_ref")):
            ref = c_nv.find(qn(name)) if c_nv is not None else None
            if ref is None:
                continue
            try:
                info[key] = {"shape_id": int(ref.get("id")), "idx": int(ref.get("idx") or 0)}
            except (TypeError, ValueError):
                continue
        return info

    def _image(self, blob: bytes, ext: Optional[str], source: str) -> Dict[str, Any]:
        info: Dict[str, Any] = {"source": source, "bytes": len(blob)}
        if not blob:
            return info
        digest = hashlib.sha256(blob).hexdigest()
        info["sha256"] = digest
        if ext and _NAME.fullmatch(ext):
            info["format"] = ext.lower()
        try:
            from PIL import Image
            with Image.open(io.BytesIO(blob)) as im:
                info["width_px"], info["height_px"] = int(im.size[0]), int(im.size[1])
        except Exception:
            pass
        if self.image_processor is not None:
            try:
                tag = self.image_processor.save_image(blob, processed_images=self.processed_images)
            except Exception as e:
                logger.warning("Image save failed: %s", e)
                tag = None
            if tag:
                info["tag"] = tag
        self.blobs.setdefault(digest, blob)
        return info

    def _picture(self, shape, el, e: Dict[str, Any], data) -> None:
        nv = _nv_pr(el)
        is_media = nv is not None and any(_local(c.tag) in ("videoFile", "audioFile", "quickTimeFile")
                                          for c in nv)
        e["kind"] = "media" if is_media else "picture"
        try:
            image = shape.image
            blob, ext = image.blob, image.ext
        except Exception:
            blob, ext = b"", None
        e["image"] = self._image(blob, ext, "pic")
        crop = {}
        for side, attr in (("left", "crop_left"), ("top", "crop_top"), ("right", "crop_right"), ("bottom", "crop_bottom")):
            try:
                value = float(getattr(shape, attr) or 0.0)
            except Exception:
                value = 0.0
            if value:
                crop[side] = round(value, 4)
        if crop:
            e["image"]["crop"] = crop

    def _fill_picture(self, shape, el, e: Dict[str, Any], data) -> bool:
        sp_pr = _sp_pr(el)
        blip = None
        if sp_pr is not None:
            blip_fill = sp_pr.find(qn("a:blipFill"))
            blip = blip_fill.find(qn("a:blip")) if blip_fill is not None else None
        rid = blip.get(qn("r:embed")) if blip is not None else None
        if not rid:
            return False
        try:
            part = shape.part.related_part(rid)
            blob = part.blob
            ext = (part.partname.ext if hasattr(part, "partname") else None)
        except Exception:
            return False
        e["kind"] = "picture"
        e["image"] = self._image(blob, ext, "fill")
        return True

    def _graphic_frame(self, shape, el, e: Dict[str, Any], data) -> None:
        uri = _graphic_uri(el)
        if getattr(shape, "has_table", False):
            e["kind"] = "table"
            e["table"] = _table_info(shape.table, bool(self.options.get("cell_fill")))
        elif getattr(shape, "has_chart", False):
            e["kind"] = "chart"
            chart: Dict[str, Any] = {}
            if self.chart_reader is not None:
                try:
                    chart = self.chart_reader(shape.chart) or {}
                except Exception as err:
                    logger.warning("Chart read failed: %s", err)
            e["chart"] = chart
            if chart.get("text"):
                e["text"] = chart["text"]
        elif uri.endswith("/diagram"):
            e["kind"] = "diagram"
            e["text"] = _diagram_text(shape)
        elif uri.endswith("/ole"):
            e["kind"] = "ole"
            prog_id = None
            try:
                prog_id = shape.ole_format.prog_id
            except Exception:
                pass
            e["ole"] = {"prog_id": prog_id if prog_id and re.fullmatch(r"[\w.\- ]{1,60}", prog_id) else None}
        else:
            e["kind"] = "other"


def _is_line_geometry(geometry: Optional[str]) -> bool:
    return bool(geometry) and (geometry in ("line", "straightConnector1") or "Connector" in geometry)


def _has_text(shape) -> bool:
    try:
        return bool(shape.has_text_frame and (shape.text_frame.text or "").strip())
    except Exception:
        return False


# ---------------------------------------------------------------------------
# 집계
# ---------------------------------------------------------------------------

def document_stats(slides: List[Dict[str, Any]]) -> Dict[str, Any]:
    total: Dict[str, Any] = {"slides": len(slides), "by_kind": {}}
    for slide in slides:
        for key, value in (slide.get("stats") or {}).items():
            if key == "by_kind":
                for kind, count in value.items():
                    total["by_kind"][kind] = total["by_kind"].get(kind, 0) + count
            elif key == "max_group_depth":
                total[key] = max(total.get(key, 0), value)
            elif isinstance(value, (int, float)):
                total[key] = total.get(key, 0) + value
    total["by_kind"] = dict(sorted(total["by_kind"].items()))
    codes: Dict[str, int] = {}
    for slide in slides:
        for w in slide.get("warnings") or []:
            codes[w["code"]] = codes.get(w["code"], 0) + 1
    total["warning_codes"] = dict(sorted(codes.items()))
    return total


# ---------------------------------------------------------------------------
# 그림 조각 합성 (선택)
# ---------------------------------------------------------------------------

def compose_figures(slide: Dict[str, Any], blobs: Dict[str, bytes], image_processor,
                    processed_images: Optional[Set[str]] = None, max_side: int = 2048) -> None:
    """조각 여러 개인 그림과 윤곽 표시가 있는 그림을 한 장으로 합성해 figure["composite"] 에 둡니다.

    조각은 bbox 위치에 붙이고 윤곽 상자(marks)는 그 선 색으로 그립니다. 글자는 그리지 않습니다
    (글꼴 의존). 열 수 없는 조각(EMF 등)이 있으면 그 그림은 합성하지 않습니다.
    """
    if image_processor is None:
        return
    try:
        from PIL import Image, ImageDraw
    except Exception:
        return
    by_id = {e["id"]: e for e in slide.get("elements") or []}
    for fig in slide.get("figures") or []:
        if fig.get("background") or (len(fig["members"]) < 2 and not fig.get("marks")):
            continue
        fl, ft, fw, fh = fig["bbox"]
        if fw <= 0 or fh <= 0:
            continue
        pieces = []
        density = 0.0
        for mid in fig["members"]:
            m = by_id[mid]
            image = m.get("image") or {}
            blob = blobs.get(image.get("sha256") or "")
            if not blob or not image.get("width_px") or m["bbox"][2] <= 0:
                pieces = []
                break
            pieces.append((m, blob))
            density = max(density, image["width_px"] / float(m["bbox"][2]))
        if not pieces:
            continue
        scale = min(density, max_side / float(max(fw, fh)))
        size = (max(1, int(round(fw * scale))), max(1, int(round(fh * scale))))
        try:
            canvas = Image.new("RGB", size, "white")
            for m, blob in sorted(pieces, key=lambda x: x[0]["z"]):
                l, t, w, h = m["bbox"]
                with Image.open(io.BytesIO(blob)) as im:
                    piece = im.convert("RGBA")
                    crop = (m.get("image") or {}).get("crop") or {}
                    if crop:
                        pw, ph = piece.size
                        box = (int(pw * crop.get("left", 0)), int(ph * crop.get("top", 0)),
                               int(pw * (1 - crop.get("right", 0))), int(ph * (1 - crop.get("bottom", 0))))
                        if box[2] > box[0] and box[3] > box[1]:
                            piece = piece.crop(box)
                    target = (max(1, int(round(w * scale))), max(1, int(round(h * scale))))
                    piece = piece.resize(target)
                    canvas.paste(piece, (int(round((l - fl) * scale)), int(round((t - ft) * scale))), piece)
            draw = ImageDraw.Draw(canvas)
            for sid in fig.get("marks") or []:
                s = by_id[sid]
                r = rect_of(s)
                color = ((s.get("line") or {}).get("color") or "")
                rgb = tuple(int(color[i:i + 2], 16) for i in (1, 3, 5)) if _HEX.fullmatch(color[1:]) and color.startswith("#") else (255, 0, 0)
                width = max(2, int(round(((s.get("line") or {}).get("width") or 19050) * scale)))
                draw.rectangle([(r[0] - fl) * scale, (r[1] - ft) * scale, (r[2] - fl) * scale, (r[3] - ft) * scale],
                               outline=rgb, width=width)
            out = io.BytesIO()
            canvas.save(out, format="PNG")
            data = out.getvalue()
            tag = image_processor.save_image(data, processed_images=processed_images)
        except Exception as e:
            logger.warning("Figure composition failed on slide %s: %s", slide.get("number"), e)
            continue
        if tag:
            fig["composite"] = {"tag": tag, "width_px": size[0], "height_px": size[1],
                                "sha256": hashlib.sha256(data).hexdigest()}


# ---------------------------------------------------------------------------
# 레이아웃 글 (선택: config["presentation"]["layout_text"])
# ---------------------------------------------------------------------------

def _piece_region(figure_bbox: Sequence[float], piece_bbox: Sequence[float]) -> str:
    fx, fy, fw, fh = figure_bbox
    px, py, pw, ph = piece_bbox

    def frac(value: float, origin: float, size: float) -> float:
        return min(max((value - origin) / size, 0.0), 1.0) if size > 0 else 0.0

    x0, y0 = frac(px, fx, fw), frac(py, fy, fh)
    x1, y1 = frac(px + max(pw, 0), fx, fw), frac(py + max(ph, 0), fy, fh)
    if x0 <= 0.01 and y0 <= 0.01 and x1 >= 0.99 and y1 >= 0.99:
        return ""  # 묶음 전체를 덮는 조각(큰 그림 위에 작은 그림을 얹은 경우)은 묶음 이름으로 충분
    return f"piece ({x0:.2f},{y0:.2f})-({x1:.2f},{y1:.2f})"


def _point_at(frame: Sequence[float], box: Sequence[float], at: Sequence[float]) -> str:
    """box 안 비율 위치 at 을 frame(묶음 또는 그 요소) 안 비율 좌표로 적는다."""
    fx, fy, fw, fh = frame
    px, py, pw, ph = box

    def frac(value: float, origin: float, size: float) -> float:
        return min(max((value - origin) / size, 0.0), 1.0) if size > 0 else 0.0

    x = frac(px + at[0] * max(pw, 0), fx, fw)
    y = frac(py + at[1] * max(ph, 0), fy, fh)
    return f"at ({x:.2f},{y:.2f})"


def _describe(slide: Dict[str, Any], key: Optional[str], at: Optional[Sequence[float]] = None) -> str:
    """관계 끝의 이름. at 은 화살표가 그 요소(그림) 안에서 가리키는 곳의 비율 위치."""
    if not key:
        return "?"
    by_id = {e["id"]: e for e in slide.get("elements") or []}
    e = by_id.get(key)
    if e is None:
        return key
    if at is not None and not e.get("bbox"):
        at = None
    if e.get("text"):
        return first_line(e["text"], 60)
    if at is None and e.get("inner_text") and by_id.get(e["inner_text"], {}).get("text"):
        return first_line(by_id[e["inner_text"]]["text"], 60)
    if e.get("figure"):
        fig = next((f for f in slide.get("figures") or [] if f["id"] == e["figure"]), None)
        if fig and fig.get("caption") and by_id.get(fig["caption"], {}).get("text"):
            name = first_line(by_id[fig["caption"]]["text"], 60)
        else:
            name = f"figure {e['figure']}"
        if at is not None:
            # 그림 속 한 곳을 가리키면 묶음 전체 안 비율 좌표로 그 곳을 밝힌다.
            return name + " " + _point_at((fig or {}).get("bbox") or e["bbox"], e["bbox"], at)
        # 여러 조각으로 된 묶음이면 어느 조각인지 묶음 안 비율 좌표로 밝힌다
        # (조각끼리 이은 화살표가 'figure X -> figure X' 로 보이지 않게).
        if fig and len(fig.get("members") or []) > 1 and fig.get("bbox") and e.get("bbox"):
            piece = _piece_region(fig["bbox"], e["bbox"])
            if piece:
                name += " " + piece
        return name
    if e.get("caption") and by_id.get(e["caption"], {}).get("text"):
        name = first_line(by_id[e["caption"]]["text"], 60)
    else:
        name = f"{e['kind']} {e['id']}"
    return name + (" " + _point_at(e["bbox"], e["bbox"], at) if at is not None else "")


def _grid_html(slide: Dict[str, Any], grid: Dict[str, Any]) -> str:
    import html as _html
    by_id = {e["id"]: e for e in slide.get("elements") or []}
    rows = []
    for row in grid["cells"]:
        cells = "".join(
            "<td>" + _html.escape((by_id[x].get("text") or "").strip()).replace("\n", "<br>") + "</td>" if x else "<td></td>"
            for x in row)
        rows.append(f"<tr>{cells}</tr>")
    return "<table data-layout='grid'>" + "".join(rows) + "</table>"


def render_slide_text(slide: Dict[str, Any]) -> str:
    """규칙 결과를 읽기 순서대로 글로 냅니다(슬라이드 태그 · 메타데이터 제외)."""
    by_id = {e["id"]: e for e in slide.get("elements") or []}
    figures = {f["id"]: f for f in slide.get("figures") or []}
    grids = {g["id"]: g for g in slide.get("grids") or []}
    out: List[str] = []
    emitted: Set[str] = set()

    def caption_of(target: Dict[str, Any]) -> None:
        cid = target.get("caption")
        if cid and by_id.get(cid, {}).get("text"):
            out.append(f"[Caption] {by_id[cid]['text'].strip()}")
            emitted.add(cid)

    for key in slide.get("reading_order") or []:
        if key in figures:
            fig = figures[key]
            emitted.update(fig["members"])
            emitted.update(fig.get("labels") or [])
            emitted.update(fig.get("marks") or [])
            n = len(fig["members"])
            out.append(f"[Figure {fig['id']}" + (f" · {n} pieces]" if n > 1 else "]"))
            composite = fig.get("composite")
            if composite and composite.get("tag"):
                out.append(composite["tag"])
            else:
                for mid in fig["members"]:
                    tag = (by_id[mid].get("image") or {}).get("tag")
                    if tag:
                        out.append(tag)
            for lid in fig.get("labels") or []:
                text = (by_id[lid].get("text") or "").strip()
                if text:
                    out.append(f"[Figure Label] {text}")
            for sid in fig.get("marks") or []:
                rel = next((r for r in slide.get("relations") or [] if r["type"] == "marks" and r["source"] == sid), None)
                if rel:
                    x0, y0, x1, y1 = rel["region"]
                    color = rel.get("color") or ""
                    out.append(f"[Figure Mark] region ({x0:.2f},{y0:.2f})-({x1:.2f},{y1:.2f}) {color}".rstrip())
            caption_of(fig)
            continue
        if key in grids:
            emitted.update(x for row in grids[key].get("cells") or [] for x in row if x)
            out.append(_grid_html(slide, grids[key]))
            caption_of(grids[key])
            continue
        e = by_id.get(key)
        if e is None:
            continue
        emitted.add(e["id"])
        kind = e["kind"]
        if kind == "text":
            text = (e.get("text") or "").strip()
            heading = e.get("heading")
            if heading and text:
                lines = text.splitlines()
                out.append("#" * min(heading["level"] + 1, 6) + " " + lines[0].strip())
                rest = "\n".join(lines[1:]).strip()
                if rest:
                    out.append(rest)
            elif text:
                out.append(text)
        elif kind == "table":
            info = e.get("table") or {}
            if info.get("continues"):
                out.append(f"[Table continues from {info['continues']}]")
            out.append(info.get("html") or "")
            for x in slide.get("elements") or []:
                if x.get("annotates") == e["id"] and (x.get("text") or "").strip():
                    rel = next((r for r in slide.get("relations") or [] if r["type"] == "annotates" and r["source"] == x["id"]), {})
                    cell = rel.get("cell")
                    where = f" r{cell[0] + 1}c{cell[1] + 1}" if cell else ""
                    out.append(f"[Table Note{where}] {x['text'].strip()}")
                    emitted.add(x["id"])
            caption_of(e)
        elif kind == "chart":
            if e.get("text"):
                out.append(e["text"].strip())
            caption_of(e)
        elif kind == "diagram":
            if (e.get("text") or "").strip():
                out.append("[Diagram]\n" + e["text"].strip())
            caption_of(e)
        elif kind == "ole":
            prog = (e.get("ole") or {}).get("prog_id") or "object"
            out.append(f"[Embedded Object: {prog}]")
        elif kind == "media":
            tag = (e.get("image") or {}).get("tag")
            out.append("[Media]" + (f" {tag}" if tag else ""))

    for rel in slide.get("relations") or []:
        if rel["type"] != "arrow" or not (rel.get("source") or rel.get("target")):
            continue
        arrow = "<->" if rel.get("bidirectional") else ("->" if rel.get("directed") else "--")
        inferred = bool({"nearest", "inside", "block_arrow"} & {rel.get("source_method"), rel.get("target_method")})
        line = (f"[Arrow] {_describe(slide, rel.get('source'), rel.get('source_at'))} {arrow} "
                f"{_describe(slide, rel.get('target'), rel.get('target_at'))}")
        if rel.get("label"):
            line += f" ({rel['label']})"
        if not (rel.get("source") and rel.get("target")):
            line += " [unresolved]"  # 한쪽 끝을 찾지 못함(추정 아님)
        elif inferred:
            line += f" [inferred {rel.get('confidence', 0):.2f}]"
        out.append(line)
    for entry in slide.get("legend") or []:
        out.append(f"[Legend] {entry['color']} = {entry['label']}")

    # 규칙이 어느 묶음에도 넣지 않은 글 · 그림은 버리지 않고 z 순서로 끝에 붙입니다.
    for e in slide.get("elements") or []:
        if e["id"] in emitted or e.get("hidden"):
            continue
        text = (e.get("text") or "").strip() if e["kind"] in ("text", "shape", "other") else ""
        tag = (e.get("image") or {}).get("tag") if e["kind"] == "picture" else None
        if text:
            out.append(text)
        if tag:
            out.append(tag)

    body = "\n\n".join(x for x in out if x)
    return body


def render_layout_text(layout: Dict[str, Any], create_slide_tag: Callable[[int], str],
                       metadata_text: str = "") -> str:
    """레이아웃 IR 전체를 글로 냅니다. 슬라이드 태그 · 빈 슬라이드 · 노트 형식은 기존과 같습니다."""
    parts: List[str] = []
    if metadata_text:
        parts.append(metadata_text)
        parts.append("")
    for slide in layout.get("slides") or []:
        parts.append(f"\n{create_slide_tag(slide['number'])}\n")
        body = render_slide_text(slide)
        parts.append(body + "\n" if body.strip() else "[Empty Slide]\n")
        if slide.get("notes"):
            parts.append(f"\n[Slide Notes]\n{slide['notes']}\n")
    return "".join(parts)


__all__ = [
    "LAYOUT_FORMAT", "LAYOUT_VERSION", "LayoutBuilder", "compose_figures", "document_stats",
    "render_layout_text", "render_slide_text", "CONTENT_KINDS",
]
