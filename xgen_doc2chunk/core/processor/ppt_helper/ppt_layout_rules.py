# xgen_doc2chunk/core/processor/ppt_helper/ppt_layout_rules.py
"""
레이아웃 IR 규칙 — 요소(dict) 목록 위에서 관계 · 묶음 · 섹션 · 읽기 순서를 계산합니다.

ppt_layout.build_layout 이 슬라이드마다 만든 요소 목록을 받습니다. python-pptx 에 기대지
않으므로 요소 dict 만으로 시험할 수 있습니다.

- 길이 단위는 EMU(1in = 914400) 입니다.
- 판단 기준값은 RuleConfig 에 모았습니다. 정답셋 없이 정한 일반값이라 결과마다 규칙
  이름(method · rule)과 신뢰도(confidence)를 남겨, 쓰는 쪽이 거르거나 기준을 바꿀 수 있습니다.
"""
from __future__ import annotations

import math
import re
from collections import Counter
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

EMU_PER_INCH = 914400
Rect = Tuple[float, float, float, float]  # left, top, right, bottom

CONTENT_KINDS = frozenset({"text", "picture", "table", "chart", "diagram", "ole", "media"})
NODE_KINDS = CONTENT_KINDS | {"shape"}
TITLE_PLACEHOLDERS = frozenset({"title", "ctrTitle"})
NON_COLOR_FILLS = frozenset({"none", "gradient", "picture", "pattern", "group"})
DEFAULT_TEXT_COLORS = frozenset({"tx1", "dk1", "bg1", "lt1", "#000000", "#FFFFFF"})


def _inch(value: float) -> int:
    return int(round(value * EMU_PER_INCH))


# (이름, 정규식, 단계(None 이면 번호의 점 개수로), 방식)
# 방식 "always": 첫 문단이 맞으면 제목. "short": 첫 문단이 짧고, 같은 요소의 다른 문단이
# 같은 모양이 아닐 때만(여러 문단이 같은 모양이면 목록으로 봄).
DEFAULT_SECTION_PATTERNS: Tuple[Tuple[str, str, Optional[int], str], ...] = (
    ("bracket", r"^\s*【\s*(?P<title>[^】]{1,80}?)\s*】", 1, "always"),
    ("square", r"^\s*\[\s*(?P<title>[^\[\]]{1,60}?)\s*\]\s*$", 1, "short"),
    ("roman", r"^\s*(?P<num>[IVX]{1,4})[.)]\s+(?P<title>\S.{0,78})$", 1, "short"),
    ("number", r"^\s*(?P<num>\d{1,2}(?:\.\d{1,2}){1,3}|\d{1,2}[.)])\s+(?P<title>\S.{0,78})$", None, "short"),
    ("hangul", r"^\s*(?P<num>[가나다라마바사아자차카타파하])[.)]\s+(?P<title>\S.{0,78})$", 2, "short"),
    ("dash_dot", r"^\s*-\s?\.\s*(?P<title>\S.{0,78})$", 2, "short"),
    ("symbol", r"^\s*[■□▶▷◆◇●◎]\s*(?P<title>\S.{0,78})$", 2, "short"),
)

CAPTION_RX = re.compile(
    r"^\s*(?:<\s*)?(?:그림|표|사진|도표|차트|Fig(?:ure)?\.?|Table|Chart|Photo|Image)\s*[\d.\-:)]?",
    re.IGNORECASE,
)
KV_RX = re.compile(r"^\s*(?P<key>[^:：\n]{1,30}?)\s*[:：]\s*(?P<value>\S.{0,200})$")
BRACKET_PAIRS = {"[": "]", "［": "］", "【": "】", "(": ")", "（": "）", "<": ">", "〈": "〉", "《": "》"}


def unwrap_brackets(text: str) -> str:
    """글 전체를 감싼 괄호 한 쌍을 벗긴다: '[작성자: 홍길동]' → '작성자: 홍길동'.

    여는 괄호의 짝이 맨 끝 글자일 때만 벗긴다 — '(a) 값: (b)' 처럼 따로 닫히는 괄호는 그대로 둔다.
    """
    s = (text or "").strip()
    if len(s) < 2 or BRACKET_PAIRS.get(s[0]) != s[-1]:
        return text
    depth = 0
    for i, ch in enumerate(s):
        if ch == s[0]:
            depth += 1
        elif ch == s[-1]:
            depth -= 1
            if depth == 0 and i != len(s) - 1:
                return text
    return s[1:-1].strip()


DATE_RX = re.compile(r"^\s*(?P<a>\d{2,4})\s*(?P<s>[./-])\s*(?P<b>\d{1,2})\s*(?P=s)\s*(?P<c>\d{1,2})(?!\d)")


def looks_like_date(text: str) -> bool:
    """'2024. 10. 15' · '24.01.15' · '2024-01-05' 처럼 날짜로 시작하면 참.

    네 자리 연도, 점 뒤 공백, 0 으로 채운 두 자리('01' · '00') 중 하나가 있을 때만 날짜로 본다 —
    '1.2.3 개요' · '13.1.2 절' · '1.0.1 판' 같은 절 번호는 날짜가 아니다.
    """
    m = DATE_RX.match(text or "")
    if not m:
        return False
    parts = (m.group("a"), m.group("b"), m.group("c"))
    return (len(parts[0]) >= 3 or " " in m.group(0).strip()
            or any(len(x) == 2 and x.startswith("0") for x in parts))


CONTINUED_RX = re.compile(
    r"\s*[\(（\[]?\s*(?:계속|continued|cont'?d\.?|cont\.)\s*[\)）\]]?\s*$", re.IGNORECASE
)

# 블록 화살표 모양 → 방향(dx, dy), 양방향 여부
_BLOCK_ARROWS: Dict[str, Tuple[int, int, bool]] = {
    "rightArrow": (1, 0, False), "leftArrow": (-1, 0, False),
    "upArrow": (0, -1, False), "downArrow": (0, 1, False),
    "notchedRightArrow": (1, 0, False), "stripedRightArrow": (1, 0, False),
    "curvedRightArrow": (1, 0, False), "curvedLeftArrow": (-1, 0, False),
    "curvedUpArrow": (0, -1, False), "curvedDownArrow": (0, 1, False),
    "leftRightArrow": (1, 0, True), "upDownArrow": (0, 1, True),
}


@dataclass
class RuleConfig:
    """규칙 기준값 (길이는 EMU)."""
    connector_snap: int = _inch(0.3)
    connector_inside_confidence: float = 0.5  # 화살표 끝이 감싼 그림 속 한 곳을 가리킬 때
    block_arrow_reach: int = _inch(1.0)
    figure_touch: int = _inch(0.05)
    figure_group_gap: int = _inch(0.3)
    table_group_gap: int = _inch(0.25)
    caption_gap: int = _inch(0.35)
    caption_max_chars: int = 150
    label_min_ratio: float = 0.5
    mark_min_ratio: float = 0.5
    annotate_min_ratio: float = 0.3
    contain_ratio: float = 0.8
    legend_swatch_max: int = _inch(0.5)
    legend_gap: int = _inch(0.4)
    background_ratio: float = 0.6
    small_image_px: int = 120
    fragment_warn: int = 3
    grid_min_cells: int = 6
    grid_min_filled: int = 5
    grid_min_fill: float = 0.6
    grid_max_chars: int = 80
    heading_max_chars: int = 80
    bold_heading_max_chars: int = 40
    section_patterns: Sequence[Tuple[str, str, Optional[int], str]] = ()

    @classmethod
    def from_options(cls, options: Optional[Dict[str, Any]]) -> "RuleConfig":
        """config["presentation"]["layout_rules"] 같은 dict 에서 아는 키만 받습니다."""
        cfg = cls()
        for key, value in (options or {}).items():
            if key == "section_patterns":
                cfg.section_patterns = tuple(_valid_patterns(value))
            elif key in cls.__dataclass_fields__ and key != "section_patterns":
                current = getattr(cfg, key)
                if isinstance(value, bool) or not isinstance(value, (int, float)) or value < 0:
                    continue
                setattr(cfg, key, type(current)(value))
        return cfg


def _valid_patterns(items: Any) -> List[Tuple[str, str, Optional[int], str]]:
    out = []
    for item in items or ():
        try:
            name, regex, level = item[0], item[1], item[2]
            re.compile(regex)
            level = int(level) if level is not None else None
        except Exception:
            continue
        out.append((str(name), str(regex), level, "short"))
    return out


# ---------------------------------------------------------------------------
# 기하
# ---------------------------------------------------------------------------

def rect_of(e: Dict[str, Any]) -> Rect:
    left, top, width, height = e["bbox"]
    return (left, top, left + max(width, 0), top + max(height, 0))


def bbox_of(r: Rect) -> List[int]:
    return [int(r[0]), int(r[1]), int(r[2] - r[0]), int(r[3] - r[1])]


def area(r: Rect) -> float:
    return max(0.0, r[2] - r[0]) * max(0.0, r[3] - r[1])


def intersection(a: Rect, b: Rect) -> float:
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return w * h if w > 0 and h > 0 else 0.0


def h_overlap(a: Rect, b: Rect) -> float:
    return max(0.0, min(a[2], b[2]) - max(a[0], b[0]))


def v_overlap(a: Rect, b: Rect) -> float:
    return max(0.0, min(a[3], b[3]) - max(a[1], b[1]))


def gap(a: Rect, b: Rect) -> float:
    """두 사각형 사이 거리 (닿거나 겹치면 0)."""
    dx = max(0.0, max(a[0], b[0]) - min(a[2], b[2]))
    dy = max(0.0, max(a[1], b[1]) - min(a[3], b[3]))
    return math.hypot(dx, dy)


def point_distance(p: Sequence[float], r: Rect) -> float:
    dx = max(r[0] - p[0], 0.0, p[0] - r[2])
    dy = max(r[1] - p[1], 0.0, p[1] - r[3])
    return math.hypot(dx, dy)


def contains_point(r: Rect, p: Sequence[float]) -> bool:
    return r[0] <= p[0] <= r[2] and r[1] <= p[1] <= r[3]


def inside_ratio(inner: Rect, outer: Rect) -> float:
    """inner 넓이 중 outer 안에 든 비율. 넓이가 0 이면 중심점 포함 여부."""
    a = area(inner)
    if a <= 0:
        center = ((inner[0] + inner[2]) / 2, (inner[1] + inner[3]) / 2)
        return 1.0 if contains_point(outer, center) else 0.0
    return intersection(inner, outer) / a


def union_rect(rects: Sequence[Rect]) -> Rect:
    return (min(r[0] for r in rects), min(r[1] for r in rects),
            max(r[2] for r in rects), max(r[3] for r in rects))


class _DSU:
    def __init__(self, n: int) -> None:
        self.parent = list(range(n))

    def find(self, x: int) -> int:
        while self.parent[x] != x:
            self.parent[x] = self.parent[self.parent[x]]
            x = self.parent[x]
        return x

    def union(self, a: int, b: int) -> None:
        ra, rb = self.find(a), self.find(b)
        if ra != rb:
            self.parent[max(ra, rb)] = min(ra, rb)

    def groups(self) -> List[List[int]]:
        out: Dict[int, List[int]] = {}
        for i in range(len(self.parent)):
            out.setdefault(self.find(i), []).append(i)
        return list(out.values())


def _innermost_group(e: Dict[str, Any]) -> Optional[str]:
    path = e.get("group_path") or []
    return path[-1] if path else None


def _paragraph_texts(e: Dict[str, Any]) -> List[str]:
    return [p.get("text", "").strip() for p in e.get("paragraphs") or [] if p.get("text", "").strip()]


def _max_font_size(e: Dict[str, Any]) -> float:
    sizes = [r.get("size") for p in e.get("paragraphs") or [] for r in p.get("runs") or [] if r.get("size")]
    return max(sizes) if sizes else 0.0


def _is_outline(e: Dict[str, Any]) -> bool:
    return e.get("fill") in (None, "none") and bool(e.get("line"))


def _fill_color(e: Dict[str, Any]) -> Optional[str]:
    fill = e.get("fill")
    if isinstance(fill, str) and fill not in NON_COLOR_FILLS:
        return fill
    return None


def first_line(text: Optional[str], limit: int = 60) -> str:
    line = (text or "").strip().splitlines()[0] if (text or "").strip() else ""
    line = line.strip()
    return line if len(line) <= limit else line[: limit - 1] + "…"


def table_cell_at(table_el: Dict[str, Any], point: Sequence[float]) -> Optional[List[int]]:
    """표 요소 안 점이 속한 셀(병합이면 시작 셀)의 [행, 열]."""
    info = table_el.get("table") or {}
    widths, heights = info.get("col_widths") or [], info.get("row_heights") or []
    if not widths or not heights:
        return None
    r = rect_of(table_el)
    sx = (r[2] - r[0]) / (sum(widths) or 1)
    sy = (r[3] - r[1]) / (sum(heights) or 1)
    col = row = None
    x = r[0]
    for i, w in enumerate(widths):
        if x <= point[0] <= x + w * sx:
            col = i
            break
        x += w * sx
    y = r[1]
    for i, h in enumerate(heights):
        if y <= point[1] <= y + h * sy:
            row = i
            break
        y += h * sy
    if row is None or col is None:
        return None
    for cell in info.get("cells") or []:
        if (cell["r"] <= row < cell["r"] + cell.get("rowspan", 1)
                and cell["c"] <= col < cell["c"] + cell.get("colspan", 1)):
            return [cell["r"], cell["c"]]
    return [row, col]


# ---------------------------------------------------------------------------
# 읽기 순서 (XY-cut)
# ---------------------------------------------------------------------------

def _shrunk(r: Rect, axis: int) -> Tuple[float, float]:
    lo, hi = (r[1], r[3]) if axis == 1 else (r[0], r[2])
    margin = min((hi - lo) * 0.1, _inch(0.05))
    return (lo + margin, max(lo + margin, hi - margin))


def _segments(blocks: List[Tuple[Rect, str]], axis: int) -> List[List[float]]:
    merged: List[List[float]] = []
    for lo, hi in sorted(_shrunk(r, axis) for r, _ in blocks):
        if merged and lo <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], hi)
        else:
            merged.append([lo, hi])
    return merged


def xy_cut(blocks: List[Tuple[Rect, str]]) -> List[str]:
    """재귀 XY-cut. 더 넓은 빈틈이 있는 축으로 자르고, 같으면 위→아래(행)를 먼저 자릅니다."""
    if len(blocks) <= 1:
        return [key for _, key in blocks]
    best = None
    for axis in (1, 0):
        segs = _segments(blocks, axis)
        if len(segs) > 1:
            widest = max(segs[i + 1][0] - segs[i][1] for i in range(len(segs) - 1))
            if best is None or widest > best[0]:
                best = (widest, axis, segs)
    if best is None:
        return [key for _, key in sorted(blocks, key=lambda b: (b[0][1], b[0][0]))]
    _, axis, segs = best
    out: List[str] = []
    for lo, hi in segs:
        part = [b for b in blocks if lo <= _shrunk(b[0], axis)[0] <= hi]
        out.extend(xy_cut(part))
    return out


# ---------------------------------------------------------------------------
# 슬라이드 규칙
# ---------------------------------------------------------------------------

class _SlideRules:
    def __init__(self, slide: Dict[str, Any], width: int, height: int, cfg: RuleConfig) -> None:
        self.slide = slide
        self.w = float(width or 1)
        self.h = float(height or 1)
        self.cfg = cfg
        self.prefix = f"{slide['number']}-"
        self.elements: List[Dict[str, Any]] = slide["elements"]
        self.by_id = {e["id"]: e for e in self.elements}
        self.relations: List[Dict[str, Any]] = []
        self.warnings: List[Dict[str, Any]] = slide.setdefault("warnings", [])
        self.figures: List[Dict[str, Any]] = []
        self.grids: List[Dict[str, Any]] = []
        self.headings: List[Dict[str, Any]] = []
        self.block_rect: Dict[str, Rect] = {}
        self.block_of: Dict[str, str] = {}
        self.order_index: Dict[str, int] = {}
        patterns = list(cfg.section_patterns) + list(DEFAULT_SECTION_PATTERNS)
        self.patterns = [(n, re.compile(rx), lvl, mode) for n, rx, lvl, mode in patterns]

    # 작은 도우미 ---------------------------------------------------------
    def kind(self, kind: str) -> List[Dict[str, Any]]:
        return [e for e in self.elements if e["kind"] == kind]

    def nodes(self) -> List[Dict[str, Any]]:
        return [e for e in self.elements if e["kind"] in NODE_KINDS and not e.get("background")]

    def warn(self, code: str, element: Optional[str], level: str = "info", **detail: Any) -> None:
        item = {"code": code, "level": level, "slide": self.slide["number"], "element": element}
        if detail:
            item["detail"] = detail
        self.warnings.append(item)

    def relate(self, rel: Dict[str, Any]) -> None:
        rel["id"] = f"{self.prefix}r{len(self.relations) + 1}"
        self.relations.append(rel)

    # 실행 ----------------------------------------------------------------
    def run(self) -> Dict[str, Any]:
        self._background()
        self._inner_text()
        self._connectors()
        self._block_arrows()
        self._picture_overlays()
        self._figures()
        self._table_annotations()
        self._table_groups()
        self._headings()
        self._grids()
        self._captions()
        self._reading_order()
        self._sections()
        self._legend()
        self._emphasis()
        self._fields()
        self._element_warnings()
        s = self.slide
        s["relations"] = self.relations
        s["figures"] = self.figures
        s["grids"] = self.grids
        s["stats"] = slide_stats(s)
        return s

    def _background(self) -> None:
        slide_area = self.w * self.h
        for e in self.elements:
            if e["kind"] in ("picture", "shape") and area(rect_of(e)) >= self.cfg.background_ratio * slide_area:
                e["background"] = True

    def _inner_text(self) -> None:
        texts = self.kind("text")
        for s in self.elements:
            if s["kind"] != "shape" or s.get("background"):
                continue
            rs, best = rect_of(s), None
            for t in texts:
                rt = rect_of(t)
                if inside_ratio(rt, rs) >= self.cfg.contain_ratio and (best is None or area(rt) > best[0]):
                    best = (area(rt), t["id"])
            if best:
                s["inner_text"] = best[1]

    # 화살표 ----------------------------------------------------------------
    def _connectors(self) -> None:
        by_shape: Dict[Any, Dict[str, Any]] = {}
        for e in self.elements:
            if e["kind"] not in ("connector", "group") and e.get("shape_id") is not None:
                by_shape.setdefault(e["shape_id"], e)
        nodes = self.nodes()
        node_by_id = {n["id"]: n for n in nodes}
        snap = self.cfg.connector_snap

        def resolve(ref, point, other, exclude, into_picture):
            """끝 하나를 (요소 id, 방법, 신뢰도, 그 요소 안 위치 비율 또는 None) 으로 정한다."""
            if ref and ref.get("shape_id") in by_shape:
                return by_shape[ref["shape_id"]]["id"], "bound", 1.0, None
            if point is None:
                return None, None, 0.0, None
            best = around = None
            for n in nodes:
                if n["id"] in exclude:
                    continue
                r = rect_of(n)
                if other is not None and contains_point(r, point) and contains_point(r, other):
                    # 선 전체를 감싼 틀은 이은 대상이 아니다. 다만 화살표를 감싼 것이 그림이면 화살표는
                    # 그림 속 한 곳을 가리키므로, 다른 후보가 없을 때 그 그림과 그 안의 위치로 잇는다.
                    if into_picture and n["kind"] == "picture" and (around is None or area(r) < area(rect_of(around))):
                        around = n
                    continue
                d = point_distance(point, r)
                if d > snap:
                    continue
                key = (d, area(r))
                if best is None or key < best[0]:
                    best = (key, n)
            if best is None:
                if around is None:
                    return None, None, 0.0, None
                r = rect_of(around)
                w, h = (r[2] - r[0]) or 1, (r[3] - r[1]) or 1
                at = [round((point[0] - r[0]) / w, 3), round((point[1] - r[1]) / h, 3)]
                return around["id"], "inside", self.cfg.connector_inside_confidence, at
            d = best[0][0]
            return best[1]["id"], "nearest", round(0.9 - 0.6 * (d / snap if snap else 1.0), 2), None

        for c in self.kind("connector"):
            info = c.get("connector") or {}
            p0, p1 = info.get("begin"), info.get("end")
            head, tail = info.get("head"), info.get("tail")
            rtype = "arrow" if (head or tail) else "line"
            into = rtype == "arrow"
            begin = resolve(info.get("begin_ref"), p0, p1, {c["id"]}, into)
            end = resolve(info.get("end_ref"), p1, p0, {c["id"]}, into)
            if into and begin[0] is not None and begin[0] == end[0] and begin[1] == end[1] == "nearest" \
                    and not (p0 is not None and p0 == p1):
                # 짧은 화살표는 양끝이 한 요소 근처로 잡힌다. 그 요소에서 먼 끝을 그 요소 없이 다시 찾고
                # (예: 그림 위 라벨에서 그림 속 한 곳을 가리키는 화살표), 없으면 아래에서 끝을 비운다.
                # 화살촉 없는 선(밑줄 · 구분선일 수 있음)은 그대로 둔다.
                shared = rect_of(node_by_id[begin[0]])
                skip = {c["id"], begin[0]}
                if point_distance(p1, shared) >= point_distance(p0, shared):
                    again = resolve(None, p1, p0, skip, into)
                    end = again if again[0] is not None else end
                else:
                    again = resolve(None, p0, p1, skip, into)
                    begin = again if again[0] is not None else begin
            src, tgt = (end, begin) if (head and not tail) else (begin, end)
            if rtype == "line" and src[0] is None and tgt[0] is None:
                continue
            if src[0] is not None and src[0] == tgt[0]:
                if p0 is not None and p0 == p1:
                    continue  # 길이 0 인 선: 이은 것이 없다
                # 양끝이 한 그림 안이면 그 그림 속 한 곳에서 다른 곳을 가리키는 화살표로 둔다.
                if "bound" not in (src[1], tgt[1]) and (src[1], tgt[1]) != ("inside", "inside"):
                    tgt = (None, None, 0.0, None)
            rel = {
                "type": rtype, "via": c["id"], "source": src[0], "target": tgt[0],
                "directed": bool(head) != bool(tail), "bidirectional": bool(head and tail),
                "source_method": src[1], "target_method": tgt[1],
                "confidence": round(min(src[2], tgt[2]), 2),
            }
            if src[3] is not None:
                rel["source_at"] = src[3]
            if tgt[3] is not None:
                rel["target_at"] = tgt[3]
            self.relate(rel)
            if rtype == "arrow":
                if src[0] is None or tgt[0] is None:
                    self.warn("connector_unresolved", c["id"], "warning")
                elif {"nearest", "inside"} & {src[1], tgt[1]}:
                    self.warn("connector_inferred", c["id"])

    def _block_arrows(self) -> None:
        nodes = self.nodes()
        reach = self.cfg.block_arrow_reach
        for a in self.elements:
            spec = _BLOCK_ARROWS.get(a.get("geometry") or "")
            if spec is None or a["kind"] not in ("shape", "text") or a.get("background"):
                continue
            dx, dy, both = spec
            if a.get("flip_h"):
                dx = -dx
            if a.get("flip_v"):
                dy = -dy
            for _ in range(int(round((a.get("rotation") or 0) / 90.0)) % 4):
                dx, dy = -dy, dx
            ra = rect_of(a)
            length = (ra[2] - ra[0]) if dx else (ra[3] - ra[1])
            ends = []
            for sign in (-1, 1):
                best = None
                for n in nodes:
                    if n["id"] == a["id"]:
                        continue
                    rn = rect_of(n)
                    if inside_ratio(ra, rn) >= 0.9:
                        continue
                    if dx:
                        if v_overlap(ra, rn) <= 0:
                            continue
                        dist = (rn[0] - ra[2]) if dx * sign > 0 else (ra[0] - rn[2])
                    else:
                        if h_overlap(ra, rn) <= 0:
                            continue
                        dist = (rn[1] - ra[3]) if dy * sign > 0 else (ra[1] - rn[3])
                    if dist < -0.25 * length or dist > reach:
                        continue
                    key = (max(dist, 0.0), area(rn))
                    if best is None or key < best[0]:
                        best = (key, n["id"])
                ends.append(best[1] if best else None)
            source, target = ends
            if source is None and target is None:
                continue
            rel = {
                "type": "arrow", "via": a["id"], "source": source, "target": target,
                "directed": not both, "bidirectional": both,
                "source_method": "block_arrow" if source else None,
                "target_method": "block_arrow" if target else None,
                "confidence": 0.6 if source and target else 0.0,
            }
            if a.get("text"):
                rel["label"] = first_line(a["text"])
            self.relate(rel)
            if source is None or target is None:
                self.warn("connector_unresolved", a["id"], "warning")

    # 그림 위 글 · 윤곽 상자 ---------------------------------------------------
    def _picture_overlays(self) -> None:
        all_pics = self.kind("picture")
        pics = [p for p in all_pics if not p.get("background")]
        for t in self.kind("text"):
            if t.get("background"):
                continue
            rt = rect_of(t)
            if any(intersection(rt, rect_of(p)) > 0 for p in all_pics):
                t["over_picture"] = True
            best = None
            for p in pics:
                ratio = inside_ratio(rt, rect_of(p))
                if ratio > 0 and (best is None or ratio > best[0]):
                    best = (ratio, p)
            if best is None:
                continue
            ratio, p = best
            if ratio >= self.cfg.label_min_ratio:
                t["label_of"] = p["id"]
                self.relate({"type": "label", "source": t["id"], "target": p["id"], "ratio": round(ratio, 3)})
            else:
                self.relate({"type": "overlaps", "source": t["id"], "target": p["id"], "ratio": round(ratio, 3)})
        for s in self.kind("shape"):
            if s.get("background") or not _is_outline(s):
                continue
            rs, best = rect_of(s), None
            for p in pics:
                ratio = inside_ratio(rs, rect_of(p))
                if ratio >= self.cfg.mark_min_ratio and (best is None or ratio > best[0]):
                    best = (ratio, p)
            if best is None:
                continue
            p = best[1]
            rp = rect_of(p)
            pw, ph = (rp[2] - rp[0]) or 1, (rp[3] - rp[1]) or 1
            region = [round(max(0.0, (rs[0] - rp[0]) / pw), 3), round(max(0.0, (rs[1] - rp[1]) / ph), 3),
                      round(min(1.0, (rs[2] - rp[0]) / pw), 3), round(min(1.0, (rs[3] - rp[1]) / ph), 3)]
            s["marks"] = p["id"]
            self.relate({"type": "marks", "source": s["id"], "target": p["id"], "region": region,
                         "color": (s.get("line") or {}).get("color"), "geometry": s.get("geometry")})

    def _figures(self) -> None:
        pics = [p for p in self.kind("picture") if not p.get("background")]
        rects = [rect_of(p) for p in pics]
        dsu = _DSU(len(pics))
        for i in range(len(pics)):
            for j in range(i + 1, len(pics)):
                g = gap(rects[i], rects[j])
                same_group = _innermost_group(pics[i]) and _innermost_group(pics[i]) == _innermost_group(pics[j])
                if g <= self.cfg.figure_touch or (same_group and g <= self.cfg.figure_group_gap):
                    dsu.union(i, j)
        comps = sorted(dsu.groups(), key=lambda idx: min((rects[i][1], rects[i][0]) for i in idx))
        figs: List[Dict[str, Any]] = []
        for idx in comps:
            members = sorted((pics[i] for i in idx), key=lambda p: (rect_of(p)[1], rect_of(p)[0]))
            figs.append({"members": members, "rect": union_rect([rect_of(m) for m in members])})
        for p in self.kind("picture"):
            if p.get("background"):
                figs.insert(0, {"members": [p], "rect": rect_of(p), "background": True})
        for n, f in enumerate(figs, 1):
            fid = f"{self.prefix}f{n}"
            ids = [m["id"] for m in f["members"]]
            fig = {
                "id": fid, "members": ids, "bbox": bbox_of(f["rect"]),
                "labels": [t["id"] for t in self.elements if t.get("label_of") in ids],
                "marks": [s["id"] for s in self.elements if s.get("marks") in ids],
            }
            if f.get("background"):
                fig["background"] = True
            for m in f["members"]:
                m["figure"] = fid
            if len(ids) >= self.cfg.fragment_warn:
                self.warn("image_fragmented", fid, pieces=len(ids))
            self.figures.append(fig)

    # 표 ----------------------------------------------------------------
    def _table_annotations(self) -> None:
        tables = self.kind("table")
        if not tables:
            return
        for e in self.elements:
            if e["kind"] not in ("text", "shape") or e.get("background") or e.get("label_of"):
                continue
            re_, best = rect_of(e), None
            for t in tables:
                ratio = inside_ratio(re_, rect_of(t))
                if ratio >= self.cfg.annotate_min_ratio and (best is None or ratio > best[0]):
                    best = (ratio, t)
            if best is None:
                continue
            t = best[1]
            center = ((re_[0] + re_[2]) / 2, (re_[1] + re_[3]) / 2)
            e["annotates"] = t["id"]
            self.relate({"type": "annotates", "source": e["id"], "target": t["id"],
                         "cell": table_cell_at(t, center), "ratio": round(best[0], 3)})

    def _table_groups(self) -> None:
        tables = self.kind("table")
        rects = [rect_of(t) for t in tables]
        dsu = _DSU(len(tables))
        for i in range(len(tables)):
            for j in range(i + 1, len(tables)):
                a, b = rects[i], rects[j]
                same_group = _innermost_group(tables[i]) and _innermost_group(tables[i]) == _innermost_group(tables[j])
                aligned = (h_overlap(a, b) >= 0.5 * min(a[2] - a[0], b[2] - b[0])
                           or v_overlap(a, b) >= 0.5 * min(a[3] - a[1], b[3] - b[1]))
                if same_group or (gap(a, b) <= self.cfg.table_group_gap and aligned):
                    dsu.union(i, j)
        groups = []
        for idx in dsu.groups():
            if len(idx) < 2:
                continue
            members = sorted((tables[i] for i in idx), key=lambda t: (rect_of(t)[1], rect_of(t)[0]))
            gid = f"{self.prefix}t{len(groups) + 1}"
            for t in members:
                t["table_group"] = gid
            groups.append({"id": gid, "tables": [t["id"] for t in members],
                           "bbox": bbox_of(union_rect([rect_of(t) for t in members]))})
        self.slide["table_groups"] = groups

    # 제목 · 섹션 ---------------------------------------------------------
    def _heading_texts(self) -> List[Dict[str, Any]]:
        return [t for t in self.kind("text")
                if not (t.get("background") or t.get("label_of") or t.get("annotates"))]

    def _diagram_texts(self) -> Set[str]:
        """순서도 · 도식의 노드 글: 양끝이 서로 다른 요소로 정해진 화살표의 끝(화살촉 없는 선은 양끝이
        연결점에 붙은 것만 — 밑줄 · 구분선이 근처 제목을 노드로 만들지 않게), 커넥터가 여럿인 그룹 안의 글."""
        by_id = {e["id"]: e for e in self.elements}
        nodes: Set[str] = set()
        for r in self.relations:
            if r["type"] == "line":
                if (r.get("source_method"), r.get("target_method")) != ("bound", "bound"):
                    continue
            elif r["type"] != "arrow":
                continue
            if not (r.get("source") and r.get("target")) or r["source"] == r["target"]:
                continue
            for key in (r["source"], r["target"]):
                nodes.add(key)
                inner = by_id.get(key, {}).get("inner_text")
                if inner:
                    nodes.add(inner)
        per_group = Counter(c["group_path"][0] for c in self.kind("connector") if c.get("group_path"))
        for t in self.kind("text"):
            path = t.get("group_path") or []
            if path and per_group[path[0]] >= 2:
                nodes.add(t["id"])
        return nodes

    @staticmethod
    def _not_heading(rule: str, head: str, title: str) -> bool:
        """규칙에 맞아도 제목이 아닌 꼴: 날짜, '라벨: 값' 메타, 문장, 숫자 · 기호뿐인 굵은 줄."""
        if rule == "bracket":
            return False
        if looks_like_date(head):
            return True
        if rule in ("square", "bold_line") and any(ch in title for ch in ":：="):
            return True
        if title.rstrip().endswith((".", "。")):
            return True
        if rule == "bold_line" and len(re.findall(r"[^\W\d_]", title)) < 2:
            return True
        return False

    def _headings(self) -> None:
        texts = self._heading_texts()
        title, rule = None, None
        for t in texts:
            ph = t.get("placeholder") or {}
            if ph.get("type") in TITLE_PLACEHOLDERS and (t.get("text") or "").strip():
                if title is None or rect_of(t)[1] < rect_of(title)[1]:
                    title, rule = t, "placeholder"
        if title is None:
            cands = [t for t in texts
                     if rect_of(t)[1] < 0.15 * self.h and 0 < len(_paragraph_texts(t)) <= 2
                     and len((t.get("text") or "").strip()) <= self.cfg.heading_max_chars]
            if cands:
                title = min(cands, key=lambda t: (-_max_font_size(t), rect_of(t)[1], rect_of(t)[0]))
                rule = "top_text"
        if title is not None:
            title["heading"] = {"level": 0, "rule": rule}
            self.headings.append({"element": title["id"], "title": first_line(title.get("text"), 120),
                                  "level": 0, "rule": rule})
        diagram = self._diagram_texts()
        for t in texts:
            if t is title:
                continue
            paras = _paragraph_texts(t)
            if not paras:
                continue
            head = paras[0]
            node = t["id"] in diagram  # 도식 노드는 'always' 규칙(【 】 등)만 제목으로 본다
            found = None
            for name, rx, level, mode in self.patterns:
                if node and mode != "always":
                    continue
                m = rx.match(head)
                if not m:
                    continue
                if mode == "short":
                    if len(head) > self.cfg.heading_max_chars or sum(1 for p in paras if rx.match(p)) >= 2:
                        continue
                groups = m.groupdict()
                text = (groups.get("title") or head).strip()
                if self._not_heading(name, head, text):
                    continue
                if level is None:
                    num = (groups.get("num") or "1").rstrip(".)")
                    level = min(len([x for x in num.split(".") if x]), 4) or 1
                found = (name, text, level)
                break
            if found is None and not node and len(paras) == 1 and len(head) <= self.cfg.bold_heading_max_chars:
                runs = [r for p in t.get("paragraphs") or [] for r in p.get("runs") or [] if r.get("text", "").strip()]
                if runs and all(r.get("bold") is True for r in runs) and not t.get("over_picture") \
                        and not self._not_heading("bold_line", head, head):
                    found = ("bold_line", head, 3)
            if found:
                name, text, level = found
                t["heading"] = {"level": level, "rule": name}
                self.headings.append({"element": t["id"], "title": text[:120], "level": level, "rule": name})

    def _grids(self) -> None:
        cands = [t for t in self._heading_texts()
                 if not t.get("heading") and len((t.get("text") or "").strip()) <= self.cfg.grid_max_chars
                 and 0 < len(_paragraph_texts(t)) <= 3]
        rows: List[Dict[str, Any]] = []
        for e in sorted(cands, key=lambda x: rect_of(x)[1]):
            r = rect_of(e)
            height = r[3] - r[1]
            for row in rows:
                overlap = min(r[3], row["b"]) - max(r[1], row["t"])
                if height > 0 and overlap >= 0.5 * min(height, row["b"] - row["t"]):
                    row["items"].append(e)
                    row["t"], row["b"] = min(row["t"], r[1]), max(row["b"], r[3])
                    break
            else:
                rows.append({"t": r[1], "b": r[3], "items": [e]})
        rows = sorted((row for row in rows if len(row["items"]) >= 2), key=lambda row: row["t"])
        blocks: List[List[Dict[str, Any]]] = []
        for row in rows:
            if blocks:
                prev = blocks[-1][-1]
                if row["t"] - prev["b"] <= 1.5 * max(prev["b"] - prev["t"], row["b"] - row["t"]):
                    blocks[-1].append(row)
                    continue
            blocks.append([row])
        for block in blocks:
            if len(block) < 2:
                continue
            items = [e for row in block for e in row["items"]]
            rects = [rect_of(e) for e in items]
            dsu = _DSU(len(items))
            for i in range(len(items)):
                for j in range(i + 1, len(items)):
                    a, b = rects[i], rects[j]
                    if h_overlap(a, b) >= 0.5 * min(a[2] - a[0], b[2] - b[0]):
                        dsu.union(i, j)
            cols = sorted(dsu.groups(), key=lambda idx: min(rects[i][0] for i in idx))
            col_of = {items[i]["id"]: c for c, idx in enumerate(cols) for i in idx}
            ok = all(len({col_of[e["id"]] for e in row["items"]}) == len(row["items"]) for row in block)
            n_rows, n_cols, filled = len(block), len(cols), len(items)
            used = Counter(col_of[e["id"]] for e in items)
            if not ok or n_cols < 2 or n_rows * n_cols < self.cfg.grid_min_cells:
                continue
            fill = filled / float(n_rows * n_cols)
            if filled < self.cfg.grid_min_filled or fill < self.cfg.grid_min_fill or sum(1 for v in used.values() if v >= 2) < 2:
                continue
            gid = f"{self.prefix}g{len(self.grids) + 1}"
            cells: List[List[Optional[str]]] = [[None] * n_cols for _ in range(n_rows)]
            for r, row in enumerate(block):
                for e in row["items"]:
                    c = col_of[e["id"]]
                    cells[r][c] = e["id"]
                    e["grid"] = {"id": gid, "row": r, "col": c}
            self.grids.append({"id": gid, "rows": n_rows, "cols": n_cols, "cells": cells,
                               "bbox": bbox_of(union_rect(rects)), "fill": round(fill, 3),
                               "confidence": round(fill, 2)})

    def _captions(self) -> None:
        targets: List[Tuple[str, Rect, Dict[str, Any]]] = []
        for f in self.figures:
            if not f.get("background"):
                targets.append((f["id"], rect_of(f), f))
        for e in self.elements:
            if e["kind"] in ("table", "chart", "diagram"):
                targets.append((e["id"], rect_of(e), e))
        if not targets:
            return
        title = next((self.by_id[h["element"]] for h in self.headings if h["level"] == 0), None)
        title_rect = rect_of(title) if title is not None else None
        if title_rect is not None and title_rect[3] - title_rect[1] >= 0.25 * self.h:
            title_rect = None  # 제목 상자가 슬라이드 높이의 1/4 이상이면 띠로 보지 않는다

        def in_title_band(t: Dict[str, Any]) -> bool:
            # 제목과 같은 높이 띠에 놓인 글(작성자 · 날짜 · 문서 번호 같은 머리 정보)은 아래 그림의 캡션이 아니다
            if title_rect is None:
                return False
            rt = rect_of(t)
            return v_overlap(rt, title_rect) >= 0.5 * max(rt[3] - rt[1], 1)

        cands = [t for t in self._heading_texts()
                 if not (t.get("heading") or t.get("grid"))
                 and len((t.get("text") or "").strip()) <= self.cfg.caption_max_chars
                 and 0 < len(_paragraph_texts(t)) <= 3
                 and not in_title_band(t)]
        tol = _inch(0.05)
        pairs = []
        for t in cands:
            rt = rect_of(t)
            bonus = self.cfg.caption_gap if CAPTION_RX.match(t.get("text") or "") else 0
            for tid, rx, _ in targets:
                if h_overlap(rt, rx) < 0.3 * min(rt[2] - rt[0], rx[2] - rx[0]):
                    continue
                if rt[3] <= rx[1] + tol:
                    g, side = rx[1] - rt[3], "above"
                elif rt[1] >= rx[3] - tol:
                    g, side = rt[1] - rx[3], "below"
                else:
                    continue
                if g > self.cfg.caption_gap:
                    continue
                pairs.append((max(g, 0.0) - bonus, t["id"], tid, side))
        pairs.sort()
        used_text, used_target = set(), set()
        target_map = {tid: obj for tid, _, obj in targets}
        for _, text_id, target_id, side in pairs:
            if text_id in used_text or target_id in used_target:
                continue
            used_text.add(text_id)
            used_target.add(target_id)
            self.by_id[text_id]["caption_of"] = target_id
            target_map[target_id]["caption"] = text_id
            self.relate({"type": "caption", "source": text_id, "target": target_id, "side": side})

    def _reading_order(self) -> None:
        first: List[str] = []
        blocks: List[Tuple[Rect, str]] = []
        for f in self.figures:
            self.block_rect[f["id"]] = rect_of(f)
            for m in f["members"]:
                self.block_of[m] = f["id"]
            for x in f["labels"] + f["marks"]:
                self.block_of[x] = f["id"]
            if f.get("background"):
                first.append(f["id"])
            else:
                blocks.append((rect_of(f), f["id"]))
        for g in self.grids:
            self.block_rect[g["id"]] = rect_of(g)
            for row in g["cells"]:
                for x in row:
                    if x:
                        self.block_of[x] = g["id"]
            blocks.append((rect_of(g), g["id"]))
        for e in self.elements:
            if e["kind"] not in CONTENT_KINDS or e["kind"] == "picture":
                continue
            if e.get("label_of") or e.get("annotates") or e.get("caption_of") or e.get("grid") or e.get("background"):
                continue
            self.block_rect[e["id"]] = rect_of(e)
            self.block_of[e["id"]] = e["id"]
            blocks.append((rect_of(e), e["id"]))
        for e in self.elements:
            if e.get("annotates"):
                self.block_of[e["id"]] = e["annotates"]
            if e.get("caption_of"):
                self.block_of[e["id"]] = self.block_of.get(e["caption_of"], e["caption_of"])
        order = first + xy_cut(blocks)
        self.order_index = {key: i for i, key in enumerate(order)}
        for e in self.elements:
            block = self.block_of.get(e["id"])
            if block in self.order_index:
                e["order"] = self.order_index[block]
        self.slide["reading_order"] = order

    def _sections(self) -> None:
        heads = sorted(self.headings, key=lambda h: self.order_index.get(h["element"], 10 ** 6))
        sections: List[Dict[str, Any]] = []
        for n, h in enumerate(heads, 1):
            parent = None
            for prev in reversed(sections):
                if prev["level"] < h["level"]:
                    parent = prev["id"]
                    break
            sections.append({"id": f"{self.prefix}h{n}", "element": h["element"], "title": h["title"],
                             "level": h["level"], "rule": h["rule"], "parent": parent, "members": []})
        self.slide["sections"] = sections
        self.slide["title"] = next((s["title"] for s in sections if s["level"] == 0), None)
        if not sections:
            return
        by_element = {s["element"]: s for s in sections}
        root = next((s for s in sections if s["level"] == 0), None)
        tol = _inch(0.05)
        assigned: Dict[str, str] = {}
        for key in self.slide["reading_order"]:
            if key in by_element:
                assigned[key] = by_element[key]["id"]
                continue
            bi, br = self.order_index[key], self.block_rect.get(key)
            best = None
            for s in sections:
                if s["level"] == 0:
                    continue
                hi = self.order_index.get(s["element"])
                if hi is None or hi >= bi or br is None:
                    continue
                hr = rect_of(self.by_id[s["element"]])
                if hr[1] > br[1] + tol or h_overlap(hr, br) <= 0:
                    continue
                cand = (hr[1], hi)
                if best is None or cand > best[0]:
                    best = (cand, s)
            if best is None:
                prior = [s for s in sections if s["level"] > 0
                         and self.order_index.get(s["element"], 10 ** 6) < bi]
                chosen = prior[-1] if prior else root
            else:
                chosen = best[1]
            if chosen is not None:
                assigned[key] = chosen["id"]
                chosen["members"].append(key)
        for e in self.elements:
            block = self.block_of.get(e["id"], e["id"])
            if block in assigned:
                e["section"] = assigned[block]
        for f in self.figures + self.grids:
            if f["id"] in assigned:
                f["section"] = assigned[f["id"]]

    # 서식 · 범례 · 항목 ----------------------------------------------------
    def _legend(self) -> None:
        texts = [t for t in self.kind("text")
                 if not t.get("background") and 0 < len((t.get("text") or "").strip()) <= 40]
        entries = []
        for s in self.kind("shape"):
            color = _fill_color(s)
            r = rect_of(s)
            w, h = r[2] - r[0], r[3] - r[1]
            if not color or s.get("background") or not (0 < w <= self.cfg.legend_swatch_max and 0 < h <= self.cfg.legend_swatch_max):
                continue
            best = None
            for t in texts:
                rt = rect_of(t)
                dist = rt[0] - r[2]
                if dist < -_inch(0.05) or dist > self.cfg.legend_gap:
                    continue
                if abs((rt[1] + rt[3]) / 2 - (r[1] + r[3]) / 2) > max(h, _inch(0.15)):
                    continue
                if best is None or dist < best[0]:
                    best = (dist, t)
            if best:
                entries.append({"color": color, "label": first_line(best[1].get("text"), 40),
                                "swatch": s["id"], "text": best[1]["id"]})
        if len({e["color"] for e in entries}) < 2:
            entries = []
        self.slide["legend"] = entries
        if not entries:
            return
        meaning = {e["color"]: e["label"] for e in entries}
        swatches = {e["swatch"] for e in entries}
        for el in self.elements:
            if el["id"] in swatches:
                continue
            matches = []
            for p in el.get("paragraphs") or []:
                for r in p.get("runs") or []:
                    if r.get("color") in meaning and r.get("text", "").strip():
                        matches.append({"where": "text", "color": r["color"], "label": meaning[r["color"]],
                                        "text": r["text"][:80]})
            for cell in (el.get("table") or {}).get("cells") or []:
                if cell.get("fill") in meaning:
                    matches.append({"where": "cell", "color": cell["fill"], "label": meaning[cell["fill"]],
                                    "row": cell["r"], "col": cell["c"]})
            if _fill_color(el) in meaning:
                matches.append({"where": "fill", "color": el["fill"], "label": meaning[el["fill"]]})
            line_color = (el.get("line") or {}).get("color")
            if line_color in meaning and el["kind"] in ("shape", "connector"):
                matches.append({"where": "line", "color": line_color, "label": meaning[line_color]})
            if matches:
                el["legend_matches"] = matches[:50]

    def _emphasis(self) -> None:
        for e in self.kind("text"):
            marks = []
            for p in e.get("paragraphs") or []:
                for r in p.get("runs") or []:
                    text = (r.get("text") or "").strip()
                    if not text:
                        continue
                    colored = r.get("color") and r["color"] not in DEFAULT_TEXT_COLORS
                    if r.get("bold") is True or colored or r.get("highlight"):
                        item = {"text": text[:80]}
                        for key in ("bold", "color", "highlight"):
                            if r.get(key):
                                item[key] = r[key]
                        marks.append(item)
            if marks:
                e["emphasis"] = marks[:30]

    def _fields(self) -> None:
        fields: List[Dict[str, Any]] = []
        for e in self.elements:
            if e["kind"] == "text":
                for para in _paragraph_texts(e):
                    m = KV_RX.match(unwrap_brackets(para))
                    if not m:
                        continue
                    key, value = m.group("key").strip(), m.group("value").strip()
                    if not re.search(r"[^\W\d_]", key) or "http" in key.lower() or value.startswith("//"):
                        continue
                    fields.append({"key": key, "value": value, "element": e["id"], "source": "text"})
            elif e["kind"] == "table":
                info = e.get("table") or {}
                cells = info.get("cells") or []
                grid = {(c["r"], c["c"]): c for c in cells}
                rows, cols, header = info.get("rows", 0), info.get("cols", 0), info.get("header_rows", 0)
                if cols == 2 and rows >= 2 and all(c.get("colspan", 1) == 1 for c in cells):
                    for r in range(header, rows):
                        k, v = grid.get((r, 0)), grid.get((r, 1))
                        key = (k or {}).get("text", "").strip()
                        if key and len(key) <= 30 and v and v.get("text", "").strip():
                            fields.append({"key": key, "value": v["text"].strip(), "element": e["id"],
                                           "source": "table_kv", "cell": [r, 1]})
                elif header >= 1 and rows == header + 1:
                    paths = info.get("header_paths") or []
                    for c in range(cols):
                        v = grid.get((rows - 1, c))
                        if v and v.get("text", "").strip() and c < len(paths) and paths[c]:
                            fields.append({"key": paths[c], "value": v["text"].strip(), "element": e["id"],
                                           "source": "table_record", "cell": [rows - 1, c]})
        self.slide["fields"] = fields[:500]

    def _element_warnings(self) -> None:
        content = 0
        for e in self.elements:
            kind = e["kind"]
            if kind in CONTENT_KINDS:
                content += 1
            if kind == "picture":
                image = e.get("image") or {}
                if not image.get("sha256"):
                    self.warn("image_unreadable", e["id"], "warning")
                else:
                    w, h = image.get("width_px"), image.get("height_px")
                    if w and h and max(w, h) < self.cfg.small_image_px:
                        self.warn("image_small", e["id"], width_px=w, height_px=h)
            elif kind == "chart" and not (e.get("chart") or {}).get("series"):
                self.warn("chart_no_data", e["id"])
            elif kind == "diagram" and not (e.get("text") or "").strip():
                self.warn("diagram_text_missing", e["id"], "warning")
            elif kind == "ole":
                self.warn("embedded_object", e["id"], prog_id=(e.get("ole") or {}).get("prog_id"))
        if content == 0:
            self.warn("empty_slide", None)


def apply_slide_rules(slide: Dict[str, Any], slide_width: int, slide_height: int,
                      cfg: Optional[RuleConfig] = None) -> Dict[str, Any]:
    """슬라이드 dict(number, elements, warnings)에 규칙 결과를 채워 돌려줍니다."""
    return _SlideRules(slide, slide_width, slide_height, cfg or RuleConfig()).run()


# ---------------------------------------------------------------------------
# 집계 · 문서 단위
# ---------------------------------------------------------------------------

def slide_stats(slide: Dict[str, Any]) -> Dict[str, Any]:
    els = slide.get("elements") or []
    kinds = Counter(e["kind"] for e in els)
    connectors = [e for e in els if e["kind"] == "connector"]
    rels = slide.get("relations") or []
    tables = [e for e in els if e["kind"] == "table"]
    return {
        "elements": len(els),
        "by_kind": dict(sorted(kinds.items())),
        "max_group_depth": max((e.get("depth", 0) for e in els), default=0),
        "in_group": sum(1 for e in els if e.get("depth", 0) > 0),
        "pictures": sum(1 for e in els if e["kind"] == "picture" and (e.get("image") or {}).get("source") == "pic"),
        "pictures_fill": sum(1 for e in els if e["kind"] == "picture" and (e.get("image") or {}).get("source") == "fill"),
        "tables": len(tables),
        "table_merged_cells": sum((e.get("table") or {}).get("merged", 0) for e in tables),
        "charts": kinds.get("chart", 0),
        "connectors": len(connectors),
        "connectors_cxn": sum(1 for e in connectors if (e.get("connector") or {}).get("source_kind") == "cxnSp"),
        "connectors_bound_both": sum(1 for e in connectors if (e.get("connector") or {}).get("begin_ref")
                                     and (e.get("connector") or {}).get("end_ref")),
        "connectors_with_arrowhead": sum(1 for e in connectors if (e.get("connector") or {}).get("head")
                                         or (e.get("connector") or {}).get("tail")),
        "arrows": sum(1 for r in rels if r["type"] == "arrow"),
        "arrows_resolved": sum(1 for r in rels if r["type"] == "arrow" and r.get("source") and r.get("target")),
        "text_over_picture": sum(1 for e in els if e.get("over_picture")),
        "labels": sum(1 for e in els if e.get("label_of")),
        "marks": sum(1 for e in els if e.get("marks")),
        "annotations": sum(1 for e in els if e.get("annotates")),
        "figures": sum(1 for f in slide.get("figures") or [] if not f.get("background")),
        "multi_piece_figures": sum(1 for f in slide.get("figures") or [] if len(f["members"]) > 1),
        "captions": sum(1 for e in els if e.get("caption_of")),
        "headings": len(slide.get("sections") or []),
        "grids": len(slide.get("grids") or []),
        "table_groups": len(slide.get("table_groups") or []),
        "legend_entries": len(slide.get("legend") or []),
        "fields": len(slide.get("fields") or []),
        "warnings": len(slide.get("warnings") or []),
    }


def _norm_title(text: Optional[str]) -> str:
    return re.sub(r"\s+", " ", CONTINUED_RX.sub("", text or "")).strip().lower()


def _header_signature(e: Dict[str, Any]) -> Optional[Tuple[int, Tuple[str, ...]]]:
    info = e.get("table") or {}
    header = info.get("header_rows", 0)
    if not header:
        return None
    texts = tuple(re.sub(r"\s+", " ", c.get("text", "")).strip().lower()
                  for c in sorted(info.get("cells") or [], key=lambda c: (c["r"], c["c"])) if c["r"] < header)
    return (info.get("cols", 0), texts)


def link_slides(slides: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """슬라이드를 넘어 이어지는 섹션(같은 제목 · '계속')과 표(같은 머리글)를 찾습니다."""
    links: List[Dict[str, Any]] = []
    for prev, cur in zip(slides, slides[1:]):
        pt, ct = prev.get("title"), cur.get("title")
        if ct and (CONTINUED_RX.search(ct) or (pt and _norm_title(pt) and _norm_title(pt) == _norm_title(ct))):
            links.append({"kind": "section", "from_slide": prev["number"], "to_slide": cur["number"],
                          "title": ct, "reason": "continued_marker" if CONTINUED_RX.search(ct) else "same_title"})
        prev_tables = [k for k in prev.get("reading_order") or [] if _kind_of(prev, k) == "table"]
        cur_tables = [k for k in cur.get("reading_order") or [] if _kind_of(cur, k) == "table"]
        if prev_tables and cur_tables:
            a, b = _element(prev, prev_tables[-1]), _element(cur, cur_tables[0])
            sa, sb = _header_signature(a), _header_signature(b)
            if sa and sb and sa == sb:
                links.append({"kind": "table", "from": a["id"], "to": b["id"], "from_slide": prev["number"],
                              "to_slide": cur["number"], "reason": "same_header"})
                b.setdefault("table", {})["continues"] = a["id"]
    return links


def _element(slide: Dict[str, Any], eid: str) -> Dict[str, Any]:
    for e in slide.get("elements") or []:
        if e["id"] == eid:
            return e
    return {}


def _kind_of(slide: Dict[str, Any], key: str) -> Optional[str]:
    return _element(slide, key).get("kind")
