#!/usr/bin/env python3
"""
Geometric layout auditor for PowerPoint (.pptx) slides.

Detects:
1. True geometric card-nesting (including both explicit-fill and theme-inherited
   shapes, with accurate affine transform handling for grouped shapes)
2. KPI metric card rows vs. legitimate connected flowcharts
3. Repeated uniform card grids
4. Bottom summary banners
5. Deck-level consecutive layout monotony using dynamic thresholds
"""

import re
from dataclasses import dataclass, field
from typing import List, Optional, Tuple
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.dml import MSO_FILL
from pptx.oxml.ns import qn

CARD_SHAPE_TYPES = {
    MSO_SHAPE.ROUNDED_RECTANGLE,
    MSO_SHAPE.RECTANGLE,
    MSO_SHAPE.SNIP_1_RECTANGLE,
    MSO_SHAPE.SNIP_2_SAME_RECTANGLE,
    MSO_SHAPE.ROUND_1_RECTANGLE,
    MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
}

ARROW_SHAPE_TYPES = {
    MSO_SHAPE.RIGHT_ARROW,
    MSO_SHAPE.LEFT_ARROW,
    MSO_SHAPE.UP_ARROW,
    MSO_SHAPE.DOWN_ARROW,
    MSO_SHAPE.CHEVRON,
    MSO_SHAPE.NOTCHED_RIGHT_ARROW,
    MSO_SHAPE.BENT_ARROW,
    MSO_SHAPE.CURVED_RIGHT_ARROW,
}

KPI_NUMBER_RE = re.compile(r'(?:\d+(?:,\d{3})*(?:\.\d+)?\s*(?:[%％‰万亿元千百kKmMgGsS]|ms|次|份|条|倍))')
STEP_NUM_RE = re.compile(r'^(?:0?[1-9][\.\、\s]|Step\s*\d|第[一二三四五六七八九十\d]步)', re.IGNORECASE)


@dataclass
class BoxInfo:
    name: str
    shape_type: object
    is_rounded: bool
    left: float
    top: float
    right: float
    bottom: float
    width: float
    height: float
    area: float
    has_fill: bool
    has_line: bool
    text: str


@dataclass
class LayoutFinding:
    severity: str   # ERROR | WARNING | INFO
    location: str
    message: str


@dataclass
class SlideLayoutReport:
    slide_index: int
    rounded_card_count: int
    total_card_count: int
    nested_pairs: List[Tuple[str, str]] = field(default_factory=list)
    is_flowchart: bool = False
    is_kpi_row: bool = False
    has_uniform_grid: bool = False
    has_bottom_summary_bar: bool = False
    grid_signature: str = 'clean'
    findings: List[LayoutFinding] = field(default_factory=list)


def _check_shape_visibility(shape) -> Tuple[bool, bool]:
    """
    Distinguish explicit fill/line, theme-inherited fill/line, and explicit noFill.
    Only shapes explicitly set to noFill AND noLine are treated as invisible.
    """
    has_fill = False
    has_line = False
    el = shape._element
    spPr = el.find(qn('p:spPr'))
    style = el.find(qn('p:style'))

    # 1. Fill check
    if spPr is not None:
        if spPr.find(qn('a:noFill')) is not None:
            has_fill = False
        elif any(spPr.find(qn(tag)) is not None for tag in ('a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill')):
            has_fill = True
        else:
            # Inherit from p:style/a:fillRef (idx > 0 means themed fill)
            if style is not None:
                fref = style.find(qn('a:fillRef'))
                if fref is not None and fref.get('idx', '0') != '0':
                    has_fill = True
            else:
                try:
                    ft = shape.fill.type
                    has_fill = ft is not None and ft != MSO_FILL.BACKGROUND
                except Exception:
                    has_fill = False

    # 2. Line check
    if spPr is not None:
        ln = spPr.find(qn('a:ln'))
        if ln is not None:
            if ln.find(qn('a:noFill')) is not None:
                has_line = False
            elif any(ln.find(qn(tag)) is not None for tag in ('a:solidFill', 'a:gradFill', 'a:pattFill')):
                has_line = True
            else:
                has_line = True  # Line element defined without noFill
        else:
            if style is not None:
                lref = style.find(qn('a:lnRef'))
                if lref is not None and lref.get('idx', '0') != '0':
                    has_line = True
            else:
                try:
                    lt = shape.line.fill.type
                    has_line = lt is not None and lt != MSO_FILL.BACKGROUND
                except Exception:
                    has_line = False

    return has_fill, has_line


def _get_group_transform(group_shape) -> Tuple[float, float, float, float, float, float]:
    """Return (off_x, off_y, scale_x, scale_y, ch_off_x, ch_off_y) in EMUs."""
    el = group_shape._element
    grpSpPr = el.find(qn('p:grpSpPr'))
    if grpSpPr is None:
        return (0.0, 0.0, 1.0, 1.0, 0.0, 0.0)
    xfrm = grpSpPr.find(qn('a:xfrm'))
    if xfrm is None:
        return (0.0, 0.0, 1.0, 1.0, 0.0, 0.0)
    off = xfrm.find(qn('a:off'))
    ext = xfrm.find(qn('a:ext'))
    chOff = xfrm.find(qn('a:chOff'))
    chExt = xfrm.find(qn('a:chExt'))
    if None in (off, ext, chOff, chExt):
        return (0.0, 0.0, 1.0, 1.0, 0.0, 0.0)
    ox, oy = float(off.get('x', 0)), float(off.get('y', 0))
    ex, ey = float(ext.get('cx', 1)), float(ext.get('cy', 1))
    cox, coy = float(chOff.get('x', 0)), float(chOff.get('y', 0))
    cex, cey = float(chExt.get('cx', 1)), float(chExt.get('cy', 1))
    sx = ex / cex if cex else 1.0
    sy = ey / cey if cey else 1.0
    return (ox, oy, sx, sy, cox, coy)


def _apply_affine(x: float, y: float, w: float, h: float, tf: Tuple[float, float, float, float]) -> Tuple[float, float, float, float]:
    """Apply accumulated (tx, ty, sx, sy) transform in EMUs."""
    tx, ty, sx, sy = tf
    return (tx + x * sx, ty + y * sy, w * sx, h * sy)


def _collect_boxes_and_connectors(shapes, slide_w: float, slide_h: float):
    """Collect candidate card boxes (with group coordinate mapping) and connector counts."""
    boxes: List[BoxInfo] = []
    connector_count = 0
    slide_area = max(slide_w * slide_h, 1.0)

    def walk(shape_list, affine=(0.0, 0.0, 1.0, 1.0)):
        nonlocal connector_count
        tx, ty, sx, sy = affine
        for sh in shape_list:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                ox, oy, gsx, gsy, cox, coy = _get_group_transform(sh)
                # Compose: parent(ox + (child - cox)*gsx) = (tx + (ox - cox*gsx)*sx) + child*(sx*gsx)
                child_tx = tx + (ox - cox * gsx) * sx
                child_ty = ty + (oy - coy * gsy) * sy
                walk(sh.shapes, (child_tx, child_ty, sx * gsx, sy * gsy))
                continue
            if sh.shape_type == MSO_SHAPE_TYPE.LINE:
                connector_count += 1
                continue
            if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                try:
                    atype = sh.auto_shape_type
                except Exception:
                    continue
                if atype in ARROW_SHAPE_TYPES:
                    connector_count += 1
                    continue
                if atype not in CARD_SHAPE_TYPES:
                    continue

                lx, ly, lw, lh = _apply_affine(float(sh.left), float(sh.top), float(sh.width), float(sh.height), affine)
                w = lw / 914400.0
                h = lh / 914400.0
                if w < 0.35 or h < 0.20:
                    continue
                area = w * h
                if area / slide_area >= 0.85:
                    continue
                has_fill, has_line = _check_shape_visibility(sh)
                if not has_fill and not has_line:
                    continue
                l = lx / 914400.0
                t = ly / 914400.0
                txt = sh.text_frame.text.strip() if sh.has_text_frame else ''
                boxes.append(BoxInfo(
                    name=sh.name or 'Shape',
                    shape_type=atype,
                    is_rounded=(atype == MSO_SHAPE.ROUNDED_RECTANGLE),
                    left=l, top=t, right=l + w, bottom=t + h,
                    width=w, height=h, area=area,
                    has_fill=has_fill, has_line=has_line, text=txt,
                ))

    walk(shapes)
    return boxes, connector_count


def _contains(outer: BoxInfo, inner: BoxInfo, tol: float = 0.12) -> bool:
    if outer.area <= inner.area * 1.25:
        return False
    return (
        inner.left >= outer.left - tol
        and inner.top >= outer.top - tol
        and inner.right <= outer.right + tol
        and inner.bottom <= outer.bottom + tol
    )


def _boxes_overlap(a: BoxInfo, b: BoxInfo, tol: float = 0.05) -> bool:
    return not (
        a.right <= b.left + tol
        or b.right <= a.left + tol
        or a.bottom <= b.top + tol
        or b.bottom <= a.top + tol
    )


def _non_overlapping(boxes: List[BoxInfo]) -> bool:
    for i in range(len(boxes)):
        for j in range(i + 1, len(boxes)):
            if _boxes_overlap(boxes[i], boxes[j]):
                return False
    return True


def _detect_uniform_card_grid(boxes: List[BoxInfo]) -> List[BoxInfo]:
    for ref in boxes:
        cluster = [
            b for b in boxes
            if abs(b.width - ref.width) <= max(0.25, ref.width * 0.12)
            and abs(b.height - ref.height) <= max(0.25, ref.height * 0.12)
        ]
        if len(cluster) >= 3:
            return cluster
    return []


def _classify_row_pattern(
    boxes: List[BoxInfo],
    nested_pairs: list,
    connector_count: int,
    step_keywords: List[str],
) -> Tuple[bool, bool]:
    """
    Classify independent non-nested boxes in strict priority order:
    1. Explicit connectors/arrows present -> legitimate flowchart
    2. Horizontal row of numeric metric boxes without arrows -> KPI metric row
    3. Unconnected boxes with explicit sequential step text -> flowchart
    Otherwise: neither (evaluate as ordinary repeated cards).
    Returns: (is_flowchart, is_kpi_row)
    """
    if nested_pairs or len(boxes) < 2 or len(boxes) > 7 or not _non_overlapping(boxes):
        return (False, False)

    # Priority 1: Explicit connection arrows / lines
    if connector_count >= len(boxes) - 1:
        return (True, False)

    ys = [b.top + b.height / 2 for b in boxes]
    xs = [b.left + b.width / 2 for b in boxes]
    ws = [b.width for b in boxes]
    hs = [b.height for b in boxes]
    same_row = (max(ys) - min(ys) <= 0.45) and (max(hs) / max(min(hs), 0.1) <= 1.35)
    same_col = (max(xs) - min(xs) <= 0.45) and (max(ws) / max(min(ws), 0.1) <= 1.35)

    # Priority 2: Numeric KPI card row (e.g. 收入 10 万 | 成本 5 万 | 利润 5 万 | 毛利率 50%)
    if same_row and len(boxes) >= 3:
        kpi_hits = sum(1 for b in boxes if KPI_NUMBER_RE.search(b.text))
        if kpi_hits >= max(2, int(len(boxes) * 0.6)):
            return (False, True)

    # Priority 3: Unconnected nodes only count as flowchart if text signals sequential steps
    if (same_row or same_col) and all(len(b.text) <= 40 for b in boxes):
        step_hits = sum(
            1 for b in boxes
            if STEP_NUM_RE.search(b.text) or any(kw.lower() in b.text.lower() for kw in step_keywords)
        )
        if step_hits >= max(2, int(len(boxes) * 0.6)):
            return (True, False)

    return (False, False)


def analyze_slide_layout(
    slide,
    slide_index: int,
    slide_w_in: float,
    slide_h_in: float,
    max_rounded_cards: int,
    allow_kpi_row: bool,
    summary_keywords: List[str],
    step_keywords: Optional[List[str]] = None,
) -> SlideLayoutReport:
    step_keywords = step_keywords or []
    boxes, connector_count = _collect_boxes_and_connectors(slide.shapes, slide_w_in, slide_h_in)
    rounded_boxes = [b for b in boxes if b.is_rounded]

    # 1. Geometric containment detection (true card-nesting)
    nested_pairs: List[Tuple[str, str]] = []
    for i, outer in enumerate(boxes):
        for j, inner in enumerate(boxes):
            if i != j and _contains(outer, inner):
                nested_pairs.append((outer.name, inner.name))

    is_flow, is_kpi = _classify_row_pattern(boxes, nested_pairs, connector_count, step_keywords)
    uniform_cluster = [] if (is_flow or is_kpi) else _detect_uniform_card_grid(boxes)

    report = SlideLayoutReport(
        slide_index=slide_index,
        rounded_card_count=len(rounded_boxes),
        total_card_count=len(boxes),
        nested_pairs=nested_pairs,
        is_flowchart=is_flow,
        is_kpi_row=is_kpi,
        has_uniform_grid=len(uniform_cluster) >= 3,
    )

    if nested_pairs:
        sample = ', '.join(f'{o} > {i}' for o, i in nested_pairs[:3])
        extra = f' (+{len(nested_pairs) - 3} more)' if len(nested_pairs) > 3 else ''
        report.findings.append(LayoutFinding(
            severity='WARNING',
            location='Layout/Nesting',
            message=f'True card nesting detected ({len(nested_pairs)} containment pair(s): {sample}{extra}).'
        ))
        report.grid_signature = 'nested_cards'

    if is_kpi and not allow_kpi_row:
        report.findings.append(LayoutFinding(
            severity='WARNING',
            location='Layout/KPI',
            message=f'KPI metric card row ({len(boxes)} boxes) detected; avoid dashboard KPI boxes under this profile.'
        ))
        report.grid_signature = 'kpi_row'

    if len(uniform_cluster) >= 3:
        report.findings.append(LayoutFinding(
            severity='WARNING' if len(uniform_cluster) >= max_rounded_cards else 'INFO',
            location='Layout/Grid',
            message=f'Repeated uniform card grid ({len(uniform_cluster)} equal-sized boxes; verify if a cleaner non-boxed layout works better).'
        ))
        if report.grid_signature == 'clean':
            report.grid_signature = f'uniform_grid_{len(uniform_cluster)}'

    if len(rounded_boxes) >= max_rounded_cards and not is_flow and not is_kpi and not nested_pairs:
        report.findings.append(LayoutFinding(
            severity='INFO',
            location='Layout/Cards',
            message=f'High rounded-card count ({len(rounded_boxes)} >= threshold {max_rounded_cards}).'
        ))
        if report.grid_signature == 'clean':
            report.grid_signature = 'rounded_cards'

    # Bottom summary banner check
    for b in boxes:
        in_bottom_zone = b.top >= slide_h_in * 0.68
        is_wide_bar = b.width >= slide_w_in * 0.62 and b.height <= slide_h_in * 0.25
        if in_bottom_zone and is_wide_bar and b.has_fill:
            combined_txt = b.text
            for sh in slide.shapes:
                if sh.has_text_frame and sh.name != b.name:
                    sl = float(sh.left) / 914400.0
                    st = float(sh.top) / 914400.0
                    if sl >= b.left - 0.1 and st >= b.top - 0.1 and sl <= b.right and st <= b.bottom:
                        combined_txt += ' ' + sh.text_frame.text.strip()
            if any(kw in combined_txt for kw in summary_keywords):
                report.has_bottom_summary_bar = True
                report.findings.append(LayoutFinding(
                    severity='WARNING',
                    location=f'Layout/{b.name}',
                    message='Bottom summary banner detected; check whether it repeats slide content without adding new insight.'
                ))
                break

    return report


def check_deck_layout_monotony(
    reports: List[SlideLayoutReport],
    max_rounded_cards: int,
    monotony_streak: int,
) -> List[LayoutFinding]:
    findings: List[LayoutFinding] = []
    streak_slides: List[int] = []
    summary_bar_slides = [r.slide_index for r in reports if r.has_bottom_summary_bar]

    for r in reports:
        is_card_heavy = (
            (len(r.nested_pairs) > 0)
            or (r.has_uniform_grid)
            or (r.is_kpi_row)
            or (r.rounded_card_count >= max_rounded_cards and not r.is_flowchart)
        )
        if is_card_heavy:
            streak_slides.append(r.slide_index)
        else:
            if len(streak_slides) >= monotony_streak:
                findings.append(LayoutFinding(
                    severity='WARNING',
                    location=f'Deck/Slides {streak_slides[0]}-{streak_slides[-1]}',
                    message=f'{len(streak_slides)} consecutive slides rely on card/grid containers; vary layout structure.'
                ))
            streak_slides = []

    if len(streak_slides) >= monotony_streak:
        findings.append(LayoutFinding(
            severity='WARNING',
            location=f'Deck/Slides {streak_slides[0]}-{streak_slides[-1]}',
            message=f'{len(streak_slides)} consecutive slides rely on card/grid containers; vary layout structure.'
        ))

    if len(summary_bar_slides) >= 3:
        findings.append(LayoutFinding(
            severity='WARNING',
            location=f'Deck/Slides {summary_bar_slides}',
            message=f'Recurring bottom summary banner across {len(summary_bar_slides)} slides; avoid mechanical per-slide summary strips.'
        ))

    return findings
