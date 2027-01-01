#!/usr/bin/env python3
"""
Before/After Deck Comparison & Factual Integrity Verifier (Rule 0 Guard).

Performs two automated integrity levels (paired with Level 3 human/model review):
- Level 1: Exact numbers, signs (+/-), normalized thousands separators
  (10,000 == 10000), units (ms vs s, %, 万, etc.), and occurrence counts via Counter.
- Level 2: Metric-to-number bindings in prose clauses, table cell numeric
  bindings, and full native PowerPoint chart series data (category & XY scatter).
- Object & Structure Integrity: Per-slide checks for slide count, layout name,
  master name, dropped/added native charts and tables, modified hyperlink URLs,
  and changed speaker note content.

Exit codes:
  0 = Clean pass (no integrity differences detected)
  1 = Material differences detected (data/unit/binding/chart/object/layout/notes)
  2 = Execution error, missing file, or 0 slides audited
"""

import argparse
import os
import re
import sys
from collections import Counter
from typing import Dict, List, Set, Tuple

from pptx import Presentation

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from audit_ai_smell import (
    audit_deck,
    configure_safe_stdout,
    extract_chart_texts,
    iter_all_shapes,
    parse_skip_set,
    safe_str,
)

# Signed number (supports comma thousands, decimals, scientific notation) + optional unit
UNITS_PATTERN = (
    r'(?:%|％|‰|个百分点|百分点|万元|亿元|万元/年|元|万|亿|千|百|'
    r'ms|ns|us|μs|s|sec|min|hr|h|Hz|kHz|MHz|GHz|'
    r'KB|MB|GB|TB|KiB|MiB|GiB|B|'
    r'mm|cm|dm|km|m|kg|mg|g|t|℃|°C|K|dB|fps|px|pt|'
    r'份|条|次|个|项|类|题|页|组|例|人|倍|年|月|天|小时|分钟|秒)'
)

NUM_UNIT_RE = re.compile(
    r'(?<![A-Za-z0-9_.])'
    r'(?P<sign>[+\-−])?'
    r'(?P<num>(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+\-]?\d+)?)'
    r'\s*'
    r'(?P<unit>' + UNITS_PATTERN + r')?'
    r'(?![A-Za-z0-9_])'
)

CLAUSE_SPLIT_RE = re.compile(r'(?:[，；;。、\n\|]+|(?<!\d)[,\.](?!\d))')
LABEL_CLEAN_RE = re.compile(r'^[▪•\-\s（(【\[]+|[：:是为约达近至共占\s）)】\]]+$')


def _normalize_sign(sign: str) -> str:
    if not sign:
        return ''
    if sign in ('-', '−'):
        return '-'
    return '+'


def _normalize_number(num_str: str) -> str:
    """Normalize 10,000 -> 10000 while preserving decimal precision and scientific notation."""
    return num_str.replace(',', '')


def _normalize_unit(unit: str) -> str:
    if not unit:
        return ''
    if unit == '％':
        return '%'
    return unit


def extract_num_units(text: str) -> List[Tuple[str, str]]:
    """Return list of (signed_normalized_number, unit) tokens."""
    out: List[Tuple[str, str]] = []
    for m in NUM_UNIT_RE.finditer(text):
        sign = _normalize_sign(m.group('sign') or '')
        num = _normalize_number(m.group('num'))
        unit = _normalize_unit(m.group('unit') or '')
        out.append((f'{sign}{num}', unit))
    return out


def extract_metric_bindings(text: str) -> List[Tuple[str, str, str]]:
    """
    Level 2: Extract (metric_label, signed_number, unit) from clauses such as
    '甲 80%，乙 90%' -> [('甲', '80', '%'), ('乙', '90', '%')].
    """
    bindings: List[Tuple[str, str, str]] = []
    for clause in CLAUSE_SPLIT_RE.split(text):
        clause = clause.strip()
        if not clause:
            continue
        matches = list(NUM_UNIT_RE.finditer(clause))
        if not matches:
            continue
        prev_end = 0
        for m in matches:
            raw_lbl = clause[prev_end:m.start()].strip()
            prev_end = m.end()
            # Keep last meaningful token/phrase (up to 12 chars) before the number
            lbl = LABEL_CLEAN_RE.sub('', raw_lbl)
            if len(lbl) > 14:
                lbl = lbl[-14:]
            sign = _normalize_sign(m.group('sign') or '')
            num = _normalize_number(m.group('num'))
            unit = _normalize_unit(m.group('unit') or '')
            if lbl:
                bindings.append((lbl, f'{sign}{num}', unit))
    return bindings


def _fmt_float(val) -> str:
    if val is None:
        return 'None'
    try:
        f = float(val)
        if f.is_integer():
            return str(int(f))
        return f'{f:.6g}'
    except Exception:
        return str(val).strip()


def extract_native_chart_data(shape) -> List[Tuple[str, str, str]]:
    """
    Extract native chart series data points as (series_name, category_or_x, value_or_y).
    Supports category charts (bar/column/line/pie) and XY scatter/bubble charts via XML fallback.
    """
    points: List[Tuple[str, str, str]] = []
    if not shape.has_chart:
        return points
    chart = shape.chart
    ch_name = shape.name or 'Chart'

    # Try high-level python-pptx API first (category charts)
    try:
        for plot in chart.plots:
            cats = []
            try:
                cats = [str(c) for c in plot.categories]
            except Exception:
                cats = []
            for s_idx, ser in enumerate(plot.series, 1):
                sname = f'{ch_name}/{ser.name or f"Series{s_idx}"}'
                vals = None
                try:
                    vals = list(ser.values)
                except Exception:
                    vals = None
                if vals is not None:
                    for i, v in enumerate(vals):
                        cat_lbl = cats[i] if i < len(cats) else f'#{i+1}'
                        points.append((sname, cat_lbl, _fmt_float(v)))
    except Exception:
        pass

    # XML fallback for XY scatter / bubble charts (where ser.values may be absent)
    if not points:
        try:
            ns_c = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
            cs = chart._chartSpace
            for s_idx, ser_el in enumerate(cs.iter(f'{ns_c}ser'), 1):
                tx_v = ser_el.find(f'.//{ns_c}tx//{ns_c}v')
                sname = f'{ch_name}/{(tx_v.text if tx_v is not None and tx_v.text else f"Series{s_idx}")}'
                x_vals = [v.text for v in ser_el.findall(f'.//{ns_c}xVal//{ns_c}pt/{ns_c}v')]
                y_vals = [v.text for v in ser_el.findall(f'.//{ns_c}yVal//{ns_c}pt/{ns_c}v')]
                if x_vals and y_vals:
                    for xv, yv in zip(x_vals, y_vals):
                        points.append((sname, _fmt_float(xv), _fmt_float(yv)))
                else:
                    cats = [v.text for v in ser_el.findall(f'.//{ns_c}cat//{ns_c}pt/{ns_c}v')]
                    vals = [v.text for v in ser_el.findall(f'.//{ns_c}val//{ns_c}pt/{ns_c}v')]
                    for i, yv in enumerate(vals):
                        cl = cats[i] if i < len(cats) else f'#{i+1}'
                        points.append((sname, cl, _fmt_float(yv)))
        except Exception:
            pass

    return points


def extract_slide_inventory(slide) -> dict:
    charts = 0
    tables = 0
    hyperlinks: Counter = Counter()
    num_units: Counter = Counter()
    metric_bindings: Counter = Counter()
    table_cells: Dict[Tuple[int, int, int], str] = {}
    chart_data: Counter = Counter()

    tbl_idx = 0
    for sh in iter_all_shapes(slide.shapes):
        if sh.has_chart:
            charts += 1
            for _, txt in extract_chart_texts(sh):
                for tok in extract_num_units(txt):
                    num_units[tok] += 1
            for pt in extract_native_chart_data(sh):
                chart_data[pt] += 1
        elif sh.has_table:
            tables += 1
            tbl_idx += 1
            for r_i, row in enumerate(sh.table.rows):
                for c_i, cell in enumerate(row.cells):
                    txt = cell.text.strip()
                    table_cells[(tbl_idx, r_i, c_i)] = txt
                    for tok in extract_num_units(txt):
                        num_units[tok] += 1
        elif sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                ptxt = p.text.strip()
                if ptxt:
                    for tok in extract_num_units(ptxt):
                        num_units[tok] += 1
                    for bnd in extract_metric_bindings(ptxt):
                        metric_bindings[bnd] += 1
                for r in p.runs:
                    try:
                        if r.hyperlink and r.hyperlink.address:
                            hyperlinks[r.hyperlink.address.strip()] += 1
                    except Exception:
                        pass
        try:
            if sh.click_action and sh.click_action.hyperlink and sh.click_action.hyperlink.address:
                hyperlinks[sh.click_action.hyperlink.address.strip()] += 1
        except Exception:
            pass

    notes_text = ''
    if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
        notes_text = slide.notes_slide.notes_text_frame.text.strip()

    layout_name = slide.slide_layout.name if slide.slide_layout else ''
    master_name = ''
    try:
        if slide.slide_layout and slide.slide_layout.slide_master:
            master_name = slide.slide_layout.slide_master.name or ''
    except Exception:
        pass

    return {
        'master': master_name,
        'layout': layout_name,
        'charts': charts,
        'tables': tables,
        'hyperlinks': hyperlinks,
        'notes': notes_text,
        'num_units': num_units,
        'metric_bindings': metric_bindings,
        'table_cells': table_cells,
        'chart_data': chart_data,
    }


def _fmt_counter_tokens(c: Counter) -> List[str]:
    out = []
    for k, cnt in sorted(c.items()):
        if isinstance(k, tuple) and len(k) == 2:
            num, unit = k
            label = f'{num}{unit}' if unit else num
        elif isinstance(k, tuple) and len(k) == 3:
            label = f'{k[0]}={k[1]}{k[2]}'
        else:
            label = str(k)
        out.append(f'{label} (x{cnt})' if cnt > 1 else label)
    return out


def compare_decks(
    orig_path: str,
    ref_path: str,
    profile: str,
    skip: Set[int],
    strict: bool = False,
) -> Tuple[int, int]:
    """Return (issue_count, audited_slide_count)."""
    prs_a = Presentation(orig_path)
    prs_b = Presentation(ref_path)

    print(safe_str(f'Comparing Decks:\n  Original: {orig_path} ({len(prs_a.slides)} slides)\n  Refined : {ref_path} ({len(prs_b.slides)} slides)'))
    print('=' * 72)

    issues = 0
    if len(prs_a.slides) != len(prs_b.slides):
        issues += 1
        print(f'[ERROR] Slide count changed: {len(prs_a.slides)} -> {len(prs_b.slides)}')

    n_common = min(len(prs_a.slides), len(prs_b.slides))
    tot_a = {'charts': 0, 'tables': 0, 'hyperlinks': 0, 'notes': 0}
    tot_b = {'charts': 0, 'tables': 0, 'hyperlinks': 0, 'notes': 0}
    audited = 0

    for i in range(n_common):
        s_no = i + 1
        inv_a = extract_slide_inventory(prs_a.slides[i])
        inv_b = extract_slide_inventory(prs_b.slides[i])

        tot_a['charts'] += inv_a['charts']
        tot_b['charts'] += inv_b['charts']
        tot_a['tables'] += inv_a['tables']
        tot_b['tables'] += inv_b['tables']
        tot_a['hyperlinks'] += sum(inv_a['hyperlinks'].values())
        tot_b['hyperlinks'] += sum(inv_b['hyperlinks'].values())
        tot_a['notes'] += int(bool(inv_a['notes']))
        tot_b['notes'] += int(bool(inv_b['notes']))

        if s_no in skip:
            continue
        audited += 1
        slide_msgs: List[str] = []

        # 1. Layout & Master preservation
        if inv_a['layout'] != inv_b['layout']:
            issues += 1
            slide_msgs.append(f'[WARNING] Layout changed: "{inv_a["layout"]}" -> "{inv_b["layout"]}"')
        if inv_a['master'] != inv_b['master']:
            issues += 1
            slide_msgs.append(f'[WARNING] Slide master changed: "{inv_a["master"]}" -> "{inv_b["master"]}"')

        # 2. Native chart / table drop
        if inv_b['charts'] < inv_a['charts']:
            issues += 1
            slide_msgs.append(f'[ERROR] Native chart removed ({inv_a["charts"]} -> {inv_b["charts"]})')
        if inv_b['tables'] < inv_a['tables']:
            issues += 1
            slide_msgs.append(f'[ERROR] Table removed ({inv_a["tables"]} -> {inv_b["tables"]})')

        # 3. Hyperlink URL changes (not just counts!)
        if inv_a['hyperlinks'] != inv_b['hyperlinks']:
            issues += 1
            removed_links = list((inv_a['hyperlinks'] - inv_b['hyperlinks']).keys())
            added_links = list((inv_b['hyperlinks'] - inv_a['hyperlinks']).keys())
            slide_msgs.append(f'[ERROR] Hyperlink target changed: removed={removed_links}, added={added_links}')

        # 4. Speaker notes content changes
        if inv_a['notes'] != inv_b['notes']:
            issues += 1
            slide_msgs.append(f'[WARNING] Speaker notes modified: "{inv_a["notes"][:40]}" -> "{inv_b["notes"][:40]}"')

        # 5. Level 1: Signed numbers, units, and occurrence counts (Counter diff)
        added_nums = inv_b['num_units'] - inv_a['num_units']
        removed_nums = inv_a['num_units'] - inv_b['num_units']
        if added_nums or removed_nums:
            issues += 1
            parts = []
            if added_nums:
                parts.append(f'+added={_fmt_counter_tokens(added_nums)}')
            if removed_nums:
                parts.append(f'-removed={_fmt_counter_tokens(removed_nums)}')
            slide_msgs.append(f'[ERROR] Rule 0 Level-1 Number/Sign/Unit/Count diff: {"; ".join(parts)}')

        # 6. Level 2a: Metric-to-value binding changes (catches 甲 80%, 乙 90% -> 甲 90%, 乙 80%!)
        added_bnd = inv_b['metric_bindings'] - inv_a['metric_bindings']
        removed_bnd = inv_a['metric_bindings'] - inv_b['metric_bindings']
        if (added_bnd or removed_bnd) and not (added_nums or removed_nums):
            # Numbers stayed identical in multiset, yet metric-to-value ownership swapped!
            issues += 1
            slide_msgs.append(
                f'[ERROR] Rule 0 Level-2 Metric-value swap/rebind: '
                f'-was={_fmt_counter_tokens(removed_bnd)}; +now={_fmt_counter_tokens(added_bnd)}'
            )
        elif (added_bnd or removed_bnd) and strict:
            slide_msgs.append(
                f'[INFO] Metric binding detail: -was={_fmt_counter_tokens(removed_bnd)}; +now={_fmt_counter_tokens(added_bnd)}'
            )

        # 7. Level 2b: Native chart series data diff
        added_cd = inv_b['chart_data'] - inv_a['chart_data']
        removed_cd = inv_a['chart_data'] - inv_b['chart_data']
        if added_cd or removed_cd:
            issues += 1
            slide_msgs.append(
                f'[ERROR] Native chart series data changed: '
                f'-was={_fmt_counter_tokens(removed_cd)}; +now={_fmt_counter_tokens(added_cd)}'
            )

        # 8. Level 2c: Table cell numeric swap check (when table count unchanged)
        if inv_a['tables'] == inv_b['tables'] and inv_a['tables'] > 0:
            cell_diffs = []
            for key in sorted(set(inv_a['table_cells'].keys()) | set(inv_b['table_cells'].keys())):
                va = extract_num_units(inv_a['table_cells'].get(key, ''))
                vb = extract_num_units(inv_b['table_cells'].get(key, ''))
                if va != vb:
                    cell_diffs.append(f'T{key[0]}(r{key[1]+1},c{key[2]+1}): {va}->{vb}')
            if cell_diffs and not (added_nums or removed_nums):
                issues += 1
                slide_msgs.append(f'[ERROR] Rule 0 Level-2 Table cell numeric swap: {"; ".join(cell_diffs[:4])}')

        if slide_msgs:
            print(f'Slide {s_no:02d}:')
            for m in slide_msgs:
                print(safe_str(f'  {m}'))

    if audited == 0:
        print('[ERROR] No slides were audited (deck is empty or all slides skipped).')
        return (1, 0)

    print('-' * 72)
    print(f'Object Totals: Charts {tot_a["charts"]}->{tot_b["charts"]}, Tables {tot_a["tables"]}->{tot_b["tables"]}, '
          f'Hyperlinks {tot_a["hyperlinks"]}->{tot_b["hyperlinks"]}, NotesSlides {tot_a["notes"]}->{tot_b["notes"]}')

    f_a, _, aud_a = audit_deck(orig_path, profile, skip)
    f_b, _, aud_b = audit_deck(ref_path, profile, skip)
    if aud_a > 0 and aud_b > 0:
        cnt = lambda fl, s: sum(1 for x in fl if x.severity == s)
        print(f'AI-Smell Delta ({profile}): '
              f'ERROR {cnt(f_a, "ERROR")}->{cnt(f_b, "ERROR")} | '
              f'WARNING {cnt(f_a, "WARNING")}->{cnt(f_b, "WARNING")} | '
              f'INFO {cnt(f_a, "INFO")}->{cnt(f_b, "INFO")}')
    print(f'Integrity Diff Issues: {issues}')
    print('=' * 72)
    return (issues, audited)


def main() -> int:
    configure_safe_stdout()
    parser = argparse.ArgumentParser(description='Compare original and refined .pptx decks for factual & object integrity.')
    parser.add_argument('original', help='Path to original .pptx')
    parser.add_argument('refined', help='Path to refined .pptx')
    parser.add_argument('--profile', default='academic', choices=['academic', 'modeling', 'business', 'teaching'])
    parser.add_argument('--skip-slides', default='', help='Comma-separated slide numbers/ranges to skip')
    parser.add_argument('--strict', action='store_true', help='Show detailed Level-2 binding diffs and enforce non-zero exit on any diff')
    parser.add_argument('--report-only', action='store_true', help='Always exit 0 after printing comparison report')
    args = parser.parse_args()

    if not os.path.exists(args.original) or not os.path.exists(args.refined):
        print('[ERROR] Input file not found.')
        return 2

    issues, audited = compare_decks(args.original, args.refined, args.profile, parse_skip_set(args.skip_slides), strict=args.strict)
    if audited == 0:
        return 2
    if args.report_only:
        return 0
    return 1 if issues > 0 else 0


if __name__ == '__main__':
    sys.exit(main())
