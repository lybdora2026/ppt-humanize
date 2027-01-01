#!/usr/bin/env python3
"""
PPT Humanize — AI-Smell & Presentation Quality Auditor.

Features:
- Single rule source loaded from ../config/rules.json
- Windows console encoding safe (handles Emoji / Unicode cleanly)
- Scans text boxes, grouped shapes, tables, and native PowerPoint charts
- Chinese/English title placeholder detection via PP_PLACEHOLDER type
- Longest-match overlap deduplication for phrase hits (no double-scoring)
- Context exemptions (control terms, math factorials/arrows, quoted questions,
  benchmark tables, connected flowcharts)
- Supports --skip-layout-slides (skip layout checks while still auditing text)
- Severity grading (ERROR | WARNING | INFO) & proper exit codes
"""

import argparse
import json
import os
import re
import sys
from dataclasses import dataclass
from typing import Dict, List, Set, Tuple

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from audit_layout import analyze_slide_layout, check_deck_layout_monotony

TITLE_PLACEHOLDER_TYPES = {
    PP_PLACEHOLDER.TITLE,
    PP_PLACEHOLDER.CENTER_TITLE,
    PP_PLACEHOLDER.VERTICAL_TITLE,
}


def configure_safe_stdout():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass


def safe_str(s: str) -> str:
    enc = getattr(sys.stdout, 'encoding', None) or 'utf-8'
    try:
        s.encode(enc)
        return s
    except Exception:
        return s.encode(enc, errors='replace').decode(enc, errors='replace')


def load_rules() -> dict:
    rules_path = os.path.normpath(os.path.join(SCRIPT_DIR, '..', 'config', 'rules.json'))
    with open(rules_path, 'r', encoding='utf-8') as f:
        return json.load(f)


@dataclass
class Finding:
    severity: str   # ERROR | WARNING | INFO
    slide: int      # 0 for deck-level
    location: str
    message: str


def parse_skip_set(raw: str) -> Set[int]:
    if not raw:
        return set()
    result: Set[int] = set()
    for part in raw.split(','):
        part = part.strip()
        if not part:
            continue
        if '-' in part:
            a, b = part.split('-', 1)
            result.update(range(int(a), int(b) + 1))
        else:
            result.add(int(part))
    return result


def iter_all_shapes(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_all_shapes(sh.shapes)
        else:
            yield sh


def extract_chart_texts(shape) -> List[Tuple[str, str]]:
    results: List[Tuple[str, str]] = []
    if not shape.has_chart:
        return results
    chart = shape.chart
    base_name = shape.name or 'Chart'
    seen: Set[str] = set()

    try:
        if chart.has_title and chart.chart_title and chart.chart_title.has_text_frame:
            t = chart.chart_title.text_frame.text.strip()
            if t and t not in seen:
                seen.add(t)
                results.append((f'Chart:{base_name}/Title', t))
    except Exception:
        pass

    for axis_attr, axis_lbl in (('category_axis', 'XAxis'), ('value_axis', 'YAxis')):
        try:
            ax = getattr(chart, axis_attr, None)
            if ax and ax.has_title and ax.axis_title and ax.axis_title.has_text_frame:
                t = ax.axis_title.text_frame.text.strip()
                if t and t not in seen:
                    seen.add(t)
                    results.append((f'Chart:{base_name}/{axis_lbl}', t))
        except Exception:
            pass

    try:
        for s_idx, ser in enumerate(chart.series, 1):
            sname = (ser.name or '').strip()
            if sname and sname not in seen:
                seen.add(sname)
                results.append((f'Chart:{base_name}/Series{s_idx}', sname))
    except Exception:
        pass

    try:
        chart_xml = chart._chartSpace
        ns_a = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
        for p_el in chart_xml.iter(f'{ns_a}p'):
            txt = ''.join(t_el.text or '' for t_el in p_el.iter(f'{ns_a}t')).strip()
            if txt and txt not in seen:
                seen.add(txt)
                results.append((f'Chart:{base_name}/Text', txt))
    except Exception:
        pass

    return results


def strip_exempt_exclamations(text: str, factorial_re: re.Pattern) -> str:
    return factorial_re.sub('', text)


def strip_exempt_arrows(text: str, math_arrow_re: re.Pattern, metric_arrow_re: re.Pattern,
                        allow_math: bool, allow_metric: bool) -> str:
    s = text
    if allow_math:
        s = math_arrow_re.sub('', s)
    if allow_metric:
        s = metric_arrow_re.sub('', s)
    return s


def phrase_is_exempt(phrase: str, text: str, domain_exemptions: Dict[str, List[str]]) -> bool:
    exempt_terms = domain_exemptions.get(phrase)
    if not exempt_terms:
        return False
    cleaned = text
    for term in exempt_terms:
        cleaned = cleaned.replace(term, '')
    return phrase not in cleaned


def find_deduped_phrase_hits(
    text: str,
    ctx: str,
    error_hype: List[str],
    warning_buzzwords: List[str],
    warning_tour: List[str],
    domain_exemptions: Dict[str, List[str]],
) -> List[Tuple[str, str]]:
    """
    Find all matching AI-smell phrases in `text` and deduplicate overlapping spans
    using longest-match-first, then highest-severity priority.
    Returns list of (severity, phrase).
    """
    low = text.lower()
    # Collect candidate matches: (start, end, length, sev_rank, severity, phrase)
    candidates = []

    def add_pool(pool: List[str], sev: str, rank: int):
        for phrase in pool:
            if phrase_is_exempt(phrase, text, domain_exemptions):
                continue
            p_low = phrase.lower()
            start = 0
            while True:
                pos = low.find(p_low, start)
                if pos == -1:
                    break
                candidates.append((pos, pos + len(p_low), len(p_low), rank, sev, phrase))
                start = pos + 1

    add_pool(error_hype, 'ERROR', 3)
    add_pool(warning_buzzwords, 'ERROR' if ctx == 'chart' else 'WARNING', 3 if ctx == 'chart' else 2)
    add_pool(warning_tour, 'WARNING', 1)

    # Sort by span length descending, then severity rank descending
    candidates.sort(key=lambda item: (-item[2], -item[3], item[0]))

    accepted_spans: List[Tuple[int, int]] = []
    accepted: List[Tuple[str, str]] = []
    seen_phrases: Set[str] = set()

    for s, e, _, _, sev, phrase in candidates:
        if any(not (e <= as_ or s >= ae) for as_, ae in accepted_spans):
            continue
        accepted_spans.append((s, e))
        if phrase not in seen_phrases:
            seen_phrases.add(phrase)
            accepted.append((sev, phrase))

    return accepted


def is_title_shape(shape, slide_h_in: float) -> bool:
    """Detect title placeholders reliably across English, Chinese Office, and WPS."""
    try:
        if shape.is_placeholder:
            ptype = shape.placeholder_format.type
            if ptype in TITLE_PLACEHOLDER_TYPES:
                return True
    except Exception:
        pass
    name_low = (shape.name or '').lower()
    if 'title' in name_low or '标题' in name_low:
        return True
    try:
        top_in = float(shape.top) / 914400.0
        if top_in <= slide_h_in * 0.18 and shape.has_text_frame:
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size and r.font.size.pt >= 20:
                        return True
    except Exception:
        pass
    return False


def audit_deck(
    pptx_path: str,
    profile_name: str,
    skip_slides: Set[int],
    skip_layout_slides: Set[int] = None,
    max_chars_override: int = None,
    max_rounded_override: int = None,
) -> Tuple[List[Finding], int, int]:
    skip_layout_slides = skip_layout_slides or set()
    rules = load_rules()
    if profile_name not in rules['profiles']:
        raise ValueError(f'Unknown profile: {profile_name}. Valid: {list(rules["profiles"].keys())}')
    profile = rules['profiles'][profile_name]

    max_weighted_chars = max_chars_override if max_chars_override is not None else profile['max_weighted_chars']
    max_rounded = max_rounded_override if max_rounded_override is not None else profile['max_rounded_cards']
    monotony_streak = profile['monotony_streak']

    error_hype = rules['phrases']['error_hype']
    warning_buzzwords = rules['phrases']['warning_buzzwords']
    warning_tour = rules['phrases']['warning_tour_guide']
    domain_exemptions = rules['domain_exemptions']
    formulaic_compiled = [
        (item['label'], re.compile(item['pattern'])) for item in rules['formulaic_patterns']
    ]

    sym_cfg = rules['decorative_symbols']
    always_sym_re = re.compile(sym_cfg['always_info_or_warn'])
    heavy_bullet_re = re.compile(sym_cfg['heavy_bullets'])
    circled_re = re.compile(sym_cfg['circled_numbers'])
    check_re = re.compile(sym_cfg['checkmarks'])
    arrow_re = re.compile(sym_cfg['arrows'])

    ex_cfg = rules['exempt_regexes']
    factorial_re = re.compile(ex_cfg['math_factorial'])
    math_arrow_re = re.compile(ex_cfg['math_arrow_context'])
    metric_arrow_re = re.compile(ex_cfg['metric_arrow_context'])
    quoted_q_re = re.compile(ex_cfg['quoted_question'])

    colon_prefix_re = re.compile(r'^[▪•\-\s]*[\u4e00-\u9fffA-Za-z0-9（）()]{2,8}[：:]')

    prs = Presentation(pptx_path)
    total_slides = len(prs.slides)
    slide_w_in = float(prs.slide_width) / 914400.0
    slide_h_in = float(prs.slide_height) / 914400.0

    findings: List[Finding] = []
    layout_reports = []
    prev_slide_long_lines: Set[str] = set()
    prev_slide_idx: int = -1
    audited_count = 0

    for idx, slide in enumerate(prs.slides, 1):
        if idx in skip_slides:
            continue
        audited_count += 1

        # 1. Geometric layout analysis (unless skipped for fixed template layout slide)
        is_flowchart_slide = False
        if idx not in skip_layout_slides:
            lrep = analyze_slide_layout(
                slide=slide,
                slide_index=idx,
                slide_w_in=slide_w_in,
                slide_h_in=slide_h_in,
                max_rounded_cards=max_rounded,
                allow_kpi_row=profile['allow_kpi_row'],
                summary_keywords=rules['summary_bar_keywords'],
                step_keywords=rules.get('flowchart_step_keywords', []),
            )
            is_flowchart_slide = lrep.is_flowchart
            layout_reports.append(lrep)
            for lf in lrep.findings:
                findings.append(Finding(lf.severity, idx, lf.location, lf.message))

        # 2. Collect text units
        text_units: List[Tuple[str, str, str, float]] = []
        colon_bullets = 0
        curr_long_lines: Set[str] = set()

        for sh in iter_all_shapes(slide.shapes):
            sh_name = sh.name or 'Shape'
            if sh.has_chart:
                for loc, txt in extract_chart_texts(sh):
                    text_units.append((loc, txt, 'chart', 0.35))
            elif sh.has_table:
                for r_i, row in enumerate(sh.table.rows, 1):
                    for c_i, cell in enumerate(row.cells, 1):
                        txt = cell.text.strip()
                        if txt:
                            text_units.append((f'Table:{sh_name}[r{r_i},c{c_i}]', txt, 'table', 0.45))
            elif sh.has_text_frame:
                ctx = 'title' if is_title_shape(sh, slide_h_in) else 'body'
                for p in sh.text_frame.paragraphs:
                    txt = p.text.strip()
                    if not txt:
                        continue
                    min_pt = None
                    for r in p.runs:
                        if r.font.size:
                            pt = r.font.size.pt
                            min_pt = pt if min_pt is None else min(min_pt, pt)
                    weight = 0.5 if (min_pt is not None and min_pt <= 10.5) else 1.0
                    text_units.append((sh_name, txt, ctx, weight))

                    if ctx == 'body' and colon_prefix_re.match(txt) and len(txt) >= 14:
                        colon_bullets += 1
                    if len(txt) >= 22:
                        curr_long_lines.add(re.sub(r'\s+', '', txt))

        # 3. Inspect text units with deduplicated phrases & context exemptions
        weighted_chars = 0.0
        for loc, txt, ctx, weight in text_units:
            weighted_chars += len(txt) * weight

            # A. Exclamation marks (exempt single-var / numeric / parenthesized factorials & !=)
            cleaned_excl = strip_exempt_exclamations(txt, factorial_re)
            if ('！' in cleaned_excl) or ('!' in cleaned_excl):
                sev = 'ERROR' if ctx in ('title', 'chart') else 'WARNING'
                findings.append(Finding(
                    sev, idx, loc,
                    f'Exclamation mark in {ctx} ("{txt[:45]}").'
                ))

            # B. Question marks
            cleaned_q = quoted_q_re.sub('', txt)
            if '？' in cleaned_q or '?' in cleaned_q:
                if ctx == 'title' and not profile['allow_question_titles']:
                    findings.append(Finding(
                        'WARNING', idx, loc,
                        f'Rhetorical/question title under `{profile_name}` profile ("{txt[:45]}").'
                    ))
                elif ctx == 'chart':
                    findings.append(Finding(
                        'WARNING', idx, loc,
                        f'Question mark in chart label/title ("{txt[:45]}").'
                    ))

            # C. Deduplicated buzzwords / hype / tour-guide phrases
            for sev, phrase in find_deduped_phrase_hits(
                txt, ctx, error_hype, warning_buzzwords, warning_tour, domain_exemptions
            ):
                findings.append(Finding(
                    sev, idx, loc,
                    f'AI-smell phrase "{phrase}" in {ctx} ("{txt[:45]}").'
                ))

            # D. Formulaic LLM sentence patterns
            for lbl, pat in formulaic_compiled:
                if pat.search(txt):
                    findings.append(Finding(
                        'WARNING', idx, loc,
                        f'Formulaic sentence pattern "{lbl}" ("{txt[:45]}").'
                    ))

            # E. Decorative symbols
            bad_syms = set(always_sym_re.findall(txt))
            if bad_syms:
                findings.append(Finding(
                    'WARNING' if ctx in ('title', 'chart') else 'INFO',
                    idx, loc,
                    f'Decorative symbol(s) {"".join(sorted(bad_syms))} in {ctx}.'
                ))
            if heavy_bullet_re.search(txt):
                findings.append(Finding(
                    'INFO', idx, loc,
                    'Heavy geometric bullet marker detected; consider standard bullet or plain numbering.'
                ))
            if circled_re.search(txt) and not is_flowchart_slide:
                findings.append(Finding(
                    'INFO', idx, loc,
                    'Circled number symbol (①②③) detected; consider plain numbering.'
                ))
            if check_re.search(txt):
                if not (ctx == 'table' and profile['allow_table_checkmarks']):
                    findings.append(Finding(
                        'INFO', idx, loc,
                        'Check/cross icon (✓/✗) outside benchmark table.'
                    ))
            if arrow_re.search(txt):
                rem = strip_exempt_arrows(
                    txt, math_arrow_re, metric_arrow_re,
                    allow_math=profile['allow_math_arrows'],
                    allow_metric=(ctx == 'table' and profile['allow_table_metric_arrows']) or profile['allow_flow_arrows'],
                )
                if arrow_re.search(rem) and not is_flowchart_slide:
                    findings.append(Finding(
                        'INFO', idx, loc,
                        f'Standalone arrow symbol in prose ("{txt[:40]}").'
                    ))

        if colon_bullets >= 3:
            findings.append(Finding(
                'WARNING', idx, 'Slide/Bullets',
                f'Repetitive "short-label + colon" bullet cadence ({colon_bullets} items).'
            ))

        if weighted_chars > max_weighted_chars:
            findings.append(Finding(
                'INFO', idx, 'Slide/Density',
                f'High weighted text density ({int(round(weighted_chars))} > {max_weighted_chars} for `{profile_name}` profile).'
            ))

        if prev_slide_idx == idx - 1 and curr_long_lines and prev_slide_long_lines:
            dups = curr_long_lines & prev_slide_long_lines
            if dups:
                sample_dup = next(iter(dups))[:36]
                findings.append(Finding(
                    'WARNING', idx, f'Deck/Slide {prev_slide_idx}->{idx}',
                    f'Verbatim repeated text from previous slide ("{sample_dup}...").'
                ))
        prev_slide_long_lines = curr_long_lines
        prev_slide_idx = idx

    if audited_count == 0:
        findings.append(Finding(
            'ERROR', 0, 'Deck',
            'No slides were audited (deck is empty or all slides were excluded via --skip-slides).'
        ))
        return findings, total_slides, audited_count

    for df in check_deck_layout_monotony(layout_reports, max_rounded, monotony_streak):
        findings.append(Finding(df.severity, 0, df.location, df.message))

    return findings, total_slides, audited_count


def main() -> int:
    configure_safe_stdout()
    parser = argparse.ArgumentParser(description='PPT Humanize AI-smell auditor.')
    parser.add_argument('pptx_path', help='Path to .pptx file')
    parser.add_argument('--profile', default='academic', choices=['academic', 'modeling', 'business', 'teaching'],
                        help='Domain profile (default: academic)')
    parser.add_argument('--skip-slides', default='', help='Slide numbers/ranges to exclude completely (e.g. 20)')
    parser.add_argument('--skip-layout-slides', default='',
                        help='Slide numbers/ranges to skip layout/card checks only while still auditing text (e.g. 1,2)')
    parser.add_argument('--max-chars', type=int, default=None, help='Override weighted text density threshold')
    parser.add_argument('--max-rounded', type=int, default=None, help='Override rounded card threshold')
    parser.add_argument('--fail-on', default='error', choices=['error', 'warning', 'none'],
                        help='Minimum severity returning non-zero exit code (default: error)')
    args = parser.parse_args()

    skip = parse_skip_set(args.skip_slides)
    skip_layout = parse_skip_set(args.skip_layout_slides)
    findings, total_slides, audited_count = audit_deck(
        args.pptx_path, args.profile, skip, skip_layout, args.max_chars, args.max_rounded
    )

    print(safe_str(f'Auditing: {args.pptx_path} ({total_slides} total, {audited_count} audited, profile={args.profile})'))
    if skip:
        print(f'Skipped slides (all checks): {sorted(skip)}')
    if skip_layout:
        print(f'Skipped layout-only slides: {sorted(skip_layout)}')
    print('=' * 72)

    by_slide: Dict[int, List[Finding]] = {}
    for f in findings:
        by_slide.setdefault(f.slide, []).append(f)

    for s_no in sorted(by_slide.keys()):
        header = 'Deck-Level:' if s_no == 0 else f'Slide {s_no:02d}:'
        print(header)
        for f in by_slide[s_no]:
            print(safe_str(f'  [{f.severity:<7}] ({f.location}) {f.message}'))

    err_cnt = sum(1 for f in findings if f.severity == 'ERROR')
    warn_cnt = sum(1 for f in findings if f.severity == 'WARNING')
    info_cnt = sum(1 for f in findings if f.severity == 'INFO')

    print('=' * 72)
    print(f'Summary: ERROR={err_cnt}, WARNING={warn_cnt}, INFO={info_cnt}')

    if audited_count == 0:
        return 2
    if args.fail_on == 'error' and err_cnt > 0:
        return 1
    if args.fail_on == 'warning' and (err_cnt > 0 or warn_cnt > 0):
        return 1
    if err_cnt == 0 and warn_cnt == 0 and info_cnt == 0:
        print('PASS: 0 flags detected.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
