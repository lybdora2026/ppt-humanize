#!/usr/bin/env python3
"""
Comprehensive 22-case regression test suite for ppt-humanize.

Covers:
01-09: Core domain exemptions, teaching profile, Windows Emoji safety,
       explicit nesting, native chart title hype, unified rules/formulaic/summary bar,
       dynamic --max-rounded, exit codes & empty audit guard, fabricated number catch.
10-15: P0 factual & object integrity (sign flip, unit change, metric swap,
       thousands equivalence 10,000==10000, native chart series data diff,
       table drop + hyperlink URL swap + notes edit + layout change + exit code).
16-22: P1/P2 accuracy (theme-inherited card nesting, Chinese title placeholder,
       English exclamation vs Chinese-adjacent factorial, KPI row vs flowchart,
       overlapping buzzword dedup, grouped scaled shape coordinates, --skip-layout-slides).
"""

import os
import subprocess
import sys
import tempfile
import unittest

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Inches, Pt

TESTS_DIR = os.path.dirname(os.path.abspath(__file__))
SCRIPTS_DIR = os.path.normpath(os.path.join(TESTS_DIR, '..', 'scripts'))
AUDIT_SCRIPT = os.path.join(SCRIPTS_DIR, 'audit_ai_smell.py')
COMPARE_SCRIPT = os.path.join(SCRIPTS_DIR, 'compare_decks.py')

if SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, SCRIPTS_DIR)

from audit_ai_smell import audit_deck
from compare_decks import compare_decks


def _new_blank_prs():
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)
    return prs


def _add_textbox(slide, left, top, w, h, text, pt=14):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(w), Inches(h))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.size = Pt(pt)
    return tb


def _add_shape(slide, shape_type, left, top, w, h, text='', explicit_fill=True, rgb=(0xEB, 0xF4, 0xFF)):
    sh = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(w), Inches(h))
    if explicit_fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor(*rgb)
    if text:
        sh.text_frame.paragraphs[0].text = text
    return sh


class TestPPTHumanizeSuite(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmpdir.cleanup()

    def _save(self, prs, name):
        p = os.path.join(self.tmpdir.name, name)
        prs.save(p)
        return p

    def _make_pair(self, before_text, after_text):
        p1 = _new_blank_prs()
        _add_textbox(p1.slides.add_slide(p1.slide_layouts[6]), 1, 2, 8, 1, before_text)
        p2 = _new_blank_prs()
        _add_textbox(p2.slides.add_slide(p2.slide_layouts[6]), 1, 2, 8, 1, after_text)
        return self._save(p1, 'before.pptx'), self._save(p2, 'after.pptx')

    def test_01_domain_exemptions_zero_false_positives(self):
        prs = _new_blank_prs()
        blank = prs.slide_layouts[6]

        s1 = prs.slides.add_slide(blank)
        _add_textbox(s1, 0.8, 0.4, 10, 0.6, '闭环控制系统的稳定性分析', pt=24)
        _add_textbox(s1, 0.8, 1.5, 10, 1.2, '本节分析线性定常闭环系统的极点配置与鲁棒稳定性。', pt=14)

        s2 = prs.slides.add_slide(blank)
        _add_textbox(s2, 0.8, 0.4, 10, 0.6, '组合计数与渐近性质', pt=24)
        _add_textbox(s2, 0.8, 1.5, 10, 1.5, '全排列数为 n!，当 k != 0 且 n → ∞ 时，误差趋近于零。', pt=14)

        s3 = prs.slides.add_slide(blank)
        _add_textbox(s3, 0.8, 0.4, 10, 0.6, '用户访谈记录摘录', pt=24)
        _add_textbox(s3, 0.8, 1.5, 10, 1.5, '受访教师原话：“自动评阅结果能否直接导出到教务系统？”', pt=14)

        s4 = prs.slides.add_slide(blank)
        _add_textbox(s4, 0.8, 0.4, 10, 0.6, '算法执行流程', pt=24)
        for i, lbl in enumerate(['数据输入', '特征提取', '模型推断', '结果输出']):
            x = 0.8 + i * 3.0
            _add_shape(s4, MSO_SHAPE.ROUNDED_RECTANGLE, x, 2.8, 2.1, 1.0, lbl)
            if i < 3:
                _add_shape(s4, MSO_SHAPE.RIGHT_ARROW, x + 2.2, 3.1, 0.65, 0.4)

        path = self._save(prs, 'exemptions.pptx')
        findings, _, audited = audit_deck(path, 'academic', set())
        self.assertEqual(audited, 4)
        errs_warns = [f for f in findings if f.severity in ('ERROR', 'WARNING')]
        self.assertEqual(errs_warns, [], f'Unexpected false positives: {errs_warns}')

    def test_02_teaching_profile_allows_question_title(self):
        prs = _new_blank_prs()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        _add_textbox(s1, 0.8, 0.4, 10, 0.6, '为什么梯度下降需要选择学习率？', pt=24)
        path = self._save(prs, 'teaching_q.pptx')

        f_acad, _, _ = audit_deck(path, 'academic', set())
        f_teach, _, _ = audit_deck(path, 'teaching', set())
        self.assertTrue(any('question title' in f.message.lower() for f in f_acad))
        self.assertFalse(any('question title' in f.message.lower() for f in f_teach))

    def test_03_windows_encoding_safe_with_emoji(self):
        prs = _new_blank_prs()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        _add_textbox(s1, 0.8, 1.0, 10, 1.0, '🚀 极速启动系统演示', pt=18)
        path = self._save(prs, 'emoji.pptx')

        proc = subprocess.run(
            [sys.executable, AUDIT_SCRIPT, path, '--fail-on', 'none'],
            capture_output=True, text=True, encoding='utf-8', errors='replace'
        )
        self.assertEqual(proc.returncode, 0, f'Crashed on emoji: {proc.stderr}')
        self.assertIn('Decorative symbol', proc.stdout)

    def test_04_true_geometric_card_nesting_detected(self):
        prs = _new_blank_prs()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        _add_shape(s1, MSO_SHAPE.ROUNDED_RECTANGLE, 1.0, 1.2, 8.0, 4.8, '')
        _add_shape(s1, MSO_SHAPE.RECTANGLE, 1.4, 1.8, 3.2, 3.2, '子卡片一')
        _add_shape(s1, MSO_SHAPE.RECTANGLE, 5.2, 1.8, 3.2, 3.2, '子卡片二')
        path = self._save(prs, 'nesting.pptx')

        findings, _, _ = audit_deck(path, 'academic', set())
        self.assertEqual(len([f for f in findings if 'True card nesting' in f.message]), 1)

    def test_05_native_chart_title_hype_detected(self):
        prs = _new_blank_prs()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        chart_data = CategoryChartData()
        chart_data.categories = ['基线', '本文方法']
        chart_data.add_series('准确率', (80.0, 95.0))
        ch = s1.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(6), Inches(4), chart_data)
        ch.chart.has_title = True
        ch.chart.chart_title.text_frame.text = '惊艳！全面碾压基线！'
        path = self._save(prs, 'chart_hype.pptx')

        findings, _, _ = audit_deck(path, 'academic', set())
        chart_errs = [f for f in findings if f.severity == 'ERROR' and f.location.startswith('Chart:')]
        self.assertGreaterEqual(len(chart_errs), 2)

    def test_06_unified_rules_and_formulaic_and_summary_bar(self):
        prs = _new_blank_prs()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        _add_textbox(s1, 0.8, 1.2, 10, 1.0, '先看上表，本方案覆盖全链路处理。', pt=14)
        _add_textbox(s1, 0.8, 2.2, 10, 1.0, '该方法不仅降低了计算开销，更实现了精度的提升，为后续研究提供有力支撑。', pt=14)
        _add_shape(s1, MSO_SHAPE.ROUNDED_RECTANGLE, 0.8, 5.8, 11.5, 0.9, '核心结论：本研究有效提升性能。')
        path = self._save(prs, 'formulaic.pptx')

        findings, _, _ = audit_deck(path, 'academic', set())
        msgs = '\n'.join(f.message for f in findings)
        for token in ('全链路', '先看上表', '不仅……更/而且……', '为……提供有力支撑/保障', 'Bottom summary banner'):
            self.assertIn(token, msgs)

    def test_07_dynamic_max_rounded_respected_in_monotony(self):
        prs = _new_blank_prs()
        for _ in range(3):
            s = prs.slides.add_slide(prs.slide_layouts[6])
            sizes = [(1.0, 1.2, 2.0, 1.1), (3.5, 1.2, 3.4, 1.6), (7.5, 1.2, 4.2, 2.0),
                     (1.0, 3.8, 5.0, 1.4), (6.5, 4.2, 3.1, 2.1)]
            for idx_b, (l, t, w, h) in enumerate(sizes):
                _add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h, f'较长的段落文字说明块内容示例编号{idx_b}')
        path = self._save(prs, 'monotony.pptx')

        f_strict, _, _ = audit_deck(path, 'academic', set(), max_rounded_override=4)
        f_relaxed, _, _ = audit_deck(path, 'academic', set(), max_rounded_override=6)
        self.assertTrue(any('consecutive slides' in f.message for f in f_strict))
        self.assertFalse(any('consecutive slides' in f.message for f in f_relaxed))

    def test_08_exit_codes_and_empty_audit_guard(self):
        prs = _new_blank_prs()
        _add_textbox(prs.slides.add_slide(prs.slide_layouts[6]), 0.8, 1.0, 10, 1.0, '通过赋能业务提升效率。', pt=14)
        path = self._save(prs, 'exit_codes.pptx')

        p_empty = subprocess.run([sys.executable, AUDIT_SCRIPT, path, '--skip-slides', '1'],
                                 capture_output=True, text=True, encoding='utf-8', errors='replace')
        self.assertEqual(p_empty.returncode, 2)
        self.assertIn('No slides were audited', p_empty.stdout)

        p_err = subprocess.run([sys.executable, AUDIT_SCRIPT, path, '--fail-on', 'error'],
                               capture_output=True, text=True, encoding='utf-8', errors='replace')
        p_warn = subprocess.run([sys.executable, AUDIT_SCRIPT, path, '--fail-on', 'warning'],
                                capture_output=True, text=True, encoding='utf-8', errors='replace')
        self.assertEqual(p_err.returncode, 0)
        self.assertEqual(p_warn.returncode, 1)

    def test_09_compare_decks_catches_fabricated_number_and_count_drop(self):
        p1, p2 = self._make_pair('甲 40%，乙 40%', '甲 40%')
        issues, _ = compare_decks(p1, p2, 'academic', set())
        self.assertGreater(issues, 0)

    def test_10_sign_flip_detected(self):
        p1, p2 = self._make_pair('变化率 -5%', '变化率 +5%')
        issues, _ = compare_decks(p1, p2, 'academic', set())
        self.assertGreater(issues, 0)

    def test_11_unit_change_detected(self):
        p1, p2 = self._make_pair('延迟 20 ms', '延迟 20 s')
        issues, _ = compare_decks(p1, p2, 'academic', set())
        self.assertGreater(issues, 0)

    def test_12_metric_value_swap_detected(self):
        p1, p2 = self._make_pair('甲 80%，乙 90%', '甲 90%，乙 80%')
        issues, _ = compare_decks(p1, p2, 'academic', set())
        self.assertGreater(issues, 0)

    def test_13_thousands_separator_equivalence_no_false_positive(self):
        p1, p2 = self._make_pair('样本共 10,000 条', '样本共 10000 条')
        issues, _ = compare_decks(p1, p2, 'academic', set())
        self.assertEqual(issues, 0)

    def test_14_native_chart_series_data_change_detected(self):
        p1, p2 = _new_blank_prs(), _new_blank_prs()
        for prs, val in ((p1, 95), (p2, 99)):
            s = prs.slides.add_slide(prs.slide_layouts[6])
            data = CategoryChartData()
            data.categories = ['模型甲', '模型乙']
            data.add_series('准确率（%）', (80, val))
            s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(7), Inches(4), data)
        f1, f2 = self._save(p1, 'c1.pptx'), self._save(p2, 'c2.pptx')
        issues, _ = compare_decks(f1, f2, 'academic', set())
        self.assertGreater(issues, 0)

    def test_15_object_table_link_notes_layout_and_exit_code(self):
        p1, p2 = _new_blank_prs(), _new_blank_prs()
        # Slide 1: table deleted
        s1a = p1.slides.add_slide(p1.slide_layouts[6])
        s1a.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(4), Inches(1)).table.cell(0, 0).text = '来源'
        p2.slides.add_slide(p2.slide_layouts[6])
        # Slide 2: hyperlink target swapped
        s2a = p1.slides.add_slide(p1.slide_layouts[6])
        _add_textbox(s2a, 1, 1, 5, 1, '报告').text_frame.paragraphs[0].runs[0].hyperlink.address = 'https://example.org/a'
        s2b = p2.slides.add_slide(p2.slide_layouts[6])
        _add_textbox(s2b, 1, 1, 5, 1, '报告').text_frame.paragraphs[0].runs[0].hyperlink.address = 'https://example.org/b'
        # Slide 3: notes edited
        s3a = p1.slides.add_slide(p1.slide_layouts[6])
        s3a.notes_slide.notes_text_frame.text = '尚未验证'
        s3b = p2.slides.add_slide(p2.slide_layouts[6])
        s3b.notes_slide.notes_text_frame.text = '已验证'
        # Slide 4: layout changed
        p1.slides.add_slide(p1.slide_layouts[6])
        p2.slides.add_slide(p2.slide_layouts[5])

        f1, f2 = self._save(p1, 'obj1.pptx'), self._save(p2, 'obj2.pptx')
        proc = subprocess.run([sys.executable, COMPARE_SCRIPT, f1, f2],
                              capture_output=True, text=True, encoding='utf-8', errors='replace')
        self.assertEqual(proc.returncode, 1)
        for expected in ('Table removed', 'Hyperlink target changed', 'Speaker notes modified', 'Layout changed'):
            self.assertIn(expected, proc.stdout)

    def test_16_theme_inherited_card_nesting_detected(self):
        prs = _new_blank_prs()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        # Theme-default shapes (explicit_fill=False)
        for coords in [(0.5, 0.5, 9, 6), (1, 1, 3, 2), (5, 1, 3, 2)]:
            _add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, *coords, explicit_fill=False)
        path = self._save(prs, 'theme_nest.pptx')

        findings, _, _ = audit_deck(path, 'academic', set())
        self.assertTrue(any('True card nesting' in f.message for f in findings))

    def test_17_chinese_title_placeholder_detected(self):
        prs = _new_blank_prs()
        for nm in ('标题 1', 'Title 1'):
            s = prs.slides.add_slide(prs.slide_layouts[5])
            s.shapes.title.name = nm
            s.shapes.title.text = '实验效果究竟如何？'
        path = self._save(prs, 'cn_title.pptx')

        findings, _, _ = audit_deck(path, 'academic', set())
        q_hits = [f for f in findings if 'question title' in f.message.lower()]
        self.assertEqual(len(q_hits), 2, f'Expected both Chinese and English titles flagged, got: {findings}')

    def test_18_english_exclamation_flagged_and_cn_adjacent_factorial_exempt(self):
        prs = _new_blank_prs()
        for title in ['Great results!', '全排列数为n!', '全排列数为 n!', '全排列数为 (k-1)!']:
            s = prs.slides.add_slide(prs.slide_layouts[6])
            _add_textbox(s, 1, 0.4, 8, 1, title, pt=26)
        path = self._save(prs, 'excl_math.pptx')

        findings, _, _ = audit_deck(path, 'academic', set())
        excl_slides = [f.slide for f in findings if 'Exclamation mark' in f.message]
        self.assertEqual(excl_slides, [1], f'Only Slide 1 should trigger exclamation flag, got: {findings}')

    def test_19_kpi_row_flagged_in_academic_allowed_in_business(self):
        prs = _new_blank_prs()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for i, label in enumerate(['收入 10 万', '成本 5 万', '利润 5 万', '毛利率 50%']):
            _add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.3 + 2.4 * i, 2, 2, 1, label)
        path = self._save(prs, 'kpi_row.pptx')

        f_acad, _, _ = audit_deck(path, 'academic', set())
        f_biz, _, _ = audit_deck(path, 'business', set())
        self.assertTrue(any('KPI metric card row' in f.message for f in f_acad))
        self.assertFalse(any('KPI metric card row' in f.message for f in f_biz))

    def test_20_overlapping_buzzword_deduplication(self):
        prs = _new_blank_prs()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        _add_textbox(s, 1, 2, 8, 1, '通过深度赋能实现全面碾压。', pt=16)
        path = self._save(prs, 'overlap.pptx')

        findings, _, _ = audit_deck(path, 'academic', set())
        phrase_hits = [f.message for f in findings if 'AI-smell phrase' in f.message]
        self.assertEqual(len(phrase_hits), 2, f'Should dedup 深度赋能/赋能 and 全面碾压/碾压, got: {phrase_hits}')
        joined = ' '.join(phrase_hits)
        self.assertIn('深度赋能', joined)
        self.assertIn('全面碾压', joined)

    def test_21_grouped_scaled_shape_coordinates_nesting(self):
        prs = _new_blank_prs()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        # Outer card at (1..9 in, 1..6 in)
        _add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, 1.0, 1.0, 8.0, 5.0, '')
        # Insert a translated+scaled group whose child lies INSIDE outer card after affine transform
        # Group placed at (2in, 2in), ext=(4in, 2in), chOff=(0,0), chExt=(8in, 4in) -> scale 0.5x
        # Child in group local coords: (1in, 1in, w=4in, h=2in) -> abs=(2.5in, 2.5in, w=2in, h=1in)
        grp_xml = parse_xml(f'''
        <p:grpSp {nsdecls("p", "a")}>
          <p:nvGrpSpPr>
            <p:cNvPr id="90" name="ScaledGroup"/>
            <p:cNvGrpSpPr/>
            <p:nvPr/>
          </p:nvGrpSpPr>
          <p:grpSpPr>
            <a:xfrm>
              <a:off x="{int(2*914400)}" y="{int(2*914400)}"/>
              <a:ext cx="{int(4*914400)}" cy="{int(2*914400)}"/>
              <a:chOff x="0" y="0"/>
              <a:chExt cx="{int(8*914400)}" cy="{int(4*914400)}"/>
            </a:xfrm>
          </p:grpSpPr>
          <p:sp>
            <p:nvSpPr>
              <p:cNvPr id="91" name="GroupedInnerCard"/>
              <p:cNvSpPr/>
              <p:nvPr/>
            </p:nvSpPr>
            <p:spPr>
              <a:xfrm>
                <a:off x="{int(1*914400)}" y="{int(1*914400)}"/>
                <a:ext cx="{int(4*914400)}" cy="{int(2*914400)}"/>
              </a:xfrm>
              <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
              <a:solidFill><a:srgbClr val="DCE6F2"/></a:solidFill>
            </p:spPr>
          </p:sp>
        </p:grpSp>
        ''')
        s.shapes._spTree.append(grp_xml)
        path = self._save(prs, 'grouped_scale.pptx')

        findings, _, _ = audit_deck(path, 'academic', set())
        self.assertTrue(any('GroupedInnerCard' in f.message for f in findings), f'Missed scaled group child: {findings}')

    def test_22_skip_layout_slides_still_audits_text(self):
        prs = _new_blank_prs()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        # Slide 1 has nested template cards AND a hype title
        _add_textbox(s1, 0.8, 0.3, 10, 0.8, '全面碾压基线的成果汇报！', pt=26)
        _add_shape(s1, MSO_SHAPE.ROUNDED_RECTANGLE, 1.0, 1.5, 8.0, 4.5, '')
        _add_shape(s1, MSO_SHAPE.RECTANGLE, 1.5, 2.0, 3.0, 3.0, '模板装饰')
        path = self._save(prs, 'skip_layout.pptx')

        findings, _, audited = audit_deck(path, 'academic', skip_slides=set(), skip_layout_slides={1})
        self.assertEqual(audited, 1)
        self.assertFalse(any('True card nesting' in f.message for f in findings))
        self.assertTrue(any('全面碾压' in f.message for f in findings))
        self.assertTrue(any('Exclamation mark' in f.message for f in findings))


if __name__ == '__main__':
    unittest.main(verbosity=2)
