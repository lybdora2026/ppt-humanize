# Rule 0: Factual Integrity（事实保真规范）

Stylistic polishing must never degrade factual accuracy. Every claim on a
refined slide must trace directly to the user's source deck, report, data, or
explicitly provided notes.

---

## Non-Negotiable Rules

1. **Zero Fabrication**
   - Never invent numbers, sample sizes, split names (e.g., adding "validation
     set" when the source only says "experiment"), feature types, baselines,
     citations, or causal explanations.
2. **Exact Metric, Sign, Unit & Denominator Preservation**
   - Preserve the exact sign (`+` / `-`), numeric precision, unit (`ms` vs `s`),
     denominator, and comparison baseline.
   - Never swap values across metrics, models, or table cells.
   - Never substitute one metric for another:
     - Wrong: `审核成本降低 40%` → `审核工作量减少约 40%` (cost != workload).
     - Right: `人工审核成本降低 40%` (preserves original metric and number).
   - Never confuse **relative percentage change** with **percentage points**
     (e.g., accuracy moving from 80% to 84% is `+4 个百分点` or `+5% 相对提升`).
3. **Preserve Uncertainty, Scope & Statistical Significance**
   - Keep qualifiers such as "在给定假设下", "未观测测试真值", "小样本条件下",
     "估计值", or confidence intervals intact.
   - In academic decks, distinguish rhetorical "显著" from **statistical
     significance**: if the source reports a statistical test (e.g., `p < 0.05`,
     t-test, ANOVA), retain the statistical significance statement rather than
     stripping it out.
4. **Handle Missing Evidence Honestly**
   - When the source text is vague (e.g., `显著提升预测精度`) and no concrete
     number, method, or baseline is given in the source materials:
     - Wrong: `多特征融合后预测精度较基线提高` *(introduces unsupported method and baseline)*.
     - Right (conservative): `预测精度有所提高` or `预测精度有所提高 [待补充具体指标与基线]`.
   - Only add `较基线` or feature/method specifics when explicitly backed by
     the source material.
5. **Three-Level Post-Edit Verification**
   - **Level 1 (Automated)**: Exact numbers, signs, units, precision, and
     occurrence counts (`scripts/compare_decks.py`).
   - **Level 2 (Automated)**: Metric-to-number bindings, table cell values, and
     editable native chart series data (`scripts/compare_decks.py`).
   - **Level 3 (Model / Human Semantic Review)**: Comparison targets, causal
     direction, statistical significance, and scope qualifiers against the
     source materials.
