# Universal PPT Style Rewriting Guide

All lexical rules here mirror [config/rules.json](../config/rules.json).
Every rewrite **must obey Rule 0 (Factual Integrity)**: remove hollow fluff
without inventing a single number, setting, or metric substitution.

---

## 1. Title Hierarchy (Raising Information Value Safely)

Choose the most informative title **that the source data strictly supports**:

| Level | Example | When to Use |
| :--- | :--- | :--- |
| Marketing (Avoid) | 模型表现惊艳，全面碾压基线！ | Never |
| Descriptive (Safe default) | 不同模型的预测性能比较 | When summarizing multi-dimensional results without one single takeaway |
| Qualitative Conclusion | 融合模型的预测误差最低 | When comparison ranking is verified in source data |
| Quantitative Conclusion | 融合模型较基线降低 12.3% 的预测误差 | **Only** when the exact metric (`12.3%`) and baseline exist in the source |

---

## 2. Faithful Bullet Rewriting (No Fabricated Data!)

**Source (AI-smell draft):**
- **数据规模：** 本研究采集了多来源历史样本共 10,000 条，覆盖五个主要业务场景。
- **核心优势：** 通过多特征融合显著提升预测精度，实现端到端无缝衔接。
- **落地价值：** 有效降低人工审核成本 40%，为实际部署提供全方位支撑！

**Bad Rewrite (Violates Rule 0 — invents specifics and swaps metrics):**
- ~~融合静态与动态特征后，验证集预测精度较单一基线提升 6.4%。~~ *(Fabricated feature types, split, baseline, and 6.4%)*
- ~~在相同人工预算下，审核工作量减少约 40%。~~ *(Swapped "cost" into "workload" and invented "same budget")*

**Good Rewrite (De-AI'd AND 100% Factually Faithful):**
- 样本来自多来源历史记录，共 10,000 条，覆盖五个业务场景。
- 采用多特征融合后预测精度有所提升（具体增幅待补充对比指标）。
- 人工审核成本降低 40%。

---

## 3. Stripping Formulaic LLM Sentence Templates

Treat these as context-sensitive review signals—keep only when genuinely
needed, otherwise replace with direct statements:

| Formulaic Pattern | Suggested Revision |
| :--- | :--- |
| 不仅……而且/更…… | State both concrete results directly without rhetorical pairing |
| 从……到……的跨越/跃升 | State the concrete before/after change or metric delta |
| 以……为核心，以……为抓手 | Name the actual method and mechanism used |
| 构建……体系 / 打造……格局 | Describe the concrete module, model, or deliverable |
| 为……提供有力支撑/保障 | State the specific downstream task or decision it feeds |
| 实现了……的有机统一 | State the concrete trade-off or quantitative relationship |
| 在……背景下 / 随着……不断发展 | Delete empty throat-clearing; open directly with the problem |
| 核心洞察 / 关键发现 / 价值升华 | Present the finding directly without self-congratulatory labels |

---

## 4. Content Organization Anti-Patterns

- **Never force "Rule of Three"**: Do not force every slide into 3 pain points,
  3 innovations, 3 advantages, or 3 future directions. Use exactly as many items
  as the evidence supports (2 stays 2; 4 stays 4). Never invent a filler item
  for visual symmetry.
- **Cut empty bottom summary bars**: Do not append a colored bottom banner on
  every slide that simply repeats the chart or offers an unsupported slogan
  (e.g., `核心结论：本方法有效提升性能，为后续研究奠定坚实基础`). Keep a
  takeaway line only when it adds synthesis or points to the next step.
- **Break repetitive "4-char bold + colon" lists**: Avoid 3+ consecutive
  bullets formatted as `四字加粗：完整解释句。`. Mix plain short clauses,
  natural prose bullets, or concise tables.

---

## 5. Context Exemptions (Do NOT Over-Flag Legitimate Domain Usage)

| Context | Legitimate Expressions to Preserve |
| :--- | :--- |
| Control / Systems Engineering | `闭环控制`, `闭环系统`, `闭环反馈`, `闭环稳定性` |
| Mathematics & Algorithms | `n!`, `(k-1)!`, `!=`, `n → ∞`, `f: X → Y` |
| Benchmark Tables | `✓` / `✗` for feature support, `RMSE↓` / `AUC↑` for metric direction |
| Flowcharts & Diagrams | Directional arrows, step connectors, independent numbered process nodes |
| Surveys & Interviews | Direct verbatim quotes containing question marks (`“……？”`) |
| Teaching / Lectures | Guiding question titles intended to engage students (`--profile teaching`) |
