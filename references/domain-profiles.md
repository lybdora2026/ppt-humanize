# Domain Profiles (`--profile`)

Different presentation settings have different conventions. Select the profile
that matches the user's goal when running `scripts/audit_ai_smell.py`.
Exact numeric thresholds are stored in [config/rules.json](../config/rules.json).

---

## Profile Comparison

| Setting | `academic` (Default) | `modeling` | `business` | `teaching` |
| :--- | :--- | :--- | :--- | :--- |
| Primary Use | Thesis/proposal defense, paper talks, seminar reports | Math modeling, ML/engineering benchmarks | Executive reviews, project updates, commercial pitches | Classroom lectures, tutorials, workshops |
| Math & Formula Symbols (`n!`, `→`, `∞`) | Allowed | Allowed | Allowed as needed | Allowed |
| Table Checkmarks & Metric Arrows (`✓`, `↑/↓`) | Allowed in tables | Allowed in tables | Allowed in tables | Allowed in tables |
| Question Titles | Flagged (`WARNING`) | Flagged (`WARNING`) | Allowed | Allowed |
| KPI Big-Number Row | Flagged (`WARNING`) | Flagged (`WARNING`) | Allowed | Flagged (`WARNING`) |
| Weighted Text Density Limit | `<= 340` | `<= 360` | `<= 300` | `<= 340` |
| Factual Integrity (Rule 0) | Strict | Strict | Strict | Strict |
| Primary Focus | Evidence, citations, exact claims | Formulations, assumptions, ablation clarity | Decision clarity, concise takeaways | Comprehension, pacing, guided prompts |

---

## Weighted Density Heuristic

Simple raw character counts falsely penalize slides containing compact data
tables or multi-term formulas. The auditor weights text by context:
- Body prose text: weight `1.0`
- Table cell text: weight `0.45` (numbers and short headers are scanned, not read as prose)
- Native chart labels/titles: weight `0.35`
- Small footnotes/captions (`<= 10.5pt`): weight `0.5`

Flagging density as `INFO` rather than `ERROR` ensures authors trim bloated
prose without deleting essential benchmark tables.
