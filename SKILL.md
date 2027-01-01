---
name: ppt-humanize
description: >-
  Audit and refine PowerPoint (.pptx) presentations to reduce formulaic
  AI-generated language, repetitive card layouts, excessive decoration, and
  unsupported claims. Use when the user requests PPT humanization, academic
  polishing, visual cleanup, or removal of AI-generated patterns. When used
  alongside another presentation skill, preserve the user's chosen design
  direction, template, and factual content.
---

# PPT Humanize (通用 PPT 去 AI 味审查与精炼工作流)

`ppt-humanize` is a **factual, linguistic, and visual quality refinement
layer** for PowerPoint decks. It reduces recognizable LLM patterns while
preserving source facts, user intent, and the chosen template—without forcing
every presentation into a single uniform style.

---

## Rule 0. Factual Integrity（事实保真 · 最高优先级）

- **Never invent** numbers, experimental settings, baselines, datasets,
  citations, or causal explanations.
- **Preserve original** metrics, units, signs, denominators, comparison
  targets, and uncertainty/caveats.
- **Never convert** percentages into percentage points, or substitute one metric
  for another (e.g., do not rewrite "review cost -40%" as "workload -40%").
- If supporting evidence is missing, use conservative wording or flag it as
  `[待补充/需核对]` rather than fabricating specifics.
- **Factual accuracy always takes precedence over stylistic polish.**

See [references/factual-integrity.md](./references/factual-integrity.md).

---

## Task Modes（按需求选择执行模式）

Match the mode to what the user actually asked—do not modify files when only an
audit was requested:

| Mode | Trigger | Behavior |
| :--- | :--- | :--- |
| `audit-only` | "检查 AI 味" / "找出排版和文案问题" / "提修改建议" | Run auditor + manual semantic/visual review; output actionable issue list without modifying `.pptx` files |
| `refine` | "去掉 AI 味" / "优化这份 PPT" / "学术化润色" | Audit baseline → refine into a **new** `.pptx` file → verify with `audit_ai_smell.py` & `compare_decks.py` → visual inspection |
| `verify` | "对比原稿和修改稿" / "核查有没有改错数据" | Run `compare_decks.py` + Level 3 semantic fidelity review |
| `assist` | Paired with another PPT design/authoring skill | Enforce Rule 0, linguistic restraint, and layout hygiene while preserving the chosen design direction and template |

---

## Source Protection & Interoperability（原文件保护与兼容性）

- **Preserve the original file by default**: Save the refined deck as a new
  file (e.g., `<name>_refined.pptx`) unless the user explicitly asks to
  overwrite in-place.
- **Edit existing objects first**: Prefer in-place edits of existing shapes,
  tables, and charts rather than rebuilding whole slides, preserving slide
  masters, themes, animations, speaker notes, hyperlinks, and editable native
  charts.
- **Respect explicit user style choices**: Preserve the user's chosen visual
  direction, cover page, custom footers, and manual edits.
- **Verify integrity after edits**: Run `compare_decks.py` to confirm slide
  count, layouts, native charts/tables/links/notes, and numeric/unit/metric
  fidelity.

---

## Core Quality Dimensions

1. **Language & Narrative Substance**
   - Strip hype buzzwords, tour-guide meta-text, and hollow formulaic templates
     (`不仅……更……`, `为……提供有力支撑`, `在……背景下`, repetitive `四字加粗：……`).
   - Do **not** force artificial symmetry or "rule of three" (two findings stay
     two; four experiments stay four—never invent a filler point for balance).
   - Remove redundant bottom summary banners that merely repeat the chart/body
     without adding new information.
   - Prefer informative, evidence-backed titles (conclusion or quantitative
     conclusion titles **only when directly supported by original data**).
   - Respect domain exemptions (e.g., `闭环控制`, `n!` / `n → ∞`, quoted
     interview questions, benchmark table `✓`/`✗`).
   - Details: [references/style-rewriting-guide.md](./references/style-rewriting-guide.md).

2. **Visual Restraint & Layout Variety**
   - Eliminate true nested cards (both explicit-fill and theme-styled
     containers), redundant colored title strips, and repetitive grids.
   - Distinguish genuine connected flowcharts from KPI metric rows and nested
     card layouts.
   - Vary layouts organically to fit content rather than applying one rigid
     layout to every slide.
   - Details: [references/layout-patterns.md](./references/layout-patterns.md).

3. **Profile-Aware Standards (`--profile`)**
   - Choose the scenario profile matching the deck: `academic` (default),
     `modeling`, `business`, or `teaching`.
   - Details: [references/domain-profiles.md](./references/domain-profiles.md).

4. **Deck-Level Narrative & Visual QA**
   - Check cross-slide coherence: raised questions answered, method matched to
     results, consistent terminology/symbols, no filler dividers, concrete
     limitations.
   - Checklist: [references/visual-qa-checklist.md](./references/visual-qa-checklist.md).

---

## Standard Workflow

All thresholds, buzzword lists, formulaic patterns, and exemptions live in one
source of truth: [config/rules.json](./config/rules.json).

1. **Audit All Slides by Default**
   ```bash
   python "<skill_dir>/scripts/audit_ai_smell.py" "<source.pptx>" --profile academic
   ```
   - Do **not** blindly skip slides `1,2`—cover titles or slide 2 may contain
     hype wording or factual text.
   - Only pass `--skip-layout-slides <nums>` for confirmed template-native
     cover/TOC/divider pages (this skips layout/card checks on those slides
     while **still checking their titles and text**), or `--skip-slides <nums>`
     only when a page should be excluded completely.
   - Severity levels: `ERROR` (must fix), `WARNING` (review in context),
     `INFO` (style suggestion).

2. **Refine Safely (`refine` mode)**
   - Apply edits while observing **Rule 0 (Factual Integrity)** and
     **Source Protection**.
   - Keep spoken intuition/transitions in a separate script if needed; keep
     slides concise and evidence-first.

3. **Post-Edit Automated Verification**
   ```bash
   python "<skill_dir>/scripts/audit_ai_smell.py" "<refined.pptx>" --profile academic --fail-on error
   python "<skill_dir>/scripts/compare_decks.py" "<source.pptx>" "<refined.pptx>" --profile academic
   ```
   - Confirm `audit_ai_smell.py` returns `ERROR = 0` and review remaining
     `WARNING`s in context.
   - Review every diff reported by `compare_decks.py` (Level 1 numbers/signs/
     units/counts, Level 2 metric-value bindings/tables/native chart series,
     and object/layout/note/hyperlink integrity).

4. **Semantic & Rendered Visual Inspection**
   - Perform Level 3 semantic review (comparison targets, causal claims,
     statistical significance, qualifiers) against the original source.
   - Render slides and inspect against
     [references/visual-qa-checklist.md](./references/visual-qa-checklist.md).

---

## Automated Audit Limitations

A clean automated audit does **not** establish factual accuracy or visual
quality. The scripts cannot fully verify:
- Semantic equivalence of rewritten claims, comparison targets, or causal
  interpretation
- Statistical validity and proper use of statistical significance ("显著")
- Text and numbers embedded inside raster images (`.png` / `.jpg`)
- Complex mathematical equations (OMML) and SmartArt diagrams
- Actual rendered text overflow, clipping, overlapping labels, and visual
  hierarchy

Always perform source-grounded semantic review and rendered visual inspection
before final delivery.
