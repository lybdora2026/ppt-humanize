# Deck-Level Visual & Narrative QA Checklist

Run automated checks first (`audit_ai_smell.py` and `compare_decks.py`), then
verify these deck-level qualities that pure per-slide regex cannot fully judge.

---

## 1. Cross-Slide Narrative Coherence（跨页叙事逻辑）

- [ ] **Question-to-Answer Closure**: Every research question or problem raised
      in the opening slides is explicitly answered in the results/conclusions.
- [ ] **Method-to-Result Alignment**: The exact model/method selected in the
      methodology section matches the one evaluated in downstream experiments
      and conclusions (no silent model switches between sections).
- [ ] **Evidence-Backed Conclusions**: Every summary claim cites or matches a
      concrete table, figure, or derivation shown earlier in the deck.
- [ ] **Zero Cross-Slide Redundancy**: Adjacent slides do not repeat the same
      paragraph or conclusion in slightly reworded form.
- [ ] **Terminology & Notation Consistency**: The same variable, metric, model
      name, and dataset split uses one consistent term throughout the deck.
- [ ] **No Filler Transitions**: Divider slides serve genuine structural shifts
      rather than padding slide count.
- [ ] **Concrete, Honest Limitations**: Limitations point to specific data,
      assumption, or boundary constraints—not generic boilerplate ("未来可以收集更多数据、尝试深度学习").

---

## 2. Source Preservation & Integrity（修改前后核对）

- [ ] Original source file untouched (unless user explicitly requested in-place
      overwrite).
- [ ] Slide count, master theme, speaker notes, hyperlinks, and editable native
      charts match expectations (`compare_decks.py` diff reviewed).
- [ ] All numeric figures, units, and denominators match source evidence with
      zero fabricated values.

---

## 3. Visual Inspection（渲染图目视检查）

- [ ] No text overflow, clipped lines, or awkward single-character orphan wraps.
- [ ] No overlapping labels on charts or tables.
- [ ] Generous margins and whitespace; hierarchy is readable from the back row.
- [ ] Consecutive content slides show organic layout variety (not a monotonous
      chain of identical boxes).
