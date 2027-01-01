# Layout Patterns & Visual Restraint

The goal is **visual clarity and natural variety**—NOT replacing AI dashboards
with a single rigid minimalist template where every slide looks identical.

---

## 1. What Constitutes True "Card-Nesting" vs. Legitimate Diagrams

- **True Card-Nesting (Avoid)**:
  - A large filled/bordered rounded rectangle containing smaller tinted rounded
    sub-cards or colored rounded header strips.
  - Wrapping every paragraph, table, or chart in its own decorative rounded
    frame when the slide canvas already separates them cleanly.
- **Legitimate Visual Structure (Preserve)**:
  - **Flowcharts / Pipelines**: Independent equal-sized process nodes connected
    by arrows/connectors along a clear flow axis (with no enclosing outer card).
  - **Template-Native TOC / Dividers**: Official university or corporate master
    elements (keep untouched and pass `--skip-slides` during audits).
  - **Single Highlight Callout**: Occasional subtle callout for one genuinely
    pivotal equation, caveat, or executive decision (not on every slide).

---

## 2. Varying Layouts Organically Across Consecutive Slides

Avoid repeating the exact same grid or split ratio on 3+ consecutive content
slides. Match layout to information structure:

| Information Type | Clean Layout Option |
| :--- | :--- |
| Problem & Scope | Asymmetric split (narrative + constraints on left; crisp numbered workflow on right) |
| Experimental Comparison | Full-width three-line table on top; concise error/ablation takeaways below |
| Single Key Chart | Generous plot (55–65% width) on clean canvas + 2–4 concise plain bullets beside it |
| Mathematical Model | Clean display equations with symbol definitions on left; geometric intuition figure on right |
| Two-Option Trade-off | Side-by-side comparison separated by whitespace or one thin vertical hairline |
| Executive / Business Metrics (`business` profile) | Clean top metric strip (no heavy nested boxes) + supporting trend visual below |
| Summary & Limitations | Two uncluttered vertical sections separated by whitespace or a single hairline |

---

## 3. Chart & Table Hygiene

- **Three-Line Academic Tables**: Top thick border, thin header separator, bottom
  thick border; no vertical gridlines; at most subtle light shading on one key
  summary/selected row.
- **Uncluttered Native Charts**: Keep charts editable when present in the
  source deck. Remove unnecessary chartjunk, keep titles descriptive (never
  promotional), and avoid oversized annotation bubbles obscuring curves.
- **Color Restraint**: Anchor on the template's primary color + dark charcoal
  text + at most 1 muted accent color (unless multi-series charts require a
  disciplined qualitative palette).
