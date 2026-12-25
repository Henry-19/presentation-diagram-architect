# Canva Template Cloning, `ref-to-pptx` & Editorial Slide Archetypes

## 1. Mode Selection Matrix (Pick the Right Pipeline First)

| Mode | When to Use | Core Workflow |
| :--- | :--- | :--- |
| **Mode A — Canva Native MCP / CLI** | User provides a live Canva link or Brand Template ID and wants edits inside Canva. | Pair with `canva-agent-guide`, `canva-autofill`, `canva-edit-design`, `canva-design-feedback`. |
| **Mode B — Canva-Exported / Existing `.pptx` Cloning** | User exports a Canva template as `.pptx` or supplies a corporate `.pptx` master. | Run `python scripts/inspect_pptx_template.py <tpl.pptx> --json`, preserve backgrounds/vector curves via `clone_template_slide(prs, idx)`, replace text within `est_max_chars`, fit images via `add_pic_fit()`. |
| **Mode C — Visual Reference (`ref-to-pptx`)** | User uploads a screenshot, PDF, or asks for a bespoke high-craft deck from scratch. | Deconstruct reference palette (`60-30-10`), typography pairing, margins, and card geometry -> assemble across the 10 Editorial Archetypes -> visually audit via `render_pptx_qa.py`. |

---

## 2. Anti-Slop Slide Design Tokens & Vietnamese Typography

- **Banned Cliches:** Default Office blue (`#4472C4`), pure `#000000` card borders, rainbow per-card colors, unstyled bullet lists, and repeating identical layouts on consecutive slides.
- **12-Column `13.333" × 7.5"` Grid Math:**
  - Safe margins: `margin_x = 0.65"`, `margin_y = 0.55"`, `content_w = 12.033"`, `gutter = 0.28"`, `footer_zone = 7.05"–7.50"`.
  - Keep `>= 28%` open whitespace, `1` core idea per slide, assertion-led headlines (`"Revenue grew 42% after automation"` instead of `"Revenue"`), and `<= 35` words per card.
- **Vietnamese-Safe Font Pairings:**
  - *Modern Tech / SaaS:* `Plus Jakarta Sans` or `Be Vietnam Pro` (headings) + `Inter` / `Segoe UI` (body) + `JetBrains Mono` (eyebrows/KPIs).
  - *Corporate / Executive:* `Montserrat` (headings) + `Segoe UI` / `Calibri` (body).
- **4 Curated Executive Palettes (`bg | surface | text | primary | accent`):**
  1. **Deep Editorial Navy/Teal:** `0F172A | 1E293B | F8FAFC | 0D9488 | F59E0B`
  2. **Warm Ivory & Espresso:** `FAF7F2 | FFFFFF | 1C1917 | B45309 | 0F766E`
  3. **Obsidian SaaS Indigo:** `09090B | 18181B | F4F4F5 | 6366F1 | 22D3EE`
  4. **Clean Academic Emerald:** `FFFFFF | F1F5F9 | 0F172A | 047857 | D97706`

---

## 3. Ten Editorial Slide Archetypes (`13.333" × 7.5"` Bounding Boxes)

1. **`01-editorial-cover`:** Left `7.2"` eyebrow + bold display title (`36–44pt`) + 2-line subtitle + metadata pill; Right `4.5"` framed hero visual or accent geometric panel.
2. **`02-section-divider`:** Full-bleed dark/brand canvas, oversized section index (`64pt` monospace `01`), crisp section title (`34pt`), 1-line framing takeaway.
3. **`03-kpi-bento`:** Top assertion title (`0.65", 0.55", 12.0", 0.8"`); 3–4 asymmetric bento cards (`y = 1.65"`, `h = 2.4"`–`5.0"`) with `40pt` KPI numeral + delta badge + 1-line insight.
4. **`04-asymmetric-split`:** Left `5.2"` structured narrative / 3 numbered takeaways; Right `6.4"` live screenshot, chart, or `.drawio` diagram.
5. **`05-three-pillar-cards`:** 3 equal cards (`w = 3.82"`, `gutter = 0.28"`, `y = 1.75"`, `h = 4.9"`) with top accent bar (`0.06"`), icon/number badge, bold title, `<= 35` words.
6. **`06-comparison-matrix`:** Native table (`y = 1.75"`, `w = 12.0"`) comparing *Current / Legacy* (muted) vs *Proposed / Target* (highlighted primary header).
7. **`07-process-timeline`:** Horizontal 4–5 stage chevron/node flow (`y = 2.3"`), connected arrows, milestone dates above, deliverables below.
8. **`08-architecture-spotlight`:** Full-width `10.8" × 4.6"` centered diagram frame (`y = 1.75"`) with 3 bottom callout pills (`y = 6.5"`).
9. **`09-quote-or-insight`:** Centered or offset high-contrast pull quote (`26–30pt`) with oversized quotation mark and attribution footer.
10. **`10-closing-roadmap-cta`:** Left `6.5"` 30/60/90-day next steps; Right `5.0"` decision summary card + contact/QR block.

---

## 4. `PptxGenJS` & `python-pptx` Hard Syntax Guardrails

- **`PptxGenJS`:** NEVER include `#` in hex strings (use `"0F172A"`, NOT `"#0F172A"`). NEVER use 8-char alpha hex (use `transparency: 15`). Pass a fresh options object per shape call so internal mutations do not bleed across slides.
- **`python-pptx`:** Use `clone_template_slide(prs, idx)` from `scripts/inspect_pptx_template.py` when duplicating Canva/template slides so background shapes and `rId` image links stay intact.
