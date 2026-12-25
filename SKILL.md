---
name: presentation-diagram-architect
description: >-
  Designs editorial Canva-ready 16:9 PowerPoint decks (.pptx) from Canva templates or
  visual references (ref-to-pptx), native Draw.io diagrams (.drawio + PNG/SVG), and
  visual render QA contact sheets. Use when building technical pitch decks, project
  presentations, or system diagrams.
license: MIT
compatibility: Python (python-pptx, Pillow), Microsoft PowerPoint COM or LibreOffice, PptxGenJS, Draw.io CLI, Canva MCP
metadata:
  author: Henry
  version: "2.0.0"
  category: office-and-documents
allowed-tools: read_file write_file edit_file run_command
---

# Presentation & Diagram Architect

## Overview

Transforms Canva templates, visual design references (`ref-to-pptx`), or raw specs into cohesive, agency-grade 16:9 `.pptx` decks and `.drawio` architecture diagrams—verified through deterministic geometry audits and real rendered `contact_sheet.png` visual inspection.

Follow `references/shared/git-policy.md` for commits. See [canva-and-ref-to-pptx-archetypes.md](references/canva-and-ref-to-pptx-archetypes.md), [drawio-xml-and-pptx-patterns.md](references/drawio-xml-and-pptx-patterns.md), [pre-flight-deck-audit.md](checklists/pre-flight-deck-audit.md), and [eval-cases.md](references/eval-cases.md).

## When to Use

- **Use when:** Building pitch decks, client/corporate presentations, Canva-template `.pptx` decks, `ref-to-pptx` visual clones, or `.drawio`/SVG architecture diagrams.
- **NOT for:** Pure K-12 Công văn 5512 lesson plans (use `k12-curriculum-knowledge-architect`) or Word/PDF papers (`docx-math-typesetter`, `pdf-academic-typesetter`).

## Core Process

### Gate 1: Reference / Canva Template Deconstruction
Choose the matching mode in [canva-and-ref-to-pptx-archetypes.md](references/canva-and-ref-to-pptx-archetypes.md):
- **Mode A (Live Canva):** Use `canva-agent-guide`, `canva-autofill`, or `canva-edit-design` directly on Canva links/Brand Templates.
- **Mode B (Canva/Existing `.pptx` Cloning):** Run `python scripts/inspect_pptx_template.py <tpl.pptx> --json` to extract exact coordinates, `est_max_chars`, fonts, and colors. Duplicate slides with `clone_template_slide()` so original vector art and backgrounds stay 100% intact.
- **Mode C (`ref-to-pptx` Visual Reference):** Extract `60-30-10` palette, typography pairing, and card geometry from reference images/PDFs; never fall back to default Office blue (`#4472C4`).

### Gate 2: Editorial Layout Choreography
- Never place identical layouts on consecutive slides; alternate across the 10 Editorial Archetypes (`01-editorial-cover` .. `10-closing-roadmap-cta`) on a `13.333" × 7.5"` 12-column grid (`0.65"` margins, `>= 28%` whitespace).
- Write assertion-led headlines, limit cards to `<= 35` words, and use Vietnamese-safe fonts (`Be Vietnam Pro`, `Plus Jakarta Sans`, `Segoe UI`).

### Gate 3: Native Diagrams & Proportional Media
- Author `.drawio` XML (`whiteSpace=wrap;html=1;`, `>= 40px` horizontal / `>= 35px` vertical gutters) and export via `draw.io.exe -x -f png -o "<out>" "<in>"`, or render clean inline SVG explainers.
- Fit all images proportionally via `min(max_w / iw, max_h / ih)` (Pillow verified `>= 800px`)—never stretch.

### Gate 4: Programmatic Deck Assembly
- Use `python-pptx` (`clone_template_slide` + `add_pic_fit`) when cloning templates, or `PptxGenJS` / `python-pptx` grid helpers for bespoke decks (in `PptxGenJS`, omit `#` on hex colors and avoid 8-char alpha hex).

### Gate 5: Mandatory Visual Render & Critique Loop
1. Run `python scripts/inspect_pptx_template.py <deck.pptx> --audit` (`0` errors required).
2. Run `python scripts/render_pptx_qa.py <deck.pptx> --out-dir <scratch_dir>` to export slide PNGs via PowerPoint/LibreOffice and stitch `contact_sheet.png`.
3. Open `contact_sheet.png` with `read_file` to inspect alignment, contrast, whitespace, and Vietnamese text wrapping; execute 1–2 polish passes before delivery and purge scratch files from the project root.

## Common Rationalizations

| Excuse | Rebuttal |
| :--- | :--- |
| "Build plain bullet slides from scratch instead of cloning the Canva `.pptx`." | Rebuilding from scratch destroys template art; use `inspect_pptx_template.py` + `clone_template_slide()`. |
| "`python-pptx` saved with no exception, so the slides look great." | Code cannot see overlapping text, clipped Vietnamese accents, or cramped cards; always inspect `contact_sheet.png`. |

## Red Flags

- Repeating the same bullet-list layout on consecutive slides or exceeding `35` words per card.
- Skipping `inspect_pptx_template.py --audit` or delivering a deck without inspecting `contact_sheet.png`.
- Leaving temporary scripts or PNG render folders inside the deliverable project directory.

## Verification

- [ ] `inspect_pptx_template.py --audit` passes with `0` errors and `contact_sheet.png` is visually verified via `read_file`.
- [ ] All 10 items in [pre-flight-deck-audit.md](checklists/pre-flight-deck-audit.md) and scenarios in [eval-cases.md](references/eval-cases.md) pass.
