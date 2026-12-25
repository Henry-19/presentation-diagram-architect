# Eval Cases — presentation-diagram-architect

1. **Scenario 1 (Canva `.pptx` Template Cloning):** User provides a Canva-exported `.pptx` template and asks to build a 6-slide Vietnamese company pitch deck matching the template's style.
   - **RED (without skill):** Agent builds plain white `python-pptx` bullet slides from scratch, ignoring the Canva template's vector shapes, colors, and fonts, and never visually inspects the output.
   - **GREEN (with skill):** Agent runs `scripts/inspect_pptx_template.py --json`, clones template slides via `clone_template_slide()`, replaces text within `est_max_chars`, runs `--audit` + `scripts/render_pptx_qa.py`, and inspects `contact_sheet.png` before delivery.

2. **Scenario 2 (`ref-to-pptx` From Visual Reference):** User uploads a design screenshot and asks for an executive SaaS deck from scratch.
   - **RED (without skill):** Agent uses default Office blue (`#4472C4`), repeats identical bullet layouts on 5 consecutive slides, and stretches screenshots.
   - **GREEN (with skill):** Agent extracts `60-30-10` tokens, mixes archetypes from `references/canva-and-ref-to-pptx-archetypes.md` (`01-editorial-cover`, `03-kpi-bento`, `04-asymmetric-split`, `06-comparison-matrix`), fits images proportionally, and verifies `contact_sheet.png`.

3. **Scenario 3 (Architecture Diagram + Visual QA Gate):** Deck includes a complex microservice/RAG architecture slide.
   - **RED (without skill):** Agent dumps 80 words of bullets onto the slide or leaves overlapping Draw.io labels.
   - **GREEN (with skill):** Agent authors a clean `.drawio` (`>= 40px` / `>= 35px` gutters), exports PNG via `draw.io.exe`, embeds it into `08-architecture-spotlight`, and confirms `0` overlaps via `--audit` + `contact_sheet.png`.
