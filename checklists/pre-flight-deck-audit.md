# Pre-Flight Presentation & Diagram Audit Checklist

Verify all 10 items before delivering any presentation package:

- [ ] **1. Mode & Template DNA:** Canva MCP/CLI, `.pptx` template cloning (`inspect_pptx_template.py --json`), or `ref-to-pptx` visual tokens extracted before layout.
- [ ] **2. Anti-Slop Variety:** Zero consecutive identical slide layouts; assertion-led titles; `<= 35` words per card; `>= 28%` whitespace.
- [ ] **3. Vietnamese & Font Integrity:** Standard sans-serif/Vietnamese-safe fonts (`Be Vietnam Pro`, `Plus Jakarta Sans`, `Segoe UI`), minimum `10pt` body/caption size.
- [ ] **4. Native Draw.io / Vector Sources:** Every architecture diagram has `.drawio` + `.png` (or clean vector SVG) with zero overlapping labels.
- [ ] **5. Proportional Media:** All images verified via Pillow (`>= 800px` for hero/decor) and scaled proportionally via `min(max_w/iw, max_h/ih)`.
- [ ] **6. Zero Geometry Defects:** `python scripts/inspect_pptx_template.py <deck.pptx> --audit` passes with `0` errors (no out-of-bounds shapes, no AABB text overlap).
- [ ] **7. Visual Contact Sheet Inspected:** `python scripts/render_pptx_qa.py <deck.pptx> --out-dir <tmp>` executed and `contact_sheet.png` visually inspected via `read_file`.
- [ ] **8. Creative Polish Pass:** At least 1 post-render visual refinement pass applied (spacing, contrast, alignment, hierarchy).
- [ ] **9. Canva Portability:** 16:9 (`13.333 x 7.5` in), native shapes/tables (no unsupported SmartArt).
- [ ] **10. Clean Workspace:** Zero temporary `.tmp`, `.bak`, or scratch scripts left in the deliverables folder.
