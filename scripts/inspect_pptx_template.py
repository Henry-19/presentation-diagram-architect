"""Inspect, clone, and audit PowerPoint (.pptx) templates and generated decks."""

from __future__ import annotations

import argparse
import copy
import json
import sys
from collections import Counter
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

EMU_PER_INCH = 914400.0


def _emu_to_in(val: int | float | None) -> float:
    return round((val or 0) / EMU_PER_INCH, 3)


def _rgb_hex(color_obj) -> str | None:
    try:
        rgb = color_obj.rgb
        if isinstance(rgb, RGBColor):
            return f"#{rgb}"
    except Exception:
        pass
    return None


def _extract_shape_font_pt(shape) -> float | None:
    if not getattr(shape, "has_text_frame", False):
        return None
    sizes: list[float] = []
    for p in shape.text_frame.paragraphs:
        if p.font.size:
            sizes.append(p.font.size.pt)
        for r in p.runs:
            if r.font.size:
                sizes.append(r.font.size.pt)
    return round(min(sizes), 1) if sizes else None


def _estimate_max_chars(w_in: float, h_in: float, font_pt: float | None) -> int:
    pt = font_pt or 14.0
    char_w_in = max(0.06, (pt * 0.55) / 72.0)
    line_h_in = max(0.16, (pt * 1.35) / 72.0)
    cols = max(1, int(max(0.2, w_in - 0.15) / char_w_in))
    rows = max(1, int(max(0.15, h_in - 0.1) / line_h_in))
    return max(12, int(cols * rows * 0.85))


def clone_template_slide(prs: Presentation, slide_index: int):
    """Duplicate a template slide, preserving shapes, styling, and image relationships."""
    source = prs.slides[slide_index]
    dest = prs.slides.add_slide(source.slide_layout)

    # Clear default placeholders created by add_slide
    for shape in list(dest.shapes):
        el = shape._element
        el.getparent().remove(el)

    r_id_map: dict[str, str] = {}
    for rel in source.part.rels.values():
        if "notesSlide" in rel.reltype or "slideLayout" in rel.reltype:
            continue
        if rel.is_external:
            new_r_id = dest.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
        else:
            new_r_id = dest.part.rels.get_or_add_part(rel.target_part)
            # Ensure reltype matches when non-image/media part
            dest.part.rels[new_r_id].reltype  # touch to confirm
        r_id_map[rel.rId] = new_r_id

    for el in source.shapes._spTree:
        if el.tag.endswith(("nvGrpSpPr", "grpSpPr")):
            continue
        cloned = copy.deepcopy(el)
        for node in cloned.iter():
            for attr_name in (qn("r:embed"), qn("r:link"), qn("r:id")):
                old_id = node.get(attr_name)
                if old_id and old_id in r_id_map:
                    node.set(attr_name, r_id_map[old_id])
        dest.shapes._spTree.append(cloned)

    return dest


def inspect_deck(pptx_path: Path) -> dict:
    prs = Presentation(str(pptx_path))
    slide_w = _emu_to_in(prs.slide_width)
    slide_h = _emu_to_in(prs.slide_height)

    fonts: Counter[str] = Counter()
    colors: Counter[str] = Counter()
    slides_data: list[dict] = []

    for idx, slide in enumerate(prs.slides, start=1):
        shapes_data: list[dict] = []
        for shape in slide.shapes:
            x_in = _emu_to_in(shape.left)
            y_in = _emu_to_in(shape.top)
            w_in = _emu_to_in(shape.width)
            h_in = _emu_to_in(shape.height)
            font_pt = _extract_shape_font_pt(shape)

            try:
                fill_hex = _rgb_hex(shape.fill.fore_color)
                if fill_hex:
                    colors[fill_hex] += 1
            except Exception:
                pass

            text_preview = ""
            word_count = 0
            if getattr(shape, "has_text_frame", False):
                txt = " ".join(shape.text_frame.text.split())
                text_preview = txt[:100]
                word_count = len(txt.split()) if txt else 0
                for p in shape.text_frame.paragraphs:
                    if p.font.name:
                        fonts[p.font.name] += 1
                    try:
                        c = _rgb_hex(p.font.color)
                        if c:
                            colors[c] += 1
                    except Exception:
                        pass
                    for r in p.runs:
                        if r.font.name:
                            fonts[r.font.name] += 1
                        try:
                            c = _rgb_hex(r.font.color)
                            if c:
                                colors[c] += 1
                        except Exception:
                            pass

            shapes_data.append(
                {
                    "shape_id": shape.shape_id,
                    "name": shape.name,
                    "shape_type": str(shape.shape_type).split(".")[-1],
                    "x_in": x_in,
                    "y_in": y_in,
                    "w_in": w_in,
                    "h_in": h_in,
                    "font_pt": font_pt,
                    "word_count": word_count,
                    "text_preview": text_preview,
                    "est_max_chars": _estimate_max_chars(w_in, h_in, font_pt),
                }
            )
        slides_data.append({"slide_number": idx, "shape_count": len(shapes_data), "shapes": shapes_data})

    layouts = [{"index": i, "name": l.name} for i, l in enumerate(prs.slide_layouts)]
    return {
        "file": str(pptx_path),
        "slide_width_in": slide_w,
        "slide_height_in": slide_h,
        "slide_count": len(prs.slides),
        "layouts": layouts,
        "fonts_used": dict(fonts.most_common(12)),
        "colors_used": dict(colors.most_common(15)),
        "slides": slides_data,
    }


def _aabb_overlap_ratio(a: dict, b: dict) -> float:
    ax1, ay1, ax2, ay2 = a["x_in"], a["y_in"], a["x_in"] + a["w_in"], a["y_in"] + a["h_in"]
    bx1, by1, bx2, by2 = b["x_in"], b["y_in"], b["x_in"] + b["w_in"], b["y_in"] + b["h_in"]
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax2, bx2), min(ay2, by2)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    inter = (ix2 - ix1) * (iy2 - iy1)
    area_a = max(1e-6, a["w_in"] * a["h_in"])
    area_b = max(1e-6, b["w_in"] * b["h_in"])
    return inter / min(area_a, area_b)


def audit_deck(pptx_path: Path) -> dict:
    info = inspect_deck(pptx_path)
    sw, sh = info["slide_width_in"], info["slide_height_in"]
    slide_area = max(1e-6, sw * sh)
    errors: list[str] = []
    warnings: list[str] = []

    for s in info["slides"]:
        snum = s["slide_number"]
        text_boxes: list[dict] = []
        for sh_item in s["shapes"]:
            x, y, w, h = sh_item["x_in"], sh_item["y_in"], sh_item["w_in"], sh_item["h_in"]
            if x < -0.05 or y < -0.05 or (x + w) > sw + 0.05 or (y + h) > sh + 0.05:
                errors.append(f"Slide {snum} '{sh_item['name']}': out of bounds ({x}, {y}, {w}x{h} on {sw}x{sh})")

            if sh_item["word_count"] > 0:
                if sh_item["font_pt"] is not None and sh_item["font_pt"] < 10.0:
                    warnings.append(f"Slide {snum} '{sh_item['name']}': small font {sh_item['font_pt']}pt (<10pt)")
                if sh_item["word_count"] > 85:
                    warnings.append(f"Slide {snum} '{sh_item['name']}': text wall ({sh_item['word_count']} words > 85)")
                if len(sh_item["text_preview"]) > sh_item["est_max_chars"] * 1.25:
                    warnings.append(f"Slide {snum} '{sh_item['name']}': text may overflow box")

                if (w * h) / slide_area <= 0.60:
                    text_boxes.append(sh_item)

        for i in range(len(text_boxes)):
            for j in range(i + 1, len(text_boxes)):
                ratio = _aabb_overlap_ratio(text_boxes[i], text_boxes[j])
                if ratio > 0.15:
                    errors.append(
                        f"Slide {snum}: text overlap ({ratio:.0%}) between "
                        f"'{text_boxes[i]['name']}' and '{text_boxes[j]['name']}'"
                    )

    return {
        "file": str(pptx_path),
        "slide_count": info["slide_count"],
        "errors": errors,
        "warnings": warnings,
        "passed": len(errors) == 0,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect and audit .pptx decks")
    parser.add_argument("pptx", type=Path, help="Path to input .pptx file")
    parser.add_argument("--audit", action="store_true", help="Run geometric and readability audit")
    parser.add_argument("--json", action="store_true", help="Emit JSON output")
    args = parser.parse_args()

    if not args.pptx.is_file():
        print(f"File not found: {args.pptx}", file=sys.stderr)
        return 2

    result = audit_deck(args.pptx) if args.audit else inspect_deck(args.pptx)
    if args.json or not args.audit:
        print(json.dumps(result, indent=2, ensure_ascii=False))
    else:
        print(f"Audit: {args.pptx} | Slides: {result['slide_count']} | Errors: {len(result['errors'])} | Warnings: {len(result['warnings'])}")
        for e in result["errors"]:
            print(f"  ERROR: {e}")
        for w in result["warnings"]:
            print(f"  WARN:  {w}")

    if args.audit and not result["passed"]:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
