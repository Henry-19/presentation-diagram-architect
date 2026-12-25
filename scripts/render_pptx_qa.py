"""Render .pptx slides to PNGs via PowerPoint COM (Windows) or LibreOffice and build a labeled contact sheet."""

from __future__ import annotations

import argparse
import json
import math
import shutil
import subprocess
import sys
from pathlib import Path

from PIL import Image, ImageDraw


def _export_via_powerpoint_com(pptx_path: Path, out_dir: Path) -> list[Path]:
    ps_script = f"""
$ErrorActionPreference = 'Stop'
$pptxPath = '{str(pptx_path.resolve()).replace("'", "''")}'
$outDir   = '{str(out_dir.resolve()).replace("'", "''")}'
$pp = $null
$pres = $null
try {{
    $pp = New-Object -ComObject PowerPoint.Application
    $pres = $pp.Presentations.Open($pptxPath, $true, $false, $false)
    for ($i = 1; $i -le $pres.Slides.Count; $i++) {{
        $slide = $pres.Slides.Item($i)
        $pngPath = Join-Path $outDir ("slide_{{0:D2}}.png" -f $i)
        $slide.Export($pngPath, "PNG", 1920, 1080)
    }}
}} finally {{
    if ($pres -ne $null) {{ $pres.Close() }}
    if ($pp -ne $null) {{ $pp.Quit() }}
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}}
"""
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
        capture_output=True,
        text=True,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"PowerPoint COM export failed:\n{proc.stderr}\n{proc.stdout}")
    return sorted(out_dir.glob("slide_*.png"))


def _export_via_libreoffice(pptx_path: Path, out_dir: Path) -> list[Path]:
    soffice = shutil.which("soffice")
    if not soffice:
        raise RuntimeError("Neither PowerPoint COM nor LibreOffice (soffice) is available to render slides.")
    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
        check=True,
        capture_output=True,
        text=True,
    )
    pdf_path = out_dir / f"{pptx_path.stem}.pdf"
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm or not pdf_path.is_file():
        raise RuntimeError("pdftoppm is required to rasterize LibreOffice PDF output.")
    subprocess.run(
        [pdftoppm, "-png", "-r", "150", str(pdf_path), str(out_dir / "slide")],
        check=True,
        capture_output=True,
        text=True,
    )
    return sorted(out_dir.glob("slide*.png"))


def build_contact_sheet(slide_pngs: list[Path], dest_path: Path, cols: int = 2) -> Path:
    if not slide_pngs:
        raise ValueError("No slide PNGs to stitch into contact sheet.")
    thumb_w, thumb_h = 640, 360
    pad = 24
    rows = math.ceil(len(slide_pngs) / cols)
    sheet_w = cols * thumb_w + (cols + 1) * pad
    sheet_h = rows * thumb_h + (rows + 1) * pad

    canvas = Image.new("RGB", (sheet_w, sheet_h), (24, 24, 27))
    draw = ImageDraw.Draw(canvas)

    for idx, png in enumerate(slide_pngs):
        r, c = divmod(idx, cols)
        x = pad + c * (thumb_w + pad)
        y = pad + r * (thumb_h + pad)
        with Image.open(png) as im:
            resized = im.convert("RGB").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        canvas.paste(resized, (x, y))
        draw.rectangle([x, y, x + thumb_w, y + thumb_h], outline=(113, 113, 122), width=2)
        badge_w, badge_h = 54, 26
        draw.rectangle([x, y, x + badge_w, y + badge_h], fill=(15, 23, 42))
        draw.text((x + 10, y + 6), f"#{idx + 1:02d}", fill=(248, 250, 252))

    canvas.save(dest_path, format="PNG")
    return dest_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Render .pptx slides and generate visual QA contact sheet")
    parser.add_argument("pptx", type=Path, help="Path to .pptx file")
    parser.add_argument("--out-dir", type=Path, required=True, help="Output directory for PNGs and contact_sheet.png")
    parser.add_argument("--cols", type=int, default=2, help="Number of columns in contact sheet")
    args = parser.parse_args()

    if not args.pptx.is_file():
        print(f"File not found: {args.pptx}", file=sys.stderr)
        return 2

    args.out_dir.mkdir(parents=True, exist_ok=True)
    if sys.platform == "win32":
        try:
            pngs = _export_via_powerpoint_com(args.pptx, args.out_dir)
        except Exception:
            pngs = _export_via_libreoffice(args.pptx, args.out_dir)
    else:
        pngs = _export_via_libreoffice(args.pptx, args.out_dir)

    contact_sheet = build_contact_sheet(pngs, args.out_dir / "contact_sheet.png", cols=max(1, args.cols))
    print(
        json.dumps(
            {
                "slide_pngs": [str(p) for p in pngs],
                "contact_sheet": str(contact_sheet),
            },
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
