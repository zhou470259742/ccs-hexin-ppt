#!/usr/bin/env python3
"""
One-command verification & visual bundle runner for ccs-hexin-ppt decks.

Pipeline:
  1) Optional build: runs `<task_dir>/build.py` (skip with --skip-build).
  2) Text, tone, cohesion & font audit: runs `audit_text.py <pptx> [--strict-font] [--strict-cohesion]`.
  3) LibreOffice isolated PDF export (`-env:UserInstallation=file:///tmp/lo_prof_ppt`).
  4) `pdffonts` check confirming MicrosoftYaHei is embedded (warns if missing).
  5) `pdftoppm -png -r <dpi>` render into `<task_dir>/preview/slide-*.png`.
  6) Generates `<task_dir>/preview/contact_sheet.png` (3-column labeled thumbnail grid for >= 2 slides).

Usage:
    python3 verify_deck.py <pptx_path_or_task_dir> [--skip-build] [--dpi 150] [--strict-font] [--strict-cohesion]
"""

import argparse
import glob
import math
import os
import re
import subprocess
import sys
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
AUDIT_SCRIPT = HERE / "audit_text.py"
LO_PROFILE = "file:///tmp/lo_prof_ppt"


def _find_yahei_font(bold=True):
    names = ["Microsoft_YaHei_Bold.ttc", "Microsoft YaHei Bold.ttf"] if bold else ["Microsoft_YaHei.ttc", "Microsoft YaHei.ttf"]
    for root in (Path.home() / "Library" / "Fonts", Path("/Library/Fonts")):
        for n in names:
            p = root / n
            if p.exists():
                return str(p)
    return None


def _resolve_target(target_str):
    p = Path(target_str).resolve()
    if p.is_file() and p.suffix.lower() in (".pptx", ".ppt"):
        return p.parent, p
    if p.is_dir():
        decks = sorted(
            [f for f in p.glob("*.pptx") if not f.name.startswith("~$") and "backup" not in f.name.lower()],
            key=lambda x: x.stat().st_mtime,
            reverse=True,
        )
        return p, (decks[0] if decks else None)
    raise FileNotFoundError(f"Target not found: {p}")


def build_contact_sheet(png_paths, out_path, cols=3, thumb_w=640, gap=22, pad=26):
    """Assemble labeled slide thumbnails into one crisp contact_sheet.png for fast 1-shot inspection."""
    if not png_paths:
        return None
    with Image.open(png_paths[0]) as im0:
        ratio = im0.height / float(im0.width)
    thumb_h = int(round(thumb_w * ratio))
    label_h = 30
    rows = math.ceil(len(png_paths) / float(cols))
    cols_eff = min(cols, len(png_paths))
    W = pad * 2 + cols_eff * thumb_w + max(0, cols_eff - 1) * gap
    H = pad * 2 + rows * (thumb_h + label_h) + max(0, rows - 1) * gap

    canvas = Image.new("RGB", (W, H), (244, 246, 249))
    draw = ImageDraw.Draw(canvas)
    fp = _find_yahei_font(bold=True)
    font = ImageFont.truetype(fp, 17) if fp else ImageFont.load_default()

    for idx, p in enumerate(png_paths):
        r = idx // cols_eff
        c = idx % cols_eff
        x = pad + c * (thumb_w + gap)
        y = pad + r * (thumb_h + label_h + gap)
        with Image.open(p) as im:
            th = im.convert("RGB").resize((thumb_w, thumb_h), Image.LANCZOS)
        # Subtle card border
        draw.rectangle([x - 1, y - 1, x + thumb_w, y + thumb_h], outline=(203, 213, 225), width=1)
        canvas.paste(th, (x, y))
        label = f"P{idx + 1:02d}"
        draw.text((x + 4, y + thumb_h + 6), label, font=font, fill=(31, 78, 121))

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    canvas.save(out_path, "PNG")
    return out_path


def _slide_sort_key(path_str):
    m = re.search(r"(\d+)\.png$", os.path.basename(path_str))
    return int(m.group(1)) if m else 0


def main():
    parser = argparse.ArgumentParser(description="Verify, export PDF, check fonts, and render preview/contact_sheet.")
    parser.add_argument("target", help="Path to .pptx file or task directory")
    parser.add_argument("--skip-build", action="store_true", help="Do not run build.py even if present")
    parser.add_argument("--dpi", type=int, default=150, help="PNG render DPI (default 150)")
    parser.add_argument("--strict-font", action="store_true", help="Pass --strict-font to audit_text.py")
    parser.add_argument("--strict-cohesion", action="store_true", help="Pass --strict-cohesion to audit_text.py")
    args = parser.parse_args()

    task_dir, pptx_path = _resolve_target(args.target)

    # 1) Optional build
    build_py = task_dir / "build.py"
    if not args.skip_build and build_py.exists():
        print(f"[1/5] Running {build_py} ...")
        res = subprocess.run([sys.executable, str(build_py)], cwd=str(task_dir))
        if res.returncode != 0:
            sys.exit(res.returncode)
        _, pptx_path = _resolve_target(str(args.target))

    if pptx_path is None or not pptx_path.exists():
        print(f"[ERROR] No .pptx found in {task_dir}")
        sys.exit(1)

    # 2) Text / typography / layout audit
    print(f"[2/5] Running audit_text.py on {pptx_path.name} ...")
    audit_cmd = [sys.executable, str(AUDIT_SCRIPT), str(pptx_path)]
    if args.strict_font:
        audit_cmd.append("--strict-font")
    if args.strict_cohesion:
        audit_cmd.append("--strict-cohesion")
    audit_res = subprocess.run(audit_cmd)
    if audit_res.returncode != 0:
        print("[STOP] audit_text.py failed. Fix reported issues before final export.")
        sys.exit(audit_res.returncode)

    # 3) Export PDF via isolated LibreOffice profile
    pdf_path = task_dir / f"{pptx_path.stem}.pdf"
    if pdf_path.exists():
        pdf_path.unlink()
    print(f"[3/5] Exporting PDF -> {pdf_path.name} ...")
    lo_cmd = [
        "soffice", "--headless", "--norestore", "--nodefault",
        f"-env:UserInstallation={LO_PROFILE}",
        "--convert-to", "pdf", str(pptx_path), "--outdir", str(task_dir),
    ]
    lo_res = subprocess.run(lo_cmd, capture_output=True, text=True)
    if lo_res.returncode != 0 or not pdf_path.exists():
        print(f"[ERROR] LibreOffice PDF export failed: {lo_res.stderr or lo_res.stdout}")
        sys.exit(1)

    # 4) pdffonts check
    print("[4/5] Checking embedded PDF fonts ...")
    fp_res = subprocess.run(["pdffonts", str(pdf_path)], capture_output=True, text=True)
    fonts_out = fp_res.stdout or ""
    yahei_ok = ("YaHei" in fonts_out) or ("MicrosoftYaHei" in fonts_out) or ("NotoSansCJK" in fonts_out)
    print(f"  Font check: {'OK (YaHei/CJK embedded)' if yahei_ok else 'WARN (check /tmp/lo_prof_ppt/user/fonts/)'}")

    # 5) Render PNGs + contact sheet
    preview_dir = task_dir / "preview"
    preview_dir.mkdir(parents=True, exist_ok=True)
    for old_png in preview_dir.glob("slide*.png"):
        old_png.unlink()
    old_cs = preview_dir / "contact_sheet.png"
    if old_cs.exists():
        old_cs.unlink()

    print(f"[5/5] Rendering PNGs at {args.dpi} DPI ...")
    subprocess.run(
        ["pdftoppm", "-png", "-r", str(args.dpi), str(pdf_path), str(preview_dir / "slide")],
        check=True,
    )
    png_paths = sorted(glob.glob(str(preview_dir / "slide-*.png")), key=_slide_sort_key)
    cs_path = None
    if len(png_paths) >= 2:
        cs_path = build_contact_sheet(png_paths, str(preview_dir / "contact_sheet.png"))

    print("-" * 72)
    print(f"[DONE] PPTX: {pptx_path}")
    print(f"       PDF : {pdf_path}")
    print(f"       PNGs: {len(png_paths)} slide(s) -> {preview_dir}")
    if cs_path:
        print(f"       GRID: {cs_path}")


if __name__ == "__main__":
    main()
