#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF & Supporting Information (SI) Figure Extraction CLI for academic-ppt-studio.

Subcommands:
  inspect      Scan a PDF and dump page geometry, text summaries, figure captions,
               and embedded image metadata to JSON (--output).
  render-crop  Render a PDF page at high DPI (default 300), optionally crop by
               normalized (0..1) or PDF-point bbox (or auto-trim outer white margins),
               and pad with clean white border (--pad) so panel letters are never clipped.
  grid         Arrange multiple panel images into a clean aspect-ratio-preserving
               grid PNG with configurable columns, outer padding, and cell gap.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
from pathlib import Path
from typing import Any, Optional

CAPTION_LINE_RE = re.compile(
    r"^(?:Fig(?:ure)?\.?|Scheme|Table|Extended\s+Data\s+Fig\.?|Supplementary\s+(?:Fig(?:ure)?|Note|Table))\.?\s*(?:S?\d+)",
    re.IGNORECASE,
)


def _require_deps():
    missing: list[str] = []
    try:
        import fitz  # noqa: F401
    except ImportError:
        missing.append("PyMuPDF (pip install PyMuPDF)")
    try:
        from PIL import Image  # noqa: F401
    except ImportError:
        missing.append("Pillow (pip install Pillow)")
    if missing:
        raise RuntimeError("Missing required dependencies: " + ", ".join(missing))


def _open_pdf_readonly(pdf_path: Path):
    import fitz

    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF file not found: {pdf_path}")
    raw = pdf_path.read_bytes()
    return fitz.open(stream=raw, filetype="pdf")


def _trim_near_white(im, threshold: int = 248):
    from PIL import Image, ImageChops

    rgb = im.convert("RGB")
    bg = Image.new("RGB", rgb.size, (255, 255, 255))
    diff = ImageChops.difference(rgb, bg)
    # Convert diff to grayscale and threshold out near-white noise
    gray = diff.convert("L")
    cutoff = max(1, 255 - threshold)
    mask = gray.point(lambda p: 255 if p >= cutoff else 0)
    bbox = mask.getbbox()
    if bbox is None:
        return rgb
    return rgb.crop(bbox)


def _add_white_padding(im, pad: int):
    from PIL import Image

    rgb = im.convert("RGB")
    if pad <= 0:
        return rgb
    canvas = Image.new("RGB", (rgb.width + 2 * pad, rgb.height + 2 * pad), (255, 255, 255))
    canvas.paste(rgb, (pad, pad))
    return canvas


def cmd_inspect(args: argparse.Namespace) -> int:
    _require_deps()
    pdf_path = Path(args.pdf)
    out_path = Path(args.output)
    doc = _open_pdf_readonly(pdf_path)

    pages_data: list[dict[str, Any]] = []
    try:
        for idx, page in enumerate(doc, start=1):
            rect = page.rect
            text = page.get_text("text") or ""
            lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
            summary = " ".join(lines)[:400]
            captions = [ln[:240] for ln in lines if CAPTION_LINE_RE.match(ln)]

            embedded: list[dict[str, Any]] = []
            seen_xrefs: set[int] = set()
            for img_info in page.get_images(full=True):
                xref = int(img_info[0])
                if xref in seen_xrefs:
                    continue
                seen_xrefs.add(xref)
                w_px = int(img_info[2])
                h_px = int(img_info[3])
                bpc = int(img_info[4])
                cs = str(img_info[5])
                rects = []
                try:
                    for r in page.get_image_rects(xref):
                        rects.append([round(r.x0, 2), round(r.y0, 2), round(r.x1, 2), round(r.y1, 2)])
                except Exception:
                    pass
                embedded.append(
                    {
                        "xref": xref,
                        "width_px": w_px,
                        "height_px": h_px,
                        "bpc": bpc,
                        "colorspace": cs,
                        "rects_pt": rects,
                    }
                )

            pages_data.append(
                {
                    "page": idx,
                    "width_pt": round(float(rect.width), 2),
                    "height_pt": round(float(rect.height), 2),
                    "text_summary": summary,
                    "figure_captions": captions,
                    "embedded_images": embedded,
                }
            )
    finally:
        doc.close()

    payload = {
        "pdf_path": str(pdf_path),
        "page_count": len(pages_data),
        "pages": pages_data,
    }
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[extract_pdf_figures] Inspected {len(pages_data)} pages -> {out_path}")
    return 0


def _parse_bbox(raw_bbox: str, page_w: float, page_h: float):
    import fitz

    parts = [p.strip() for p in raw_bbox.split(",")]
    if len(parts) != 4:
        raise ValueError(f"--bbox must have 4 comma-separated numbers (x0,y0,x1,y1), got: {raw_bbox!r}")
    x0, y0, x1, y1 = (float(v) for v in parts)
    if not (x1 > x0 and y1 > y0):
        raise ValueError(f"Invalid --bbox (require x1 > x0 and y1 > y0): {raw_bbox!r}")

    # Normalized [0, 1] fractions vs PDF points
    if 0.0 <= x0 and 0.0 <= y0 and x1 <= 1.0 and y1 <= 1.0:
        clip = fitz.Rect(x0 * page_w, y0 * page_h, x1 * page_w, y1 * page_h)
    else:
        clip = fitz.Rect(
            max(0.0, x0),
            max(0.0, y0),
            min(page_w, x1),
            min(page_h, y1),
        )
    if clip.is_empty or clip.width <= 0.5 or clip.height <= 0.5:
        raise ValueError(f"Resolved clip rectangle is empty: {clip}")
    return clip


def cmd_render_crop(args: argparse.Namespace) -> int:
    _require_deps()
    from PIL import Image

    pdf_path = Path(args.pdf)
    out_path = Path(args.output)
    doc = _open_pdf_readonly(pdf_path)

    try:
        if args.page < 1 or args.page > len(doc):
            raise ValueError(f"--page {args.page} out of range (1..{len(doc)})")
        page = doc[args.page - 1]
        rect = page.rect
        zoom = max(72, int(args.dpi)) / 72.0
        import fitz

        mat = fitz.Matrix(zoom, zoom)
        if args.bbox:
            clip = _parse_bbox(args.bbox, float(rect.width), float(rect.height))
            pix = page.get_pixmap(matrix=mat, clip=clip, alpha=False)
            im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
        else:
            pix = page.get_pixmap(matrix=mat, alpha=False)
            raw_im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
            im = _trim_near_white(raw_im, threshold=args.white_threshold)

        final_im = _add_white_padding(im, int(args.pad))
        out_path.parent.mkdir(parents=True, exist_ok=True)
        final_im.save(str(out_path), "PNG")
    finally:
        doc.close()

    print(
        f"[extract_pdf_figures] Rendered page {args.page} ({final_im.width}x{final_im.height} px, dpi={args.dpi}, pad={args.pad}) -> {out_path}"
    )
    return 0


def cmd_grid(args: argparse.Namespace) -> int:
    _require_deps()
    from PIL import Image

    raw_inputs: list[str] = []
    for item in args.inputs:
        for part in item.split(","):
            s = part.strip()
            if s:
                raw_inputs.append(s)

    if not raw_inputs:
        raise ValueError("No input image paths provided to --inputs")

    paths = [Path(p) for p in raw_inputs]
    for p in paths:
        if not p.exists():
            raise FileNotFoundError(f"Input image not found: {p}")

    cols = max(1, int(args.cols))
    pad = max(0, int(args.pad))
    gap = max(0, int(args.gap))

    imgs: list[Image.Image] = []
    try:
        for p in paths:
            with Image.open(p) as im:
                imgs.append(im.convert("RGB"))

        # Normalize every cell to a common bounding box using the largest width
        # and proportional height so all panels align cleanly with zero distortion.
        cell_w = max(im.width for im in imgs)
        cell_h = max(int(round(im.height * (cell_w / max(1, im.width)))) for im in imgs)

        fitted: list[Image.Image] = []
        for im in imgs:
            scale = min(cell_w / max(1, im.width), cell_h / max(1, im.height))
            nw = max(1, int(round(im.width * scale)))
            nh = max(1, int(round(im.height * scale)))
            resized = im.resize((nw, nh), Image.Resampling.LANCZOS) if (nw, nh) != im.size else im
            cell = Image.new("RGB", (cell_w, cell_h), (255, 255, 255))
            cell.paste(resized, ((cell_w - nw) // 2, (cell_h - nh) // 2))
            fitted.append(cell)

        rows = (len(fitted) + cols - 1) // cols
        actual_cols = min(cols, len(fitted))
        total_w = 2 * pad + actual_cols * cell_w + max(0, actual_cols - 1) * gap
        total_h = 2 * pad + rows * cell_h + max(0, rows - 1) * gap
        canvas = Image.new("RGB", (total_w, total_h), (255, 255, 255))

        for idx, cell in enumerate(fitted):
            r = idx // cols
            c = idx % cols
            x = pad + c * (cell_w + gap)
            y = pad + r * (cell_h + gap)
            canvas.paste(cell, (x, y))

        out_path = Path(args.output)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        canvas.save(str(out_path), "PNG")
    finally:
        for im in imgs:
            try:
                im.close()
            except Exception:
                pass

    print(
        f"[extract_pdf_figures] Stitched {len(paths)} panels ({actual_cols}x{rows}, {canvas.width}x{canvas.height} px) -> {out_path}"
    )
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="PDF & Supporting Information (SI) figure extraction, cropping, and grid stitching CLI."
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_inspect = sub.add_parser("inspect", help="Inspect PDF pages, captions, and embedded images into JSON.")
    p_inspect.add_argument("--pdf", required=True, help="Path to source PDF file")
    p_inspect.add_argument("--output", required=True, help="Path to write JSON inspection report")
    p_inspect.set_defaults(func=cmd_inspect)

    p_crop = sub.add_parser("render-crop", help="Render PDF page at high DPI and crop with safe white padding.")
    p_crop.add_argument("--pdf", required=True, help="Path to source PDF file")
    p_crop.add_argument("--page", required=True, type=int, help="1-based PDF page number")
    p_crop.add_argument(
        "--bbox",
        required=False,
        default=None,
        help="Optional x0,y0,x1,y1 in normalized 0..1 fractions or PDF pt; omit to auto-trim white border",
    )
    p_crop.add_argument("--dpi", type=int, default=300, help="Render DPI (default: 300)")
    p_crop.add_argument("--pad", type=int, default=16, help="Outer white padding in px (default: 16)")
    p_crop.add_argument(
        "--white-threshold",
        type=int,
        default=248,
        help="RGB threshold for auto-trimming outer white margin when --bbox is omitted (default: 248)",
    )
    p_crop.add_argument("--output", required=True, help="Output PNG file path")
    p_crop.set_defaults(func=cmd_render_crop)

    p_grid = sub.add_parser("grid", help="Stitch multiple PNG panels into an aspect-preserving grid.")
    p_grid.add_argument(
        "--inputs",
        required=True,
        nargs="+",
        help="Input PNG paths (comma-separated or space-separated)",
    )
    p_grid.add_argument("--cols", type=int, default=2, help="Number of grid columns (default: 2)")
    p_grid.add_argument("--pad", type=int, default=16, help="Outer white margin in px (default: 16)")
    p_grid.add_argument("--gap", type=int, default=16, help="Gap between grid panels in px (default: 16)")
    p_grid.add_argument("--output", required=True, help="Output stitched PNG file path")
    p_grid.set_defaults(func=cmd_grid)

    return parser


def main(argv: Optional[list[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.func(args))
    except (FileNotFoundError, PermissionError, RuntimeError) as exc:
        sys.stderr.write(f"[ERROR] {exc}\n")
        return 2
    except Exception as exc:  # noqa: BLE001
        sys.stderr.write(f"[ERROR] {exc}\n")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
