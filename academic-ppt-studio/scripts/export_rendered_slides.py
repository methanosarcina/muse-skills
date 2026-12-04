# -*- coding: utf-8 -*-
"""
Slide Exporter & Dual-Mode Preview Renderer (V2)

Exports PowerPoint (.pptx) slides to high-resolution PNG images (and optional PDF)
via either:
1. `--mode com`: Native Windows PowerPoint COM (`win32com.client`)
2. `--mode pil`: Headless/Sandbox PIL (1920x1080) + OpenType DirectWrite + PyMuPDF
3. `--mode auto` (default): Try PowerPoint COM first; if COM/PowerPoint is
   unavailable or blocked in the sandbox, automatically fall back to PIL mode.
"""

from __future__ import annotations

import argparse
import io
import shutil
import sys
from pathlib import Path
from typing import Optional

from pptx import Presentation

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import ppt_builder_core as core  # noqa: E402


def _export_via_com(pptx_path: Path, out_dir: Path, pdf_path: Optional[Path] = None) -> int:
    import win32com.client  # lazy import so --mode pil never depends on pywin32

    ppt_app = win32com.client.Dispatch("PowerPoint.Application")
    pres = None
    try:
        pres = ppt_app.Presentations.Open(str(pptx_path), ReadOnly=True, Untitled=False, WithWindow=False)
        slide_count = len(pres.Slides)
        pres.SaveAs(str(out_dir), 17)  # 17 = ppSaveAsPNG
        if pdf_path is not None:
            pdf_path.parent.mkdir(parents=True, exist_ok=True)
            pres.SaveAs(str(pdf_path), 32)  # 32 = ppSaveAsPDF
        return slide_count
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        try:
            ppt_app.Quit()
        except Exception:
            pass


def export_slides(
    pptx_path: str | Path,
    out_dir: str | Path,
    desktop_dest: Optional[str | Path] = None,
    pdf_path: Optional[str | Path] = None,
    mode: str = "auto",
) -> str:
    """
    Export slides to PNGs (and optional PDF) using `mode` in {'auto', 'com', 'pil'}.
    Returns the renderer actually used: 'com' or 'pil'.
    """
    pptx_p = Path(pptx_path).resolve()
    out_p = Path(out_dir).resolve()
    out_p.mkdir(parents=True, exist_ok=True)
    pdf_p = Path(pdf_path).resolve() if pdf_path else None

    if desktop_dest:
        try:
            shutil.copy2(str(pptx_p), str(desktop_dest))
            print(f"[Delivery] Copied deliverable to {desktop_dest}")
        except Exception as exc:
            print(f"[Delivery Warning] Failed to copy to {desktop_dest}: {exc}")

    if mode in ("auto", "com"):
        try:
            print(f"[Export] Trying PowerPoint COM export for {pptx_p}...")
            count = _export_via_com(pptx_p, out_p, pdf_p)
            print(f"[Export] renderer=com | exported {count} slides to {out_p}" + (f" + PDF {pdf_p}" if pdf_p else ""))
            return "com"
        except Exception as exc:
            if mode == "com":
                raise
            print(f"[Export Fallback] PowerPoint COM unavailable ({type(exc).__name__}: {exc}); falling back to renderer=pil (PIL+DirectWrite).")

    prs = Presentation(io.BytesIO(pptx_p.read_bytes()))
    overflow_warnings, fill_stats = core.render_pptx_to_pngs_and_pdf(prs, out_p, pdf_p, scale=2.0)
    png_count = len(list(out_p.glob("slide_*.png")))
    pdf_msg = f" + PDF {pdf_p} ({pdf_p.stat().st_size / (1024 * 1024):.2f} MB)" if (pdf_p and pdf_p.exists()) else ""
    print(
        f"[Export] renderer=pil (PIL+DirectWrite) | rendered {png_count} PNGs (1920x1080) to {out_p}{pdf_msg}; "
        f"overflows={len(overflow_warnings)}, checked_boxes={len(fill_stats)}"
    )
    return "pil"


def main():
    parser = argparse.ArgumentParser(description="Export PowerPoint slides as PNG images and optional PDF preview.")
    parser.add_argument("--pptx", required=True, help="Path to PPTX file")
    parser.add_argument("--out_dir", required=True, help="Directory to save exported slide images")
    parser.add_argument("--desktop_dest", required=False, default=None, help="Optional destination copy path")
    parser.add_argument("--pdf", required=False, default=None, help="Optional output PDF path")
    parser.add_argument("--mode", choices=["auto", "com", "pil"], default="auto", help="Rendering engine (default: auto)")

    args = parser.parse_args()
    try:
        export_slides(
            pptx_path=args.pptx,
            out_dir=args.out_dir,
            desktop_dest=args.desktop_dest,
            pdf_path=args.pdf,
            mode=args.mode,
        )
    except PermissionError as exc:
        print(f"[Export LOCKED] PermissionError reading PPTX (likely open in PowerPoint): {exc}", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()
