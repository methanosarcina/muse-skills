#!/usr/bin/env python3
"""Clear speaker notes from every slide in a deck.

Usage:
    python3 strip_notes.py input.pptx output.pptx

Never overwrites the input: output must be a different, new filename.
Slides that had notes are listed, so the user can confirm nothing else
was touched. Content, shapes, media and timing are left unchanged; run
the LibreOffice re-save after this step, then re-check timing, because
LibreOffice can renumber shape ids.
"""
import sys
from pptx import Presentation


def main(src, dst):
    if src == dst:
        print("Refusing to overwrite the input. Give a new output filename.",
              file=sys.stderr)
        sys.exit(2)
    prs = Presentation(src)
    cleared = []
    for i, slide in enumerate(prs.slides, 1):
        try:
            ns = slide.notes_slide
        except Exception:
            continue
        had = False
        for shape in ns.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                shape.text_frame.clear()
                had = True
        if had:
            cleared.append(i)
    prs.save(dst)
    print(f"cleared notes on slides: {cleared if cleared else 'none'}")
    print(f"saved to: {dst}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python3 strip_notes.py input.pptx output.pptx",
              file=sys.stderr)
        sys.exit(2)
    main(sys.argv[1], sys.argv[2])
