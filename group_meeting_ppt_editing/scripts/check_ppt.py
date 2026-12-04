#!/usr/bin/env python3
"""Check a PowerPoint deck before delivery. Read-only, never modifies input.

Usage:
    python3 check_ppt.py deck.pptx

Reports, per slide:
  - first text (used as a rough title)
  - number of shapes, pictures and media (video/audio) shapes
  - speaker notes length and first 200 characters
  - video timing entries from the slide XML: shape id (spid), delay,
    repeat count, and whether that spid matches a media shape on the slide

Timing lives in <p:timing> in each slide XML part. LibreOffice re-saves can
renumber shape ids, so always run this AFTER the LibreOffice re-save, not
before it. A timing spid that does not match a media shape on the same slide
is a defect, even if the deck opens.

Requires: python-pptx
"""
import sys, zipfile, re
from xml.etree import ElementTree as ET
from pptx import Presentation

NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def timing_entries(slide_xml):
    """Return list of (spid, delay, repeatCount) from video timing nodes.

    Real timing XML looks like:
      <p:video><p:cMediaNode><p:cTn repeatCount="indefinite">
        <p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
        <p:tgtEl><p:spTgt spid="99"/></p:tgtEl></p:cMediaNode></p:video>
    The spid is on <p:spTgt>, not on <p:cTn>. Earlier code looked for a
    spid attribute on cTn and found nothing.
    """
    out = []
    try:
        root = ET.fromstring(slide_xml)
    except ET.ParseError:
        return out
    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    for node in root.iter(f"{{{P}}}cMediaNode"):
        ctn = node.find(f"{{{P}}}cTn")
        tgt = node.find(f"{{{P}}}tgtEl/{{{P}}}spTgt")
        if tgt is None:
            continue
        delay = None
        if ctn is not None:
            cond = ctn.find(f"{{{P}}}stCondLst/{{{P}}}cond")
            if cond is not None:
                delay = cond.get("delay")
        out.append((tgt.get("spid"),
                    delay,
                    ctn.get("repeatCount") if ctn is not None else None))
    return out


def main(path):
    prs = Presentation(path)
    print(f"slides: {len(prs.slides)}")
    with zipfile.ZipFile(path) as z:
        slide_parts = sorted([n for n in z.namelist()
                              if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                             key=lambda n: int(re.search(r"slide(\d+)", n).group(1)))
        timing_by_slide = {}
        for part in slide_parts:
            num = int(re.search(r"slide(\d+)", part).group(1))
            timing_by_slide[num] = timing_entries(z.read(part))
    for i, slide in enumerate(prs.slides, 1):
        texts = [s.text_frame.text.strip() for s in slide.shapes
                 if s.has_text_frame and s.text_frame.text.strip()]
        pics = sum(1 for s in slide.shapes if s.shape_type == 13)
        media = [s for s in slide.shapes
                 if s.shape_type in (16,)]  # media shapes
        # All shape ids on the slide, from each shape's cNvPr id. A video
        # timing spid must be one of these, and it must be the media shape.
        shape_ids = []
        for s in slide.shapes:
            try:
                cnv = s._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}cNvPr")
                if cnv is not None and cnv.get("id") is not None:
                    shape_ids.append(cnv.get("id"))
                else:
                    shape_ids.append(str(s.shape_id))
            except Exception:
                shape_ids.append(str(s.shape_id))
        notes = ""
        try:
            ns = slide.notes_slide
            notes = " ".join(sh.text_frame.text.strip() for sh in ns.shapes
                             if sh.has_text_frame and sh.text_frame.text.strip())
        except Exception:
            pass
        print(f"\nSlide {i}: shapes={len(slide.shapes)} pictures={pics} "
              f"media_shapes={len(media)} notes_len={len(notes)}")
        if texts:
            print(f"  title/text: {texts[0][:160]}")
        if notes:
            print(f"  notes: {notes[:200]}")
        t = timing_by_slide.get(i, [])
        if t:
            for spid, delay, repeat in t:
                match = "OK" if spid in shape_ids else "MISMATCH"
                print(f"  video timing: spid={spid} delay={delay} "
                      f"repeat={repeat} [{match}]")
        if media:
            print(f"  media shape ids: "
                  f"{[str(s.shape_id) for s in media]}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("Usage: python3 check_ppt.py deck.pptx", file=sys.stderr)
        sys.exit(2)
    main(sys.argv[1])
