# PPT workflow reference

Project specific values from the deck this skill was distilled from.
Change them here when a different deck uses different values, instead
of editing the skill instructions for every deck.

## Fonts

- Chinese: Song (仿宋)
- Latin letters and numerals: Times New Roman
- Setting only `font.name` in python-pptx sets the Latin typeface. Set the
  East Asian typeface too, on the run properties element `a:ea`, with
  typeface Song, or Chinese text will fall back to a different font.

```python
from pptx.oxml.ns import qn
rPr = run._r.get_or_add_rPr()
ea = rPr.find(qn("a:ea"))
if ea is None:
    ea = rPr.makeelement(qn("a:ea"), {})
    rPr.append(ea)
ea.set("typeface", "仿宋")
```

## Layout rules from this deck

- Diagrams are native PowerPoint shapes, text is independent text boxes.
- Unfinished items use an approximately 1 point dashed border.
- A school emblem or logo is never stretched. Keep its original aspect
  ratio and crop the frame if needed.
- Each content slide carries a small section chip, renumbered after any
  slide insert or delete.

## Edit, clean, check pipeline

1. Copy the deck to a new filename. Edit the copy with python-pptx.
2. Clear unwanted notes, for example with `scripts/strip_notes.py`.
3. LibreOffice re-save to a fresh copy:

```bash
soffice --headless --convert-to pptx --outdir out_dir deck.pptx
```

4. Run `scripts/check_ppt.py` on the re-saved copy, not on the
   python-pptx output. Compare every video timing entry with the media
   shape ids actually present on that slide after the re-save. Required
   playback: start automatically, delay 0, repeat indefinitely, unless
   the user asks otherwise.
5. Render key slides to PDF through LibreOffice and check for overflow,
   covered shapes and stretched pictures:

```bash
soffice --headless --convert-to pdf --outdir out_dir deck.pptx
```

6. Deliver the re-saved copy under its new filename. State slide count,
   media identity per slide, video timing and notes status. Ask the user
   to confirm the file in real PowerPoint and to delete older downloads
   of the same deck first.

## Known failure modes

- A video that fills an older box can keep an old ratio and stretch.
  Check the rendered frame, not the box size.
- A video placed on the wrong slide looks fine until it is compared
  with the slide heading. Check frame by frame.
- A LibreOffice re-save can renumber shape ids, so timing checked
  before the re-save proves nothing.
- A LibreOffice pass does not prove PowerPoint will accept the file.
  Only a real PowerPoint open check proves that.
- Never let a repair prompt silently delete pages, tables or videos.
  Preserve the flagged file, then rebuild from a clean copy.
