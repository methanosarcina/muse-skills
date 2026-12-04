# Presentation delivery verification

## Match every media item to its slide

- Inspect a rendered frame of each embedded video or image on its own slide before delivery.

- Compare each item with the source it was meant to show and with the slide heading that introduces it.

- Check that each frame keeps the source aspect ratio instead of filling an older box.

- Replace a mismatched item on that slide instead of relabelling it or moving on.

## Deliver the python-pptx file and check the theme

- Deliver the file straight out of python-pptx, and recheck page count, media count and table layout in it.

- Never re-save the pptx through LibreOffice, because a LibreOffice pptx conversion empties every theme effectStyleLst, measured as 33 outerShdw to 0 on one deck, and strips all shadow and bevel in real PowerPoint.

- Use LibreOffice only to convert the finished pptx to PDF.

- Verify the theme before delivery by running unzip -p on the delivered file for ppt/theme/theme1.xml and check that effectStyleLst still contains outerShdw, and never trust a render alone.

- Treat duplicated masters or themes, such as 11 theme files and 11 slide masters, as a red flag that the theme effects were stripped.

- Check video timing on the delivered file itself, matching each timing entry to the media shape id on that slide, and preserve a copy of any file a reader reports as flagged before anyone attempts a repair on it.

- Clear the temporary disk and check its free space before a LibreOffice PDF pass on a large deck, and use an output folder on the main disk when the temporary disk is small.

## Verify every number and the deck lineage

- Read each number in the deck against its source text or file before delivery, because a number copied from an earlier draft or another deck can be wrong, such as a fold change, a variant count, a colony count or a primer count.

- Count degenerate primers against the total instead of trusting a stated count, and count library variants from the design instead of trusting a stated scale.

- Check that the deck was built from the current version, not a voided one, and that items the user asked to remove stay removed.

- Treat a style direction as adopted only when the user selected it, because an offered option the user did not pick stays unselected and must not be presented as mandatory.

- Check fixed geometry values, such as emblem size, badge position and corner radius, against the delivered deck itself, not against numbers measured on a different deck.

- Check overview border and colour meanings against what the user approved before delivery.

## Replace text across runs instead of matching one run

- Search for the paragraph text as a whole instead of one exact run string, because a save can split mixed language text into several runs, and treat a missed replacement as a run split failure, not as proof the text is absent.

- Rewrite the whole paragraph when a direct replacement misses, so every run carries the new wording.

- Normalize trailing spaces before you compare a page reference or a number, because a trailing space in a run can hide the second number in a reference, and check every page reference again after a rewrite.

- Carry crop values with a copied header image, and check the rendered header after the copy, because a copy can drop the crop and squeeze the whole image into the frame.

## Deliver without stale copies

- Give a changed deck a new filename and tell the reader to delete older downloads of the same deck before opening the new file, so a stale copy cannot be mistaken for the new version.

- State what you checked in the delivery message including page count and media identity and rendering.

## Available connectors

- [Google Slides](/opt/hatch/connectors/google_slides/CONNECTOR.md) for reading a deck or putting a finished deck into Google Slides.

- Use muse.connector_search to find other connectors and muse.skill_search to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Rebuild the deck from a clean copy when a repair prompt persists after a fresh save instead of adding more edits to the flagged file.

- Offer a fixed layout export alongside the editable deck when the reader only needs to view the result.
