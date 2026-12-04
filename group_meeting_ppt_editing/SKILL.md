# Group meeting PPT editing

Edit a PowerPoint deck with native editable graphics and deliver a copy that opens cleanly in real PowerPoint. Use this skill when the user asks to edit, expand, fix or check a group meeting deck, especially a deck that has already been edited several times.

## Keep everything editable

- Build diagrams from PowerPoint shapes such as rectangles, rounded rectangles, ovals and arrows, never from a pasted PNG of a diagram.

- Put text in independent text boxes, never as a picture and never only inside a shape that also carries the diagram.

- Set both typefaces on every run, not only the default font name.

- Use Song for Chinese characters and Times New Roman for Latin letters and numerals, unless the user names different fonts for this deck.

- Mark an unfinished item with an approximately 1 point dashed border, so a reader can tell at a glance what is still open.

- Never stretch a logo or emblem. Keep its original aspect ratio and crop it if the frame needs a different shape, then check the rendered frame.

## Edit in a new file every time

- Never overwrite the file the user last opened. Copy it to a new filename for each revision and edit the copy.

- Renumber slide chips and section numbers after inserting or deleting a slide, so the chips stay contiguous.

- Check speaker notes on every slide before delivery. Delete a note that is outdated or that the user did not ask to keep, because notes do not show on the slide but do show in notes view and in handouts.

- Tell the user to delete older downloads of the same deck before opening the new file, so a stale copy cannot be mistaken for the new version.

## Handle video the way PowerPoint actually plays it

- Keep each video at its original aspect ratio. Check the rendered frame, not only the box size, because a frame can keep an old ratio and stretch the picture.

- Set video playback to start automatically with no delay and to loop indefinitely, unless the user asks for a different setting.

- Verify timing after the LibreOffice re-save described below, not before it. LibreOffice can renumber shape ids during the re-save, so a timing entry that matched before the re-save can point at the wrong shape afterwards.

- Match each timing entry to the media shape id that actually sits on that slide after the re-save, and confirm delay and repeat on every video slide.

- Check each video against its slide heading frame by frame before delivery. A swapped video is a content error, not a cosmetic one, and relabelling the slide does not fix it.

## Clean the deck with LibreOffice before delivery

- Edit with `python-pptx`, then save a fresh copy through LibreOffice and deliver that fresh copy, never the file straight out of `python-pptx`.

- Treat the LibreOffice save as a cleaning step that rewrites internal relationships. It is not proof that PowerPoint will accept the file.

- After the re-save, recheck slide count, media count, table layout, video timing and the rendering of key slides.

- If PowerPoint still flags the fresh copy, preserve a copy of the flagged file before anyone attempts a repair, and rebuild from a clean copy instead of adding more edits to the flagged file. Never let PowerPoint repair delete pages, tables or videos silently.

- Ask the user to confirm the final file in real PowerPoint. A LibreOffice pass does not replace that check, and there is no Linux build of PowerPoint to check with on a Linux machine.

## Check before you say it is ready

- Run `scripts/check_ppt.py` on the delivered file and state its results in the delivery message, including slide count, media identity per slide, video timing and notes.

- Render key slides to PDF through LibreOffice and look for text overflow, covered shapes and stretched pictures.

- State what you checked and what is still untested, such as the real PowerPoint open check that only the user can do.

## Available connectors

- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Offer a fixed layout export alongside the editable deck when the reader only needs to view the result.

- Rebuild a deck from a clean copy when a repair prompt persists after a fresh save instead of adding more edits to the flagged file.

- Keep the project specific values such as fonts, emblem and slide numbering in the deck itself or in `references/ppt_workflow.md`, and change them there when a different deck uses different values, instead of hard coding one deck into every edit.
