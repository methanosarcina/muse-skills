# PPT deck building

Build and revise PowerPoint decks with native editable graphics, correct fonts and emblem handling, and deliver a file that opens cleanly in real PowerPoint plus a PDF preview. Use this skill when the user asks to build a new deck or revise an existing one — group meeting, literature review, or any other presentation — especially a deck that has already been edited several times.

## Project values for this workspace

These are the settled values for the user's decks. Keep them in the deck or in `references/ppt_workflow.md`, not hard-coded into every edit, and change them there when a different deck uses different values.

- **Emblem**: Zhejiang Sci-Tech University emblem, source `474×335 px`, displayed `2.22×0.59 in`. It works only with crop **L 0 / R 0.05566 / T 0.23060 / B 0.40907** on every slide. `add_picture` drops crop and stretches the logo, so any added header picture must set those crops and be render-compared with a neighbouring old slide. A LibreOffice resave returns crop bottom ≈0.40896, which is accepted.
- **Fonts**: Chinese **仿宋**, English and numerals **Times New Roman**. Set both `a:ea` = 仿宋 and `a:latin` = Times New Roman on every run, not only the default font name. Real-PowerPoint font rendering still needs the user's confirmation; LibreOffice on Linux substitutes the fonts and cannot verify them.
- **Pictures, not tables**: use pictures, never table objects. A picture may be cropped, never stretched. In practice, amount rows are built from shapes, with 0 pptx table objects in the delivered file.
- **Overview format**: numbered small-title on its own line (larger font) + content on the next line. Overview borders: completed solid 2 pt, redo solid 1 pt, unfinished dashed 1 pt.
- **Word choice**: the deck word for the flow-cytometry concept is temporarily **信号分离度**, not 窗口.
- **Western blot bar chart**: grayscale by band signal (darker = stronger), full labels with signs (e.g. Y66AzF, K85AzF, Y66DHB-Tyr, K85DHB-Tyr, keep +/-).
- **Shape finish (measured from the Gemini deck 2026-11-13)**: rounded-rectangle corner radius must be set explicitly — big cards `adj=val 4000` (4%, ~7 pt radius on a 168 pt card), page badge `adj=val 22000` (22%), pill labels `adj=val 45000` (45%, fully rounded). python-pptx leaves adj unset, and PowerPoint then uses the 16667 default (16.7%, ~28 pt on the same card, 4x too round) — that default is what made 另起30 look bubbly. Shadow + highlight come from `<p:style>` with `<a:effectRef idx="2"/>` on every shape, referencing theme effectStyle 2 (soft drop shadow: blur 3.1 pt, 1.8 pt down, 35% black; plus a top bevel and three-point top light). Do not hand-add per-shape effectLst shadows; use the style reference so the whole deck shares one finish. The reference deck uses no gradients.
- **Layouts are content-driven, never grid-default (user correction 2026-11-13)**: do not default every content slide to one column or a 2x2 grid. Vary module count (1–7 per slide), widths, and heights to fit the content: asymmetric splits (520/340, 550/310), L-wraps (one tall column + stacked cards on the other side, e.g. 330 tall left + 530x188/530x180 right, or mirrored), full-width rows of different heights (96/176/76), a 4-across row on top + L-wrap below, one tall panel + 3 stacked on the side (result-chain layout), 3+2 (overview). 2x2 and single-column are allowed only when the content is genuinely 4 equal items or a single sequence — never as the fallback for every slide. Check the finished deck slide by slide: if two content slides in a row share the same grid, redesign one.
- **Geometry rules (user corrections 2026-11-13, measured on 另起32)**: boxes are sized by their text — text height + ~10–12 pt padding, never tall fixed cards with empty bottoms (S12 side cards were 180 pt tall holding 41 pt of text). All text is vertically centered in its box (anchor ctr); values, table cells and chips are centered both ways unless the content is a left-aligned paragraph. **Label-chip z-order (穿线）**: a label chip must sit ABOVE its card in the shape tree (later in document order) so its opaque white fill covers the card's dashed top border; a chip below its card lets the border draw over the label and pierce through the text — this happened on 另起32 S12 right cards (chip Rectangle 49 before card Rounded Rectangle 51/52). Verify z-order for every chip on every slide. **Accent bar ▎**: glued to the title text with no space — same run as the title, or a thin rect 2–3 pt from the text; never a detached run like `'▎ '` with a trailing space.

## Multi-agent pipeline (user direction 2026-11-13)

For deck builds and revisions, split the work across subagents under one coordinator agent, which fans out to specialists and owns the handoff between them and the final verification. The roles, in order: (1) **figure extraction & precise cropping** — extract media from the source deck, crop without stretching, verify media identity per slide; (2) **logic check** — numbers, conclusions and cross-references against the source text, nothing invented; (3) **geometry planning** — module layout per slide, fit-to-text box sizing, centering, label-chip z-order and bar placement; (4) **build** — python-pptx, new numbered script, new filename; (5) **dual-mode export** — PPT + PDF via LibreOffice; (6) **visual self-correction** — render every slide, fix overflow, misalignment and piercing, re-render until clean. Specialists report to the coordinator; only the coordinator's verified result is delivered to the user.

## Keep everything editable

- Build diagrams from PowerPoint shapes (rectangles, rounded rectangles, ovals, arrows), never from a pasted PNG of a diagram.
- Put text in independent text boxes, never as a picture and never only inside a shape that also carries the diagram.
- Mark an unfinished item with an approximately 1 pt dashed border, so a reader can tell at a glance what is still open.
- Never stretch a logo or emblem. Keep its original aspect ratio and crop it if the frame needs a different shape, then check the rendered frame.
- Keep each video at its original aspect ratio. Check the rendered frame, not only the box size, because a frame can keep an old ratio and stretch the picture.
- Set video playback to start automatically with no delay and to loop indefinitely, unless the user asks for a different setting.

## Edit in a new file every time

- Never overwrite the file the user last opened. Copy it to a new filename for each revision and edit the copy. Copy the build script to a new numbered script too (e.g. `build_new29.py`), never edit the script that built the delivered version.
- Renumber slide chips and section numbers after inserting or deleting a slide, so the chips stay contiguous.
- Check speaker notes on every slide before delivery. Delete a note that is outdated or that the user did not ask to keep, because notes do not show on the slide but do show in notes view and in handouts.

## Build pipeline

1. Edit with `python-pptx` in a new build script.
2. Deliver the file straight out of `python-pptx`. **Never re-save the pptx through LibreOffice** — `soffice --convert-to pptx` empties every theme's `effectStyleLst` (reproduced 2026-11-13 on 另起33: 33 outerShdw → 0), which strips all shadow/bevel from the deck in real PowerPoint (this is what flattened 另起31). Use LibreOffice only to convert the finished pptx to PDF (read-only w.r.t. the pptx). A LibreOffice PDF pass does not replace a PowerPoint open check.
3. Verify the fresh copy: slide count, media count, emblem crops, 0 table objects, notes empty. Run `scripts/check_ppt.py` on the delivered file and state its results in the delivery message. **Also verify the theme still carries the effect styles**: `unzip -p <file> ppt/theme/theme1.xml` and check `effectStyleLst` still contains `outerShdw` (and `sp3d` in style idx=2). A build that duplicates masters/themes (e.g. 11 theme files, 11 slide masters) is a red flag — it usually means the theme effects were stripped and the deck renders flat in real PowerPoint (this happened to 另起31, fixed as 另起32 by restoring `effectStyleLst` from 另起30 via surgical zip edit). Never trust a render alone: LibreOffice and PowerPoint resolve theme effects the same way, so check the theme XML directly.
4. Render key slides to PDF through LibreOffice (via `pdftoppm`) and look for text overflow, covered shapes and stretched pictures. Render-check every changed slide, not only the first one.
5. Deliver the PPT **and** a PDF preview together, under a new filename. The PDF is layout-only and cannot verify fonts.

## Text replacement across runs

- LibreOffice splits mixed-language text into several runs. Search for the paragraph text as a whole instead of searching for one exact run string, because a save can split it.
- Treat a missed replacement as a run-split failure, not as proof the text is absent, and read the paragraph run by run to find the split.
- Rewrite the whole paragraph when a direct replacement misses, so every run carries the new wording, then re-read the final file.
- Normalize trailing spaces before comparing a page reference or a number, because a trailing space in a run can hide the second number in a reference. Check every page reference again after a rewrite.

## Video timing after the LibreOffice re-save

- Verify timing **after** the LibreOffice re-save, not before it. LibreOffice can renumber shape ids during the re-save, so a timing entry that matched before the re-save can point at the wrong shape afterwards.
- Match each timing entry to the media shape id that actually sits on that slide after the re-save, and confirm delay and repeat on every video slide.
- Check each video against its slide heading frame by frame before delivery. A swapped video is a content error, not a cosmetic one, and relabelling the slide does not fix it.

## If PowerPoint flags the file

- Preserve a copy of the flagged file before anyone attempts a repair, and rebuild from a clean copy instead of adding more edits to the flagged file. Never let PowerPoint repair delete pages, tables or videos silently.
- Ask the user to confirm the final file in real PowerPoint. A LibreOffice pass does not replace that check, and there is no Linux build of PowerPoint to check with on a Linux machine.
- Clear the temporary disk and check its free space before a LibreOffice resave of a large deck, and use an output folder on the main disk when the temporary disk is small, because a full temporary disk can crash the resave and look like a document error.

## Literature deck conventions

- Structure: cover + journal info (分区 / IF / timeline) → 综合评价 → 背景 → 核心创新点 → 结果链 (in logical order, not figure order) → 局限与可质疑处 → 对我们项目的对照 + 讨论问题.
- The evaluation slide is titled **综合评价**, not 审稿人总评, and its bottom line is 值得追问的两点.
- "为什么值得读" is presented directly as innovation points or background, not as prose.
- Background page uses a horizontal evolution axis (a line for causality); innovation-points page uses three parallel cards (cards for parallel items).
- Keep content numbers unchanged when restyling; a style revision rebuilds from a new script with the old version untouched, and delivers PPT + PDF together.
- Known style directions on file (`lit_wang2026_v3_style.md`): dual-voice colour (paper facts in ink/navy, our judgments only in red #B3261E), 仿宋 for paper facts vs 微软雅黑 bold for our words, dark navy cover with IF in amber #F59E0B, assertion-style titles, trimmed card heights, top-right "文献精读 · n/13" navigation.

## Deliver without stale copies

- Give a changed deck a new filename so an older download cannot be mistaken for the new version.
- Tell the user to delete older downloads of the same deck before opening the new file.
- State what you checked in the delivery message, including slide count, media identity per slide, video timing and rendering, and state what is still untested (such as the real PowerPoint open check that only the user can do).

## Related skills

- [Group meeting PPT editing](../group_meeting_ppt_editing/SKILL.md) — the group-meeting deck workflow in detail.
- [Presentation delivery verification](../presentation_delivery_verification/SKILL.md) — media matching and delivery checks in detail.

## Available connectors

- [Google Slides](/opt/hatch/connectors/google_slides/CONNECTOR.md) for reading a deck or putting a finished deck into Google Slides.
- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.
- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Offer a fixed layout export alongside the editable deck when the reader only needs to view the result.
- Rebuild a deck from a clean copy when a repair prompt persists after a fresh save instead of adding more edits to the flagged file.
