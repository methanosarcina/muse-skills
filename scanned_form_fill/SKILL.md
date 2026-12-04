# Scanned form fill

## Measure the original before you fill

- Render the scanned page and read the original glyphs at full size before you type any fill text.

- Measure the ruled line under each blank, including its arch and slope, and measure glyph height, width and stroke weight from the original characters.

- Identify the original font by overlaying the same glyph in each candidate font and reporting the overlap for that glyph.

- Do not switch fonts on a suggestion alone, because a suggested FangSong was later retracted in favour of the original Song style.

- Measure ink colour and weight from the original, including a dark core with grey edges where that is what the scan shows.

- Measure digits separately and use the same body font for digits as for the other filled text.

## Place text on the ruled line

- Place each filled line parallel to the ruled line below it and centred in its column, not on an absolute horizontal.

- Follow the arch of the ruled line across the whole line instead of levelling the text to the page top.

- Keep each glyph on the same baseline curve as the original text in that row.

- Check the top and bottom edges of a glyph separately, because a glyph can look straight at the top and slanted at the bottom when the page is tilted.

## Correct tilt with shear, not stretch

- Treat apparent glyph distortion as page tilt first and test a shear or perspective transform before any stretch.

- Do not apply a vertical or horizontal stretch to fix tilt, because a 1.07 vertical stretch made the company characters worse in the observed case.

- In one confirmed case a horizontal shear of minus 0.04 matched the tilt with no stretch, so report the shear you used and the measured result instead of presenting shear as a fixed value.

- Re-measure glyph height and width after any transform and compare them with the original glyphs before you keep the transform.

## Make the fill look scanned, not typed

- Rasterise the filled text and apply scan processing such as light blur and noise before you paste it back, because clean vector text looks too real on a scanned page.

- Match the grey level and stroke weight of the filled text to the original ink in the same row, and adjust each row separately when the rows differ.

- Do not bold the filled text or the digits alone unless the original text in that row is bold.

- Keep the filled text at the same resolution as the scanned page so its edges do not look sharper than the original.

## Verify before you deliver each version

- Overlay the filled glyphs on the original glyphs using the same characters, and check that each glyph lines up with its own counterpart before you claim a match.

- Report the measured overlap for the checked glyphs in the delivery message instead of claiming a match from a visual impression.

- Render the finished page and read it at full size, checking alignment, font, weight, digits and line following in every filled row.

- Give each version a new filename and set the PDF internal Title to the same versioned name, because some apps show the internal title and not the filename.

- State what you measured and what you checked in the delivery message, including the font, the transform and the internal title.

## Available connectors

- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Offer a clean editable vector overlay when the user wants to keep editing the text later instead of a scanned look.

- Ask the user to confirm the font and the intended text when the original glyphs are faint or the font cannot be identified from the scan.

- Deliver a single test row first when several rows need filling and the font or tilt is still uncertain.
