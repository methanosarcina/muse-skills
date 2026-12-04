# Western blot gel quantification

## Lock one method before measuring

- Ask the user to send the original image file and state which method is in use before you give any measurement step.

- Diagnose one root cause at a time when a result looks wrong and check that cause before you change the method.

- State the chosen method out loud at the start and keep using it through every lane unless the user agrees to restart cleanly.

- Stop and ask for a screenshot after the first lane plot looks correct instead of sending the full sequence for all lanes at once.

- Treat a method switch as a restart and say so plainly so areas from two methods are never mixed in one table.

## Draw vertical lane rectangles

- Open the original image and convert it to 8 bit before you define any lane.

- Draw a vertical rectangular strip for one lane with a width equal to one lane and a height that covers the band row plus background above and below it.

- Clear any horizontal band box before you start Gel Analyzer work because a horizontal box is not a lane rectangle.

- Use the same rectangle size for every lane so each lane area comes from the same geometry.

- Restart the lane definition from a cleared selection if the software asks for a rectangle because no lane selection is active.

## Plot peaks and read areas

- Check band polarity before plotting and invert the image only when dark bands on a light background would otherwise give inverted peaks.

- Select the first lane with the Gel Analyzer first lane command and then select each following lane with the next lane command in order.

- Plot the lanes and confirm that the first peak is upright and separate before you measure any other lane.

- Close each peak base with a straight line at the background level before you click inside the peak with the wand tool.

- Read the area value for each closed peak and record it with the lane name and the rectangle size used.

- Stop when peaks look U shaped or nearly identical across lanes and recheck inversion and rectangle alignment instead of reading the values as a result.

- Check for saturated pixels before you trust an area value and repeat the measurement on a shorter exposure when the brightest band is saturated.

## Compare controls before experimental pairs

- Compare the negative control lane with the positive control lane first and confirm that the positive control exceeds the negative control at the expected band size.

- Compare experimental lanes only within their own pair after the control check passes.

- Report each pair as a ratio within that pair and do not turn one pair ratio into an absolute efficiency against the positive control.

- Hold the verdict open when the control check fails or when the exposure time is unknown and say which check is missing.

## Available connectors

- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Measure a second exposure with the same rectangles when the first exposure is saturated so the comparison stays on the same geometry.

- Keep the original image file unchanged and save each measured version under a new name so a failed attempt never overwrites the source.

- Ask the user to mark the lane order on the image itself when the transfer orientation is uncertain so a mirrored order cannot silently flip the pairs.
