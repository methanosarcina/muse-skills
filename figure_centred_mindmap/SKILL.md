# Figure-centred mind map

## Read the paper completely before building

- Read the full text HTML of the paper first, including Introduction, Results, Discussion and Methods, and confirm the DOI, journal, volume, pages, PMID and publication date against the publisher page.

- Read the whole supplementary information PDF next, page by page, and count the supplementary figures from the PDF itself instead of trusting any count given in the brief or in the main text.

- State the reading scope at the top of the notes file, naming exactly what was read and what was not read, such as Source Data files not re-analysed or a cited table that is absent from the SI.

- Ask the user to download the full text through institutional access when the paper is paywalled, and give the DOI link instead of abandoning the paper.

## Set up the working files

- Create one working directory per paper at `~/workspace/<paper>-fig-mindmap/` with a `FIGURE-NOTES.md` file, a `figs/` folder for figure images and a `si/` folder for the SI PDF.

- Save each main figure in two resolutions, a display version around 685 px wide named `FigN.png` and a high resolution version around 1200 px wide named `FigN_hi.png`.

- Keep the one page literature brief beside the notes when one exists, at `~/workspace/GCE_aaRS_文库项目/文献精读-<paper>-一页简报.md`, and read it back before reusing its wording or layout.

## Write the figure notes

- Put the figure screenshots and the element by element interpretation at the centre of the map, above any text structure branches, because that is what the user asked for.

- Give every main figure its own section with the caption quoted verbatim, including the original spelling errors, followed by an interpretation of each panel and the abbreviations that appear in it.

- Mark numbers read off a figure as approximate values read from the figure, and defer to the main text and the Source Data for the authoritative numbers.

- Add a cross figure abbreviation index that collects every abbreviation used anywhere in the paper with its full form.

- Add an interface section that connects the paper to the user project, naming only what the paper actually supports and what it does not support.

- End the notes with a critical reading section that lists the limits, the unverified claims and the open questions, one numbered point each.

## Cover the supplementary information

- Cover every supplementary figure one by one in the notes, in the same format as the main figures, with the SI page number on each card.

- Transcribe every supplementary table in full, with its units and its footnotes, and state which route or condition each row belongs to.

- Flag any supplementary figure that looks like a duplicate of another figure, naming the shared raw file or the shared label that gives it away, and state which claim loses its evidence if the duplication is real.

- Flag any table or strain list that the main text or the SI cites but that is missing from the SI PDF, and state which genotypes or compositions cannot be verified because of it.

- Flag internal inconsistencies instead of smoothing them over, such as a volume given differently in Results and in Methods, or a concentration given differently in Methods and in the SI, and say which source the map follows.

## Add the methodology section

- Add one methodology card per characterisation method used in the paper, placed between the SI section and the abbreviation index.

- Write each card in five parts: the principle and what it measures, the key parameters with the exact values from Methods, how the sample was prepared, what readout it gives and which figures it supports, and what it cannot tell the user.

- Check every parameter against the Methods text line by line, including instrument model, column, buffers, gradient, wavelengths, flow rate, resolution and software version.

- Write plainly when a method detail is absent from the paper, such as a standard curve procedure that was never described, instead of inventing a value.

- Record any corrections the methodology check forces on earlier sections, such as a culture volume that turns out to be 300 microlitres per well rather than 200, and fix every place the wrong value appears.

## Build the artifact

- Build the mind map as a web artifact with the same section order as the notes, so the notes file stays the source of truth for wording and layout.

- Keep the figure cards visual, with the original screenshot, the verbatim caption, the element interpretation and the abbreviations on the same card.

- Keep the methodology cards in the same visual style as the SI cards, with the key parameters bold.

- Keep the critical reading section last, with the same numbering as the notes file.

- Delegate the build to a subagent with the notes file and the figure images as its input, and keep the build brief self contained with the paper DOI and the reading scope.

## Verify before delivering

- Run a render audit on the finished artifact and confirm zero broken images and zero console errors on desktop and on mobile.

- Extract the section and item numbers from the rendered page and confirm they run in order with nothing missing, after every edit that moves items.

- Diff the artifact before and after an edit and confirm the diff shows only the intended change, with no text added, deleted or altered by accident.

- Present the completion card to the user with the artifact, and name anything that was not verified, such as a filter button that was not click tested or a live browser check that was not run.

- Tell the user to eyeball the interactive controls on first use when they were only code checked.

## Available connectors

- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Build the one page literature brief first when the user wants a short summary as well as the mind map, and reuse its verified numbers in the notes.

- Offer the same mind map in Chinese when the user asks for it, keeping the English abbreviations and the verbatim English captions.

- Offer a thesis version of the same format when the source is a dissertation, with every figure included and the same per figure interpretation.
