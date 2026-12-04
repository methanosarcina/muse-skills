# Literature citation verification

## Open each link before you send it

- Open every paper link with `browser.open` before you put it in an answer, and read the page it actually lands on rather than trusting the search snippet.

- Check the title, authors, journal, year, volume and pages, and DOI on the opened page, and keep only the details the page shows.

- Drop a link you cannot open or cannot confirm, and say plainly that you could not verify it.

## Check the publication type and the scope

- Confirm the item is a peer reviewed journal article before you call it a methods paper, and label a conference abstract, preprint, review or thesis by its real type.

- Read the abstract and check that the paper answers the question you cite it for, such as screening an aaRS library rather than screening peptide ligands.

- Do not carry a method detail from a search summary into your answer until the opened page shows it.

## State what you actually read

- State your reading scope for each paper, such as abstract only or full text read, and do not claim a scope you did not cover.

- Give the DOI and the journal, volume and pages beside each link so the user can check the record.

- Say plainly which citation was wrong and what the source actually is as soon as a check shows a mismatch, and mark the earlier citation void.

## Available connectors

- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Websites

- [PubMed](https://pubmed.ncbi.nlm.nih.gov/) for the indexed record of a biomedical paper. Carry the title or DOI into the search and verify the journal, year, publication type and abstract there.

- [DOI resolver](https://doi.org/) for the publisher page of a DOI. Carry the DOI into the resolver and verify the publication type, volume and pages there.

## Alternatives for better results

- Ask the user for the full text through institutional access when a key paper sits behind a paywall and the abstract cannot settle its scope.
