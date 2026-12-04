# Sequencing file verification

## Inspect the contents before you name the method

- Open every file in a sequencing deliverable and read its contents before you name the method that produced it.

- Treat a file name, a file extension and a file count as no evidence of a method, because a .ab1 file can be synthetic and a zip can hold only nanopore data.

- Check the order record and ask the vendor or the user whether Sanger validation was actually run when the deliverable does not state it plainly.

- Void a validation claim as soon as the vendor says that method was not run, and rebuild the verdict only from the methods that were run.

## Test Sanger traces for synthetic signs

- Read the peak spacing, the quality values and the peak positions in each .ab1 file before you call it a Sanger read.

- Treat constant peak spacing, quality values that are all Q50 and peaks that do not match the called bases as signs of a synthetic file, and do not use such a file as independent validation.

- Treat a read length far beyond a normal Sanger read as a further warning sign, because the re-sent files measured 2500, 2500 and 1575 nt.

- State the measured spacing, quality values and length for each .ab1 file in your verdict instead of reporting only that the file exists.

## Compute coverage from aligned reads only

- Count only reads that align to the expected plasmid when you compute coverage, and report the aligned count beside the total read count.

- Divide the aligned bases by the plasmid length to get coverage, and never divide total delivered bases by plasmid length when some reads come from another source.

- Report the identity and the coverage range across the full length, and name any region that lacks coverage instead of quoting one average.

- Check the target edit directly by counting reads that contain the full new sequence and reads that still contain the old sequence.

## Present the verdict with its limits

- Name the method that supports the verdict, such as nanopore full plasmid assembly, and name the methods that do not support it.

- Compare an assembly sequence with the expected sequence over its full length and report the number of differences, because a 6375 bp assembly with zero differences is a different claim from a single direction read.

- Read the variant table for homopolymer sites and treat a single base difference at a C homopolymer with mixed read support as a likely nanopore error until a second method confirms it.

- Keep the expected sequence as a comparison reference only, and never present it as proof of the bench plasmid.

- State what would still change the verdict, such as a functional test or a second sequencing method, and give that next checkpoint with the verdict.

## Available connectors

- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Ask the vendor for the raw fastq and the assembly file plus a written statement of which methods were run when a deliverable is unclear.

- Offer a short window check with unique anchor sequences around the edit when a full plasmid assembly is not available.

- Use a functional test as the next checkpoint when sequencing alone cannot settle whether the edit works.
