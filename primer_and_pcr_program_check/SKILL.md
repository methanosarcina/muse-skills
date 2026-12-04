# Primer and PCR program check

## Check each primer base by base before you state a property

- Read the full forward and reverse sequences from the order table or the design file before you state any primer property.

- Compare the 3 prime end of each primer against its own sequence and against its partner base by base and count the longest exact match before you name a self complementarity figure.

- Measure the longest hairpin stem the same way for each primer and report the measured stem length beside the self complementarity count.

- State the measured counts for every primer in the set, not only for the primer you suspect, because the strongest match can sit in another primer.

- Read the melting temperature, the GC content and the side scores from the design file and state them only from that file, never from memory.

- Do not call a primer pair clean or in need of redesign until every primer has passed the same base by base check.

## Verify the program arithmetic before you state a temperature or a cycle count

- Write the start temperature, the step size and the number of touchdown cycles before you state an endpoint temperature.

- Compute the endpoint as the start temperature plus the step size times the cycle count minus one, and check that the result equals the intended lower temperature before you state it.

- Add the touchdown cycles and the fixed cycles together and check that the total equals the manual total before you present the program.

- Label any split of cycles as your own construction when the manual states only a temperature range and a total cycle count, and name that range and that total beside the split.

- State the manual name, version and FAQ section for every program change you propose, and keep the manual wording separate from your construction.

## Present the program with its source and its judgment

- Judge a fully complementary primer reaction only by the main product band, because the short blunt duplex exists in the reaction whether or not the polymerase extends it.

- Read the size of any low band before you interpret it, because a band near 40 bp points to primer that never extended while a band near 80 bp points to a misaligned extended dimer.

- Follow the manual order when the main band is absent, and change the primer mix amount first and the template amount second up to the manual ceiling.

- Do not rerun the same program unchanged after it gives no main band, and give the next checkpoint with the program.

## Available connectors

- Use muse.connector_search to find other connectors and muse.skill_search to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with Custom Connectors and MCPs, or build a custom connector.

## Alternatives for better results

- Ask the user for primer sequences as text or as an order table when a screenshot cannot show the base counts.

- Offer a touchdown program as the first change for primer dimer when the primers pass the manual rules, before you propose a redesign.

- Use sequencing of the product as the checkpoint when a gel band alone cannot settle whether the edit is present.
