# Bench derived figure check

## Verify kit amounts from the manual

- Ask the user for the kit name, catalogue number and form before you give any volume, temperature or time.

- Treat a kit family name alone as insufficient, because one family can hold versions with different mixes, volumes and incubation conditions.

- Read the manual for the exact catalogue number the user gives and use only the reaction volume, mix, temperature and time from that manual.

- State the verified kit name, catalogue number and manual version at the top of every volume sheet you give.

- Count the backbone plus every fragment before you choose a manual section, and use the single fragment row only for one backbone plus one fragment and the multi fragment row for one backbone plus two or more fragments.

- Read the amount, the molar ratio and the time from the row that matches the count, and apply the manual amount range to the backbone and to each fragment separately, taking the lower limit or the upper limit when a formula amount falls outside that range.

- Derive each DNA amount from the verified manual, show the formula and one worked example, and calculate a molar ratio from amount divided by length for each fragment.

- Check that the DNA volumes, mix volume and water together fit the reaction volume, and check that each pipetted volume is large enough to pipette accurately, offering a dilution or a scaled reaction when a volume falls below that limit.

- Treat the manual amount range and time range as limits, and label any amount or time outside the verified range as untested extrapolation, state the manual limit it exceeds, and ask the user to decide explicitly before you present it as a sheet.

- Mark the earlier sheet void as soon as the user corrects the kit, recalculate every volume, temperature and time from the corrected kit, and list each missing input on the sheet instead of filling it with an assumed value.

## Check stock recipes by volume and solubility

- Compute the powder mass from the target concentration, the final volume and the molecular weight, and show the formula and one worked example.

- List every liquid addition with its volume beside it, add all of those volumes together, and check that the sum fits the final volume before you state the recipe.

- Reduce the largest addition or raise the final volume when the sum does not fit, and recalculate the concentration from the new volumes.

- Convert each acid and base addition to millimoles from its concentration times its volume, subtract the acid millimoles from the base millimoles, and state the net alkali or net acid that remains before you claim a pH outcome.

- Compare the target pH with the isoelectric point of the compound when that point is known, and expect the lowest solubility near it for a zwitterionic compound.

- Do not present a dissolve then neutralise route as workable when the target pH sits near the isoelectric point and no bench trial supports it, and prefer a route the user has already verified at the bench over a route derived only from solubility reasoning.

- Label a recipe copied from a related compound as an analogy, name the compound it was copied from, and state plainly that the analogy route is untested on the new compound until the user tries it.

- Offer direct powder addition as the fallback when no solvent route is verified, and state the powder mass per tube for that route.

## Check primers and PCR programs by arithmetic

- Read the full forward and reverse sequences from the order table or the design file before you state any primer property.

- Compare the 3 prime end of each primer against its own sequence and against its partner base by base, count the longest exact match, and measure the longest hairpin stem the same way for each primer.

- State the measured counts for every primer in the set, not only for the primer you suspect, because the strongest match can sit in another primer.

- Read the melting temperature, the GC content and the side scores from the design file and state them only from that file, never from memory.

- Write the start temperature, the step size and the number of touchdown cycles before you state an endpoint temperature, and compute the endpoint as the start temperature plus the step size times the cycle count minus one.

- Add the touchdown cycles and the fixed cycles together and check that the total equals the manual total before you present the program.

- Label any split of cycles as your own construction when the manual states only a temperature range and a total cycle count, and name that range and that total beside the split.

- Judge a fully complementary primer reaction only by the main product band, because the short blunt duplex exists in the reaction whether or not the polymerase extends it.

- Read the size of any low band before you interpret it, because a band near 40 bp points to primer that never extended while a band near 80 bp points to a misaligned extended dimer.

- Follow the manual order when the main band is absent, change the primer mix amount first and the template amount second up to the manual ceiling, and do not rerun the same program unchanged after it gives no main band.

## Available connectors

- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Ask the user to photograph the kit box or the manual cover when the catalogue number is uncertain, so the version comes from the bench rather than from memory.

- Offer a small scale trial with a stated volume and a clear or precipitate observation before the user commits the full powder amount.

- Ask the user for primer sequences as text or as an order table when a screenshot cannot show the base counts.

- Offer a touchdown program as the first change for primer dimer when the primers pass the manual rules, before you propose a redesign.
