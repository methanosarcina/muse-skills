# Account login verification

## Pin the premise before you troubleshoot

- Ask for the exact product, the exact flow and the exact error text before you give any troubleshooting steps.

- Treat a short user message as ambiguous when it does not name the product, such as a QR scan or an SMS step that could belong to registration, login or an eligibility check.

- Ask one short clarifying question instead of writing a long answer when any of the product, the flow or the error is still unknown.

- Quote the error text back exactly as the user gave it, and do not paraphrase it into a different problem.

## Ask for the screen before you name the step

- When the user reports a verification page only by a status phrase such as verification in progress, do not name the step the page is on.

- Ask for a screenshot of that page before you diagnose it, because the same status phrase can appear on an outbound SMS wait, an inbound code wait and a device auto verification page.

- Say what you need to see in the screenshot, such as the heading, any code entry box and which device or switch the page names.

- Do not tell the user to wait for a code, check sent messages or enter a code until the screenshot shows which page it is.

- After the screenshot arrives, name the page from what it actually shows before you give the next step.

## Separate registration, login and eligibility

- Name the flow from what the user actually did, because registration, login and an eligibility check can share the same QR scan and SMS step and need different fixes.

- Do not assume Gmail registration from a Google QR scan plus an SMS, because the same steps appear in login verification for another product.

- Check eligibility separately from credentials, because a login can succeed while a product eligibility check fails on account association, region or age.

- Distinguish an incoming code the user receives from an outbound SMS the user sends, because a sent message that never reaches the service leaves the page spinning while the phone shows sent.

## Give one settling check at a time

- Give the single check that separates the leading explanations before you offer retries, node changes or a different phone number.

- For a Google case, name the account terms page country check first, because the country associated with the account can decide eligibility while the current IP cannot change it.

- Do not offer repeated retries or node changes until that settling check is known, because repeated attempts can trigger a cooldown and hide the real cause.

- Give the step in front of the user plus its next checkpoint, and wait for the result before you give the next step.

## Withdraw a wrong track plainly when corrected

- Say plainly that the earlier track does not apply as soon as the user corrects the product or the flow, and name the track you are withdrawing.

- Void the earlier advice in the same reply, and do not carry its steps into the corrected track without checking each one against the new premise.

- Do not salvage the old answer by reframing it, because a registration fix cannot help a login eligibility failure.

- Record the corrected product, flow and error exactly as the user stated them, and use only those for the next answer.

## Available connectors

- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Ask the user to photograph or copy the exact error screen when the product is still unclear, so the premise comes from the screen rather than from memory.

- Offer the account settings page where the user can verify phone or age first when the product allows it, and only then return to the product verification step.
