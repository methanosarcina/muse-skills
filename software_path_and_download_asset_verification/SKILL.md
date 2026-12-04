# Software path and download asset verification

## Verify a local path before you state it

- Ask the user for the app name and version before you give an install folder or a file path.

- Check the official docs or the app settings screen for the managed file location before you state a folder.

- Give the menu route that shows the location in the app when the location is managed by the app, instead of quoting an absolute path from memory.

- Ask the user to confirm the folder on their own machine when you cannot inspect that machine, and state the exact check they should run.

- Label a path as unconfirmed when no doc, settings screen, or user confirmation supports it, and do not present it as a step to follow.

## Verify a download asset before you quote it

- Open the official release page and read the asset list before you quote a download filename.

- Copy the exact filename from the asset list, including its version and platform parts, instead of building it from a version number you remember.

- Match the asset to the user operating system and processor before you recommend it, and name the match you used.

- Do not quote an asset name you have not seen on the release page, and tell the user to pick it from the asset list when you have not opened that page.

- Check the release version on the same page as the asset list, because a version from an older release can point to a filename that no longer exists.

## Present what you verified and what is still unconfirmed

- State the source you checked for each path and each asset name in the instruction you give.

- Separate the steps you verified from the steps the user still needs to confirm on their machine.

- Correct a path or an asset name in the same conversation as soon as a check disproves it, and name the wrong value and the correct value plainly.

- Keep a manual replacement step separate from a managed update step, because the two routes use different folders and different risks.

## Available connectors

- Use `muse.connector_search` to find other connectors and `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Offer the in app update route first when the app provides one, because it avoids a manual file replacement.

- Offer to walk through the settings screen with the user when the folder location is unclear, instead of guessing a folder.
