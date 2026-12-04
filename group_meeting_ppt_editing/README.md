# Group meeting PPT editing skill

A portable skill folder, distilled from a real group meeting deck that
went through repeated python-pptx edits, a PowerPoint repair prompt, and
several video and layout corrections.

## What is inside

- `SKILL.md`: the instructions an agent follows when editing a deck.
- `skill.yaml`: the skill descriptor.
- `scripts/check_ppt.py`: read-only deck check. Reports slide count,
  shapes, pictures, media shapes, speaker notes and video timing entries
  per slide. Run it on the delivered file, after the LibreOffice re-save.
- `scripts/strip_notes.py`: clears speaker notes from every slide into a
  new file. It refuses to overwrite its input.
- `references/ppt_workflow.md`: fonts, layout rules, the edit, clean and
  check pipeline, and the known failure modes.

## Install on your own computer

For Muse: copy this whole folder into your agent's custom skills
directory, for example `~/workspace/custom-skills/group_meeting_ppt_editing/`,
and keep the folder name and `skill.yaml` name identical.

For another agent: the folder still works as instructions plus tools.
Point the agent at `SKILL.md`, and give it the scripts. The scripts need
Python 3 and `python-pptx` (`pip install python-pptx`). The cleaning step
needs LibreOffice (`soffice`).

## It is not a binary plugin

There is no installer and no compiled plugin here, because the work is a
method plus two small scripts, not a program. The skill format is the
portable form: the same folder works on any machine that has Python,
python-pptx and LibreOffice, and the instructions in `SKILL.md` can be
read by any agent.

## What it does not cover

- It does not install PowerPoint and cannot check a file in real
  PowerPoint. That final check stays with the user on Windows or Mac.
- It does not contain the original deck, its videos, its emblem or any
  project data. Bring your own deck and adjust the fonts, emblem and
  slide numbering in `references/ppt_workflow.md` to match it.
