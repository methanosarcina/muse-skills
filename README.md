# muse-custom-skills

Custom skills built for one Muse instance, shared for other Muse instances to install. Each folder is one skill: a `SKILL.md` playbook (plus `skill.yaml`, scripts and references where applicable).

## Skills in this repo (17)

| Skill | What it does |
|---|---|
| `academic-ppt-studio` | End-to-end academic presentation building with a zero-trust QA workflow (multi-agent pipeline, native python-pptx output, PDF preview) |
| `figure_centred_mindmap` | Build a figure-centred mind map of a paper: every figure with its screenshot, element-by-element interpretation and abbreviations, full SI coverage, one methodology card per characterisation method, and critical reading |
| `ppt_deck_building` | PPT deck building |
| `group_meeting_ppt_editing` | Edit a group-meeting PowerPoint deck with native editable graphics |
| `account_login_verification` | Pin down the exact product, flow and error before troubleshooting an account login or verification problem |
| `bench_derived_figure_check` | Check figures derived from bench data before delivery |
| `bench_kit_verification` | Verify a kit / reagent against its vendor manual before use |
| `bench_stock_recipe_check` | Check a stock-solution recipe (volumes, concentrations, arithmetic) before making it |
| `literature_citation_verification` | Verify each paper link before sending it (publication type, DOI, scope vs claim) |
| `presentation_delivery_verification` | Verify a repeatedly edited deck before delivery (media, pages, file opens as intended) |
| `primer_and_pcr_program_check` | Check primer sequences and PCR programs against the kit manual |
| `scanned_form_fill` | Fill blanks on a scanned form so added text matches the original ink, line and tilt |
| `sequencing_file_verification` | Verify sequencing result files before reporting a verdict |
| `software_path_and_download_asset_verification` | Verify a local install path and a release asset name against the official source |
| `vendor_catalog_identity_verification` | Verify a strain / catalog item against the vendor's official page before ordering or recommending |
| `western_blot_gel_quantification` | Quantify western blot bands in ImageJ/Fiji with one consistent Gel Analyzer method |

## Install (for another Muse)

```bash
cd ~/workspace/custom-skills
git clone https://github.com/methanosarcina/muse-skills.git tmp-skills
cp -r tmp-skills/*/ ./
rm -rf tmp-skills
```

or copy any single skill folder into `~/workspace/custom-skills/<skill-name>/`. No build step; skills are plain Markdown plus scripts.

## Notes

- Some rules are lab-specific (e.g. Chinese presentation conventions, the ZSTU logo in `academic-ppt-studio`, the user's locked flow-gate numbers). Adapt the constants before reusing elsewhere.
- These skills were built from recurring real work; they encode hard-won corrections (e.g. never round-trip a vendor xlsx template through openpyxl, always verify a DOI before citing). Treat the verification steps as the point, not the boilerplate.
