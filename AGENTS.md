# AGENTS.md

## Repository expectations

- Use the batch-template workflow for liturgy generation tasks. Do not use or recreate any older monolithic full-template pipeline.
- When the task is to build GKIN Regio Rijswijk-Den Haag liturgy PPTX output from the small component templates in `pptx_templates_HD`, first read `.agents/skills/batch-pptx-liturgy-generator/SKILL.md` before touching files.
- Follow the phase docs referenced by that skill and read only the phase file needed for the current step plus any explicitly required supporting docs.
- Treat `.agents/skills/batch-pptx-liturgy-generator/` as the source of truth for the batch workflow documentation in this repository.

## Execution rules

- Prefer the supported batch entrypoint scripts under `.agents/skills/batch-pptx-liturgy-generator/scripts/` instead of writing ad hoc one-off scripts.
- Use the contracts in `.agents/skills/batch-pptx-liturgy-generator/script-contracts.md` when deciding which script to run for parse, component build, merge, and QA work.
- Supported batch scope is variants `T1` through `T6` only. If a service falls outside `T1-T6`, stop and ask how to proceed.
- Preserve the component-first order: generate component decks first, then merge, then create the `Intro` custom show, then run QA.
- Never merge component decks in a different order from the manifest liturgy order.

## Environment expectations

- Run this repository in the local Windows environment when doing final PPTX merge or QA that depends on PowerPoint.
- Final deck merge currently depends on PowerPoint COM automation in `.agents/skills/batch-pptx-liturgy-generator/scripts/_pptx_utils.py` and is not a Linux or cloud-sandbox workflow.
- QA should include the PowerPoint COM merge smoke-test on Windows unless the user explicitly asks to skip it.
- Use the `gkin-pptx` conda environment if Python commands need the project environment.
- Prepare `gkin-pptx` from the repository-root `environment.yml` when setting up a new maintainer machine.
- Workspace extension recommendations live in `.vscode/extensions.json` and can be installed from the repository root with `install-vscode-extensions.ps1` on a new maintainer machine.
- If Conda package resolution is not usable on the target machine, use the same environment and install the fallback package set `python-pptx`, `lxml`, and `Pillow` with `pip`.

## Output and data rules

- Keep component outputs under `components/` and final merged decks under `outputs/`.
- Preserve slide notes, hidden-slide state, and provenance during merge.
- Do not rebuild final decks by cloning slides through `python-pptx` when the documented workflow expects a fidelity-preserving PowerPoint-native merge path.
- Do not change placeholder naming conventions or reintroduce legacy placeholder names from older workflows.

## User interaction rules

- Keep explicit approval checkpoints between manifest phases for liturgy-generation work.
- If a required documented script is missing, stop and say the batch pipeline is incomplete instead of inventing an undocumented replacement.
- If quoted sermon text color or sermon styling is being changed, ask the user first when the workflow requires that decision.
