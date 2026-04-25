# GKIN Batch Liturgy Run Example

This file is a filled example for reference and copy-paste. Review every value before using it for a real service run.

Run the GKIN batch liturgy workflow end to end using `.agents/skills/batch-pptx-liturgy-generator/SKILL.md`. Follow the skill exactly and do not use the old monolithic workflow.

Read `.agents/skills/batch-pptx-liturgy-generator/00-questions.md` first, and treat the following as my explicit answers to Q1-Q5:

Q1. Mededelingen slide language: nl
Q2. Sermon slide language: id
Q3. Zangbijdrage lyrics: available. If available, source language: id. Translation available: yes. Translation language: nl.
Q4. Sermon quoted text styling: italic_gold_quotes
Q5. Delivery mode: build_final

DOCX folder: DOCX/2026/20260412
Service folder: PPTX/2026/20260412

Environment prerequisite:

- Run this from a Windows machine with Microsoft PowerPoint installed locally.
- Activate `gkin-pptx`, prepared from the repository-root `environment.yml`, before running the documented Python scripts.

Use the dated source files for this service, including the liturgy docx, sermon docx, Mededelingen docx, and `Vandaag hebben een taak` roles docx, wherever they live for this date in this repo.

Before building anything:

- Validate that the required batch scripts from `.agents/skills/batch-pptx-liturgy-generator/script-contracts.md` exist and are runnable.
- If any required script or required input file is missing, stop and tell me exactly what is missing.
- Detect the liturgy variant and stop if it is outside `T1` to `T6`.

Execution requirements:

- Save or update the dated manifest draft and final manifest in the service folder.
- Show the compact Phase 1 plan summary.
- Treat this prompt as my standing approval to continue through the required phase checkpoints after each phase summary, unless you hit a missing input, out-of-scope variant, or contract violation.
- Build all component PPTX files first.
- If `Q5` is `build_final`, merge the final deck only after component generation succeeds, then create the `Intro` custom slide show, then run QA.
- QA must include the Windows PowerPoint COM merge smoke test.

Deliverables:

- The generated component PPTX paths
- The final merged PPTX path if built
- The `Intro` custom show status
- A concise QA summary
- Any warnings, missing content, or manual follow-up needed before service
