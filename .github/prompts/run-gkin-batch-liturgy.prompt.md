---
description: Run the GKIN batch liturgy workflow end to end for a dated service folder with explicit Q1-Q5 answers, contract validation, component build, optional final merge, and QA.
---

# GKIN Batch Liturgy Run Template

This is the canonical reusable template. Replace the bracketed values before running this prompt.

For a concrete filled example, see `docs/prompt-examples/run-gkin-batch-liturgy.example.md`.

Run the GKIN batch liturgy workflow end to end using `.agents/skills/batch-pptx-liturgy-generator/SKILL.md`. Follow the skill exactly and do not use the old monolithic workflow.

Read `.agents/skills/batch-pptx-liturgy-generator/00-questions.md` first, and treat the following as my explicit answers to Q1-Q5:

Q1. Mededelingen slide language: [id or nl]
Q2. Sermon slide language: [id or nl]
Q3. Zangbijdrage lyrics: [available or missing]. If available, source language: [language]. Translation available: [yes or no]. Translation language: [language or n/a].
Q4. Sermon quoted text styling: [italic_gold_quotes or default]
Q5. Delivery mode: [build_final or components_only]

DOCX folder: [DOCX/YYYY/YYYYMMDD]
Service folder: [PPTX/YYYY/YYYYMMDD]

Environment prerequisite:

- Run this from a Windows machine with Microsoft PowerPoint installed locally.
- Use the repository-root `environment.yml` to create `gkin-pptx` if it does not exist yet, then activate it before running Python commands.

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