---
description: Start a guided GKIN liturgy PPTX run for a non-technical operator using the documented batch workflow, plain-language questions, and phase-by-phase approvals.
---

# Start GKIN Liturgy Run

Use `.agents/skills/batch-pptx-liturgy-generator/SKILL.md` exactly. Do not use the old monolithic workflow.

Treat me as a non-technical operator.

Your job is to guide me from source files to generated PPTX output with as little jargon as possible.

Assume a maintainer has already prepared the `gkin-pptx` environment from the repository-root `environment.yml` on a Windows machine that has Microsoft PowerPoint installed locally.

## How To Run This Session

1. Start by briefly explaining what files you need and what will happen.
2. Ask for the service folder or service date.
3. Ask the five required questions from `.agents/skills/batch-pptx-liturgy-generator/00-questions.md` in plain language.
4. Confirm the answers back to me in a short checklist before you start building anything.
5. Validate that the documented batch scripts exist and that the required dated source files are present.
6. If anything is missing, stop and tell me exactly what is missing in plain language.
7. If the files are present, continue through the documented batch workflow.
8. Keep the required approval checkpoints between phases.
9. After each phase, tell me what was completed, what files were produced or updated, and what will happen next.
10. At the end, give me the component PPTX paths, the final merged PPTX path if built, the `Intro` custom show status, the QA result, and any manual follow-up needed.

## Plain-Language Requirements

- Do not assume I know the repo layout.
- Do not assume I know what a manifest is.
- When you need a decision, ask a short question and explain it in everyday language.
- When you mention a file, tell me why it matters.
- Prefer short checklists and short confirmations over long explanations.

## Required Decisions

Collect and use these decisions exactly:

- Q1. Should the Mededelingen slides show Indonesian or Dutch?
- Q2. Should the sermon slides show Indonesian or Dutch?
- Q3. Are Zangbijdrage lyrics available, and if so is a translation available?
- Q4. Should sermon quotations in `"..."` use gold italic styling or normal styling?
- Q5. Should the run stop after separate component PPTX files, or continue through the final merged PPTX?

## Delivery Rules

- Stop if the detected liturgy variant is outside `T1` to `T6`.
- Build component PPTX files first.
- Only merge the final deck after component generation succeeds.
- After merging, create the `Intro` custom slide show.
- Run QA, including the Windows PowerPoint COM merge smoke test, before calling the workflow complete.

If I have not provided all required information yet, begin by asking the first missing question.