# GKIN Batch PPTX Builder

This repository builds GKIN Regio Rijswijk-Den Haag liturgy PowerPoint files from the dated source documents for a service.

The intended operator experience is: open this repo in VS Code, use Copilot Chat, answer a few plain-language questions, and let the documented batch workflow build the PPTX files.

## 1. Who This Is For

This setup is meant for church operators who may not be comfortable with Python or the command line.

You do not need to know the internal batch scripts.

## 2. Prerequisites

- Windows OS
- Microsoft PowerPoint
- VS Code with GitHub Copilot Chat enabled and this repository opened in VS Code
- Miniconda or Anaconda available in a terminal

## 3. Operator Setup

Do this once on a new machine before generating liturgy PPTX files.

### 3.1 Create the Python Environment

Use the repository-root `environment.yml` to prepare the supported Conda environment on Windows:

```powershell
conda env create --file environment.yml
conda activate gkin-pptx
```

The documented batch scripts currently depend on these Python packages:

- `python-pptx`
- `lxml`
- `Pillow`

If Conda package resolution is not usable on the target machine, activate `gkin-pptx` and install the fallback package set explicitly:

```powershell
pip install python-pptx lxml Pillow
```

### 3.2 Install Workspace Extensions

VS Code workspace extensions are tracked in [.vscode/extensions.json](.vscode/extensions.json). Install the recommended set in one command with:

```powershell
powershell -ExecutionPolicy Bypass -File .\install-vscode-extensions.ps1
```

VS Code will also prompt you to install these workspace recommendations when you open the repo. The install script requires the `code` CLI to be available in `PATH`; verify that with `code --version` if needed.

### 3.3 Verify the Setup

Use this quick verification pass after setup:

```powershell
conda activate gkin-pptx
python -c "import importlib.metadata as m; import pptx, lxml, PIL; print('python-pptx=' + m.version('python-pptx')); print('lxml=' + m.version('lxml')); print('Pillow=' + m.version('Pillow'))"
(Get-Content .vscode/extensions.json -Raw | ConvertFrom-Json).recommendations | ForEach-Object {
    if (code --list-extensions | Select-String -SimpleMatch $_) {
        "OK $_"
    }
    else {
        "MISSING $_"
    }
}
```

The Python command should print package versions, and the extension check should report `OK` for every recommended extension.

## 4. Files To Prepare For A Service

Have the dated service files ready before you start:

- liturgy DOCX
- sermon DOCX
- Mededelingen DOCX
- `Vandaag hebben een taak` roles DOCX
- any announcement poster image files you want included
- any Zangbijdrage lyric and translation details

The current supported scope is liturgy variants `T1` through `T6`.

## 5. Quick Start

1. Open this repository in VS Code.
2. Open a terminal and run `conda activate gkin-pptx`.
3. Open Copilot Chat.
4. Start with the workspace prompt `/start-gkin-liturgy-run`.
5. If you do not see that prompt in chat, open [.github/prompts/start-gkin-liturgy-run.prompt.md](.github/prompts/start-gkin-liturgy-run.prompt.md) and paste its contents into Copilot Chat.
6. Answer the questions in plain language.
7. Approve each workflow phase when asked.
8. Collect the generated files from the dated service folder.

## 6. What The Guided Chat Will Ask You

The guided run will ask for:

- the service folder or service date
- the language for the Mededelingen slides
- the language for the sermon slides
- whether Zangbijdrage lyrics and a translation are available
- whether sermon quotations should use gold italic styling
- whether to stop after component PPTX files or continue through the final merged PPTX

## 7. Where Output Files Go

The batch workflow writes outputs inside the dated service folder:

- `components/` for individual component decks
- `outputs/` for the final merged deck and related output files

## 8. Recommended Beamer Operator Path

Use Copilot Chat as the front door for this repo.

Paste this into Copilot Chat and replace the values before running it:

```text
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
```

Use `conda activate gkin-pptx` before running any of the documented Python entrypoints.

Final merge and QA depend on local Windows PowerPoint automation.

## 9. For Maintainers

If you need the expert-facing reusable prompt instead of the guided operator prompt, use [.github/prompts/run-gkin-batch-liturgy.prompt.md](.github/prompts/run-gkin-batch-liturgy.prompt.md).

If you need a filled example, see [docs/prompt-examples/run-gkin-batch-liturgy.example.md](docs/prompt-examples/run-gkin-batch-liturgy.example.md).

If you are preparing a fresh operator machine, use the operator setup steps above as the supported installation path.

## 10. Remarks

### Remark 1

Do not start from [build_all.py](build_all.py). That file is not the documented operator workflow.

The real workflow is defined by the batch skill and its phase docs:

- [AGENTS.md](AGENTS.md)
- [.agents/skills/batch-pptx-liturgy-generator/SKILL.md](.agents/skills/batch-pptx-liturgy-generator/SKILL.md)
- [.agents/skills/batch-pptx-liturgy-generator/00-questions.md](.agents/skills/batch-pptx-liturgy-generator/00-questions.md)
- [.github/prompts/run-gkin-batch-liturgy.prompt.md](.github/prompts/run-gkin-batch-liturgy.prompt.md)
