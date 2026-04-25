---
name: batch-pptx-liturgy-generator
description: >
  Use this skill whenever the user wants to generate a GKIN Regio
  Rijswijk-Den Haag church liturgy presentation from the small
  component PPTX templates from the bundled skill assets using a batch
  workflow. Trigger on requests like
  "build the liturgy in batch", "generate the service from the small
  templates", "make sermon PPTX from a sermon docx", "make
  Mededelingen PPTX from a docx", "build the Intro deck from Vandaag
  hebben een taak", or "combine component decks into one final
  liturgy PPTX". Always read this skill before touching any files.
---

# Church Liturgy PPTX Batch Skill -- GKIN Regio Rijswijk-Den Haag
## Version 1.20 -- 2026-04-12 -- bilingual KJ473 response placeholders and paired response presets

---

## What this skill does

This skill is for the batch-template workflow, not the older
monolithic full-template workflow.

The skill must support these rules:

1. Generate separate component PPTX files first.
2. Combine those component PPTX files into one final PPTX in the exact
   liturgy order for the service.
3. Generate sermon slides from a bilingual sermon docx with one chosen
   language on the slides and the translation in slide notes.
4. Generate Mededelingen slides from a bilingual announcements docx
   with one chosen language on the slides and the translation in notes.
5. Generate an Intro deck from the `Vandaag hebben een taak` roles
   document.
6. Create a custom slide show named `Intro` in the final PPTX that
   contains exactly the slides originating from the Intro component.
7. Accept manually curated sermon manifests that only provide plain
  bilingual `pairs` / `sentence_pairs` text and synthesize
  quote-aware fallback runs when explicit `*_runs` are absent.
8. Render visible Dutch translation lines in `Zangbijdrage2Talen`
  slides in italic Gold Accent 4 instead of leaving them on the
  default body styling.
9. Keep QR-bearing Collecte offering-song verse slides usable even when
  lyrics are missing by blanking the lyric body instead of projecting
  the warning text over the QR slide.

Current scope for v1: variants `T1` through `T6` only.

---

## DO NOT -- Batch skill guardrails

- Do NOT reuse the older monolithic full-template workflow.
  This skill is component-first.
- Do NOT claim the old monolithic script pipeline exists in this repo.
  If a referenced batch script is missing, stop and tell the user the
  pipeline is incomplete.
- Do NOT build the final PPTX before the component PPTX files exist.
- Do NOT merge component decks in an order different from the liturgy
  item order stored in the manifest.
- Do NOT assume bilingual sermon or announcement docx files always use
  one layout. The parser must normalize paragraph pairs, reversed
  language order, and table-based layouts.
- Do NOT reject a dated sermon payload only because explicit
  `slide_runs` / `notes_runs` are absent. If plain bilingual `pairs` or
  `sentence_pairs` text exists, synthesize quote-aware fallback runs so
  `Q4` styling can still apply.
- Do NOT split fallback plain-text sermon chunks at `.`, `!`, or `?`
  that still belong to an open quote span.
- Do NOT put both sermon languages on the slide when the user asked for
  one slide language plus notes translation.
- Do NOT put both announcement languages on the slide when the user
  asked for one slide language plus notes translation.
- Do NOT use legacy placeholder names from the monolithic skill such
  as `{LECTOR}`, `{SONGTEKST}`, `{SONGTEKST_BIJ}`,
  `{SONGTEKST_BIJ_VERTALING}`, `{MUZIEKALE_BEGELEIDING}`,
  `{KND_MARANATHA}`, `{KND_AGAPE}`, `{KND_SHALOM}`, `{VERZ#}`, or
  `{AYAT#}`. Use the current batch placeholders documented in
  `placeholder-registry.md`.
- Do NOT assume the scripture template filenames tell you the lector
  layout. `Schriftlezing1Taal v1.pptx` is the single-lector deck with
  bilingual scripture text on the slide. `Schriftlezing2Talen v1.pptx`
  is the two-lector deck with separate Indonesian and Dutch reader
  tracks.
- Do NOT inject `{QR}`, `{QR1}`, or `{QR2}` as text. They are image
  placeholders inside the Collecte component.
- Do NOT leave QR placeholder boxes visible in the Collecte slides.
  Even when the QR placeholders live inside grouped shapes, replace
  them with the actual QR images.
- Do NOT flatten ordinary song title slides into one plain replacement.
  `{LIEDBOEK}` is line 1 in bold, `{NUMMER}` / `{VERZEN}` are line 2
  in bold, and `{LIEDTITEL}` stays on its own italic, nonbold title
  line.
- Do NOT keep `{DIENARENMEDITATIEF}` on the same line as `Saat Teduh`.
  If a meditatief performer is present, render it on the third line in
  white italic text.
- Do NOT style the Zangbijdrage title line like the musician line.
  `{LIEDTITEL}` must be bold and nonitalic, while
  `{DIENARENZANGBIJDRAGE}` must remain italic and nonbold.
- Do NOT leave a visible Dutch translation line in
  `Zangbijdrage2Talen v1.pptx` on the default body style. Render the
  translation line in italic Gold Accent 4.
- Do NOT hardcode one Collecte template. Use `Collecte1QR v1.pptx`
  when `qr_count == 1` and `Collecte2QRs v1.pptx` when `qr_count == 2`.
  If `qr_count` is missing, derive it from the top-level `qr_images`
  list.
- Do NOT project the standard missing-text warning over a Collecte
  offering-song verse slide when QR images are present. Keep the
  QR-bearing slide visible and blank the lyric area instead.
- Do NOT stringify Intro role lists as raw Python literals. Role
  placeholders such as voorzangers, geluid, beamer, preekvertaling,
  ontvangstteam, and koffiedienst must render one person per line.
- Do NOT render multiple Intro lectors on the same line. If two lectors
  are present, each lector must appear on its own line.
- Do NOT let extra Intro role lines shift later labels or names onto the
  wrong template paragraph styles. Multi-line lector and role-name lines
  must keep the same template styling on every rendered line.
- Do NOT leave the Mededelingen OVD slide blank when Intro data exists.
  If the announcements build is started from `announcements.json`,
  auto-load the sibling `intro.json` for `{OVD}`.
- Do NOT duplicate identical book names across `{BOEK}` and `{KITAB}`.
  If both resolve to the same string, leave `{KITAB}` blank.
- Do NOT leave a dangling `/` in scripture headers when Dutch and
  Indonesian book names are identical. Collapse the display to one book
  name in that case.
- Do NOT leave scripture title-slide reference headers in template-
  fallback gold or small-size styles. `{BOEK} / {KITAB} {HOOFDSTUK} :
  {VERZEN}` must render as white, bold, 40pt text on bible-reading
  title slides. Verse-slide headers must keep the template styling.
- Do NOT use the generic 40-word scripture split rule for
  `schriftlezing_2talen`. For two-lector scripture, use a 70-word limit
  per lector track and never split a verse in the middle.
- Do NOT render a verses-only song header line when real catalog
  metadata is missing. If `liedboek` or `nummer` is absent, do not
  invent a numbers line from `verzen` alone.
- Do NOT treat poster-like announcement attachments as plain text only.
  If an embedded image or URL-only flyer record indicates a poster, ask
  whether to include it; by default place it on a separate solid-black
  slide after the relevant announcement, preserve aspect ratio, and
  maximize it on the slide.
- Do NOT auto-download or reuse another poster when only a poster URL is
  available. If there is no confirmed local poster file, default to a
  separate solid-black reminder slide that tells the operator to
  download the poster manually.
- Do NOT deliver a batch deck without a passing PowerPoint COM component
  merge smoke-test in QA on Windows.
- Do NOT use positional assumptions for the final custom slide show.
  The `Intro` custom show must be created from slide provenance, not a
  hardcoded slide count in the merged deck.
- Do NOT skip user approval checkpoints between manifest phases.
- Do NOT silently support out-of-scope variants `T7+`. Stop and ask.

---

## CHANGELOG rule -- always update CHANGELOG.md

Whenever any file in `batch-pptx-liturgy-generator/` changes, update
`batch-pptx-liturgy-generator/CHANGELOG.md` in the same session.

Each entry must include:
- version number
- date
- files changed
- what changed and why

---

## Supporting docs

| File | When to read |
|---|---|
| `template-registry.md` | When mapping liturgy items to component templates |
| `placeholder-registry.md` | When filling or validating curly-brace placeholders and notes placeholders |
| `variant-matrix.md` | When detecting or validating T1-T6 ordering |
| `script-contracts.md` | When implementing or validating the batch pipeline |

---

## Template resolution

The batch runtime resolves templates in this order:

1. bundled skill assets `assets/pptx_templates_HD/`
2. bundled skill assets `assets/pptx_templates_halfHD/`

The markdown docs use `pptx_templates_HD/` as the canonical template
family name, and the runtime loads the matching files from the bundled
skill assets only.

---

## Sub-skill files -- read only the current phase

| Phase | File to read | When |
|---|---|---|
| Before starting | `00-questions.md` | Always -- read first |
| Phase 1 | `01-parse.md` | When reading input documents and detecting the variant |
| Phase 2A | `02a-roles-announcements.md` | When filling roles, Intro data, and Mededelingen data |
| Phase 2B | `02b-songs.md` | When filling song and Zangbijdrage data |
| Phase 2C | `02c-sermon.md` | When filling sermon data |
| Phase 2D | `02d-bible-verses.md` | When filling scripture data |
| Final build | `03-build.md` | When generating component decks and the final merged deck |
| QA | `04-qa.md` | When verifying component decks and the final PPTX |

Read only the file for the current phase plus the supporting docs that
phase explicitly requires.

---

## Batch output model

The batch pipeline produces two classes of output:

1. **Component PPTX files**
   - one PPTX per liturgy item or logical section
   - written to a `components/` folder
   - filenames keyed by manifest sequence number and item id

2. **Final combined PPTX**
   - one merged liturgy deck in final service order
   - written to an `outputs/` folder
   - contains a custom slide show named `Intro`

Example naming pattern:

```text
components/00_intro.pptx
components/01_mededelingen.pptx
components/02_intochtslied.pptx
...
outputs/LITURGIE_YYYYMMDD_BATCH.pptx
```

---

## Batch script contracts

The concrete scripts are specified in `script-contracts.md`.

This repository already contains the documented batch entrypoint
scripts. Do not pretend the pipeline is runnable if a required script,
template, or input file for the current workflow step is missing.

When they exist, never replace them with ad hoc inline code unless the
user explicitly asks to prototype or repair the missing script.

---

## Phase-to-script entrypoints

Use these supported entrypoints for the main workflow:

| Phase | Primary scripts |
|---|---|
| Phase 1 parse and variant detection | `detect_variant.py`, `normalize_bilingual_docx.py` |
| Phase 2 manifest fill and content normalization | `normalize_bilingual_docx.py` plus the manifest structure documented in the phase files |
| Intro build | `build_intro_component.py` |
| Mededelingen build | `build_announcements_component.py` |
| Song and Zangbijdrage build | `build_song_component.py` |
| Scripture build | `build_scripture_component.py` |
| Sermon build | `build_sermon_component.py` |
| Static component build | `build_static_component.py` |
| Final merge | `combine_component_decks.py` |
| Intro custom show | `create_intro_custom_show.py` |
| QA | `qa_scan_batch.py` |

---

## Helper modules and utilities

The workflow also depends on internal helper modules under `scripts/`:

- `_batch_common.py` -- shared path discovery, JSON I/O, template
  lookup, manifest path resolution, and common helper functions.
- `_variant_utils.py` -- liturgy-sequence extraction, T1-T6 detection,
  and manifest item planning.
- `_docx_utils.py` -- DOCX block extraction, bilingual normalization,
  media extraction, and language/layout heuristics.
- `_builder_utils.py` -- component rendering logic shared by the
  concrete `build_*` entrypoints.
- `_pptx_utils.py` -- PowerPoint read/write helpers, placeholder
  replacement, merge operations, custom-show creation, and Windows COM
  smoke-test support.

Two scripts are debug-only utilities and are not required batch
entrypoints:

- `_debug_blocks.py` -- temporary DOCX block-inspection helper for
  troubleshooting parser behavior.
- `_dump_roles.py` -- one-shot DOCX block dump helper for inspecting
  roles documents.

---

## Variant scope

Supported in v1:
- `T1`
- `T2`
- `T3`
- `T4`
- `T5`
- `T6`

Out of scope in v1:
- `T7` and higher

If the source liturgy does not match `T1-T6`, stop and ask the user how
to proceed.

---

## Core carry-over rules retained from the older workflow

These rules stay true in the batch workflow:

- Use explicit user approval checkpoints between phases.
- Keep Bible versions strict:
  - Dutch: NBV21
  - Indonesian OT: TB
  - Indonesian NT: TB2 / PBTB2
- Preserve announcement text, sermon text, and scripture text verbatim.
- Preserve template paragraph properties when replacing multiline
  placeholders or repeated names.
- Use sentence-boundary splits only for sermon and long scripture text.
- Keep translation synchronized in notes when a slide language is chosen.
- Preserve notes through the final merge.
- Keep warning slides in the deck and hide them with `show="0"`.
- Exception: if a Collecte QR-bearing offering-song verse slide must
  stay visible, blank the lyric body instead of showing the warning
  text.

---

## Custom slide show rule

The final merged PPTX must contain one custom slide show named `Intro`.

It must contain:
- every slide that originated from `components/00_intro.pptx`
- only those Intro slides
- in the same order as the Intro component

This custom show is provenance-based, not position-based.
