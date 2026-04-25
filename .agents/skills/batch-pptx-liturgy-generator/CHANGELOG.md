# CHANGELOG -- batch-pptx-liturgy-generator skill

This file is for version tracking only. It is not part of the build
workflow and should not be loaded during a live generation run unless
the user is editing the skill itself.

## v1.20 -- 2026-04-12

### Switched KJ473 to bilingual placeholders and paired response presets

#### Files changed in v1.20

- `CHANGELOG.md`
- `02d-bible-verses.md`
- `03-build.md`
- `placeholder-registry.md`
- `script-contracts.md`
- `scripts/_builder_utils.py`
- `scripts/build_scripture_component.py`

#### What changed and why in v1.20

- Updated the KJ473 documentation to match the renamed PPTX placeholders `{KJ473NL}` and `{KJ473ID}` instead of the old single `{KJ473}` token.
- Documented the bilingual default response pair `Halleluja` / `Haleluya` and the supported alternate pairs `Hosianna` / `Hosiana` and `Maranatha` / `Maranatha`.
- Updated the scripture builder so the KJ473 helper now injects Dutch and Indonesian response text separately and exposes named response presets plus optional per-language overrides.

## v1.19 -- 2026-04-11

### Removed repo-root template fallback in favor of bundled skill assets only

#### Files changed in v1.19

- `CHANGELOG.md`
- `SKILL.md`
- `template-registry.md`
- `placeholder-registry.md`
- `scripts/_batch_common.py`

#### What changed and why in v1.19

- Updated the skill docs to state that template resolution now uses the bundled skill assets only, rather than checking repo-root template folders first.
- Removed the repo-root template fallback from `_batch_common.py` so runtime behavior matches the documented skill workflow.
- Kept `pptx_templates_HD` as the canonical template family name in the docs while making `assets/pptx_templates_HD` and `assets/pptx_templates_halfHD` the only supported runtime locations.

## v1.18 -- 2026-04-11

### Aligned the skill docs with the current packaged runtime and script inventory

#### Files changed in v1.18

- `CHANGELOG.md`
- `SKILL.md`
- `script-contracts.md`
- `template-registry.md`
- `placeholder-registry.md`

#### What changed and why in v1.18

- Updated `SKILL.md` to remove stale documentation-only wording now that the documented batch entrypoints are present in `scripts/`.
- Updated the skill version banner and clarified that template lookup can resolve from repo-root template folders or bundled skill assets.
- Added an explicit phase-to-script entrypoint map and a helper-module section so every Python file in the skill package now has a documented role, including the debug-only utilities.
- Reworded the older monolithic-workflow references so the guidance stays valid without pointing to a repo location that is not part of the current skill package.
- Updated `script-contracts.md`, `template-registry.md`, and `placeholder-registry.md` so their wording matches the current portable `.agents/skills` runtime behavior.

## v1.17 -- 2026-04-11

### Made the skill package layout portable across agent-specific skill roots

#### Files changed in v1.17

- `CHANGELOG.md`
- `scripts/_batch_common.py`

#### What changed and why in v1.17

- Fixed batch path discovery so the runtime finds the repository root correctly when the skill is stored under `.agents/skills/`, `.github/skills/`, or `.claude/skills/` instead of the older top-level `skill/` folder.
- Added template-directory discovery that prefers repo-root template folders when present and otherwise falls back to bundled skill assets under `assets/pptx_templates_HD` or `assets/pptx_templates_halfHD`.

## v1.16 -- 2026-04-11

### Preserved template styling for announcements and scripture titles while splitting long announcement bodies

#### Files changed in v1.16

- `CHANGELOG.md`
- `scripts/_builder_utils.py`

#### What changed and why in v1.16

- Fixed plain-text announcement rendering so missing `*_runs` style fields no longer force `bold=False` or `italic=False`, which lets template-defined title styling stay intact for manually curated `announcements.json` payloads.
- Fixed scripture title-slide reference rendering so the title-style override no longer clears template italics from Indonesian book-name runs.
- Added sermon-like announcement body chunking so long Mededelingen topics split across multiple body slides instead of overrunning a single slide.
- Normalized comma-separated verse lists in song and scripture headers so values such as `1,2` and `1,3-14` render as `1, 2` and `1, 3-14`.

## v1.15 -- 2026-04-11

### Documented sermon fallback runs and Collecte QR warning handling

#### Files changed in v1.15

- `CHANGELOG.md`
- `02b-songs.md`
- `02c-sermon.md`
- `03-build.md`
- `04-qa.md`
- `placeholder-registry.md`
- `script-contracts.md`
- `SKILL.md`
- `scripts/_builder_utils.py`

#### What changed and why in v1.15

- Documented that `_builder_utils.py` now accepts dated sermon payloads
  that only carry plain bilingual `pairs` or `sentence_pairs` text and
  synthesizes quote-aware fallback runs when explicit `*_runs` are
  absent.
- Documented that sermon fallback chunking now keeps `.`, `!`, and `?`
  inside open quote spans from splitting the quote into the wrong slide
  chunk, so `Q4=italic_gold_quotes` still styles the intended text.
- Documented the Collecte-offering behavior change where QR-bearing
  verse slides stay usable even when lyrics are missing: the builder now
  keeps the QR slide visible with a blank lyric area instead of
  projecting the warning text over the offering slide.
- Updated the top-level `SKILL.md` overview and guardrails so those
  same sermon, Zangbijdrage, and Collecte behaviors are discoverable
  without reading the phase-specific markdown first.

## v1.14 -- 2026-04-10

### Styled Dutch Zangbijdrage translations in Gold Accent 4

#### Files changed in v1.14

- `CHANGELOG.md`
- `02b-songs.md`
- `04-qa.md`
- `placeholder-registry.md`
- `scripts/_builder_utils.py`

#### What changed and why in v1.14

- Updated the song renderer so `Zangbijdrage2Talen` translation text can
  render as italic Gold Accent 4 on the slide instead of inheriting the
  default body styling.
- Fixed bilingual Zangbijdrage rendering for templates that keep
  `{LIEDTEKSTBIJ}` and `{LIEDTEKSTBIJVERTALING}` inside the same text
  box, so the visible slide now interleaves original and translation
  lines correctly instead of dropping the translation text.
- Documented and QA-tracked the rule that visible Dutch translation
  lines in bilingual Zangbijdrage slides must use italic plus Gold
  Accent 4.

## v1.13 -- 2026-04-03

### Fixed sermon front-matter detection for quoted titles and scripture-reference headers

#### Files changed in v1.13

- `CHANGELOG.md`
- `scripts/_docx_utils.py`

#### What changed and why in v1.13

- Extended the sermon fallback normalizer so quoted sermon title lines and leading scripture-reference header lines such as `Pemb Alk:` and `Schriftlezing:` are treated as front-matter during the initial contiguous skip.
- This fixes bilingual sermon DOCX files where the opening title and reference lines are split into separate Indonesian and Dutch paragraphs, which previously left those headers in the body stream and broke sectionwise paragraph pairing.

## v1.12 -- 2026-04-03

### Added template-folder fallback and warning-slide hiding for missing sermon/scripture content

#### Files changed in v1.12

- `CHANGELOG.md`
- `scripts/_batch_common.py`
- `scripts/_builder_utils.py`

#### What changed and why in v1.12

- Added a template-directory fallback so the batch runtime uses `pptx_templates_HD` automatically when `pptx_templates` is not present in the workspace.
- Extended warning-slide handling beyond songs so sermon body slides with the standard missing-text warning are hidden automatically.
- Extended scripture and Collecte scripture handling so warning-only verse payloads hide those incomplete slides instead of leaving visible placeholder content in the review deck.

## v1.11 -- 2026-04-02

### Restored sermon title metadata and QA detection

#### Files changed in v1.11

- `CHANGELOG.md`
- `03-build.md`
- `04-qa.md`
- `scripts/build_sermon_component.py`
- `scripts/qa_scan_batch.py`

#### What changed and why in v1.11

- Fixed `build_sermon_component.py` so sermon builds recover missing title metadata from the sibling dated `manifest.json` when a normalized `sermon.json` lacks `{PREEKTITEL}` and `{JUDULKHOTBAH}` source fields.
- Added QA detection for a blank sermon title slide that only shows `Prediking` / `Khotbah`, so missing bilingual sermon titles fail validation instead of silently passing.

## v1.10 -- 2026-04-02

### Narrowed scripture header overrides to title slides only

#### Files changed in v1.10

- `CHANGELOG.md`
- `SKILL.md`
- `03-build.md`
- `04-qa.md`
- `scripts/_builder_utils.py`

#### What changed and why in v1.10

- Narrowed scripture reference styling so white, bold, 40pt formatting applies only to bible-reading title slides.
- Restored scripture verse-slide headers to the template's original formatting while keeping title-slide rendering explicit enough to collapse duplicate book names safely.

## v1.9 -- 2026-04-01

### Fixed scripture header styling and Intro lector paragraph mapping

#### Files changed in v1.9

- `CHANGELOG.md`
- `SKILL.md`
- `03-build.md`
- `04-qa.md`
- `scripts/_builder_utils.py`

#### What changed and why in v1.9

- Fixed Intro assignment slide rendering so extra lector and role-value lines keep the template role-name styling instead of shifting later labels and names onto the wrong paragraph formats.
- Fixed scripture title-slide reference rendering so `{BOEK} / {KITAB} {HOOFDSTUK} : {VERZEN}` now renders as white, bold, 40pt text without changing verse-slide header styling.

## v1.8 -- 2026-04-01

### Fixed grouped QR injection, manual URL-poster slides, scripture styling, and COM QA smoke-test

#### Files changed in v1.8

- `CHANGELOG.md`
- `SKILL.md`
- `02a-roles-announcements.md`
- `03-build.md`
- `04-qa.md`
- `script-contracts.md`
- `scripts/_builder_utils.py`
- `scripts/_pptx_utils.py`
- `scripts/qa_scan_batch.py`

#### What changed and why in v1.8

- Fixed Collecte QR injection so QR placeholders inside grouped shapes are replaced by actual QR images instead of leaving empty white boxes.
- Added dated-output media path fallback so top-level `qr_images` entries like `2026/.../extracted_media/...` resolve correctly from dated manifests under `outputs/`.
- Fixed scripture reader-intro slide rendering so the lector line keeps the required white 35pt styling and the reader-intro paragraphs inherit the correct template formatting.
- Fixed scripture verse-body rendering to clone template paragraph and run styling instead of rebuilding raw unstyled text.
- Changed Mededelingen poster handling so URL-only posters no longer auto-download; they now render as solid-black reminder slides instructing the operator to download the poster manually.
- Added a PowerPoint COM component-merge smoke-test to the QA script so merge-incompatible component decks are caught before delivery.

## v1.7 -- 2026-04-01

### Fixed Intro role rendering, Mededelingen posters/OVD, and scripture header rules

#### Files changed in v1.7

- `CHANGELOG.md`
- `SKILL.md`
- `02a-roles-announcements.md`
- `02b-songs.md`
- `02d-bible-verses.md`
- `03-build.md`
- `04-qa.md`
- `placeholder-registry.md`
- `script-contracts.md`
- `scripts/_builder_utils.py`
- `scripts/build_announcements_component.py`
- `scripts/normalize_bilingual_docx.py`
- `scripts/qa_scan_batch.py`

#### What changed and why in v1.7

- Fixed Intro role-slide rendering so multi-name placeholders no longer serialize as raw Python list literals.
- Fixed Intro lector rendering so multiple lectors stay on separate lines.
- Fixed Mededelingen OVD fallback so a build started from `announcements.json` auto-loads the sibling `intro.json`.
- Added default poster-slide handling for poster-like announcement attachments and flyer-only URL topics: separate black-background slide, preserved aspect ratio, maximized image.
- Saved extracted announcement and sermon media into sibling `extracted_media/` folders whenever the normalizer writes an output JSON.
- Fixed scripture header rendering so Dutch and Indonesian book names both appear when different, and identical names collapse cleanly without a dangling slash.
- Updated `schriftlezing_2talen` slide grouping to use a 70-word, whole-verse split rule per lector track.
- Fixed song title rendering so songs without real catalog metadata do not get a synthetic verses-only number line.
- Extended QA to flag raw Python list literals, missing Mededelingen OVD values, and dangling scripture separators.

## v1.6 -- 2026-04-01

### Fixed sermon paragraph pairing when bilingual headers are uneven

#### Files changed in v1.6

- `CHANGELOG.md`
- `scripts/_docx_utils.py`

#### What changed and why in v1.6

- Fixed `_pair_sermon_paragraphs()` so the sermon normalizer skips contiguous leading title or header blocks before pairing bilingual paragraphs.
- This avoids misalignment when one language splits the opening header across multiple DOCX blocks while the other language keeps it as one block.

## v1.5 -- 2026-04-01

### Added title-line styling rules and QR-aware Collecte template selection

#### Files changed in v1.5

- `CHANGELOG.md`
- `SKILL.md`
- `01-parse.md`
- `02b-songs.md`
- `03-build.md`
- `04-qa.md`
- `placeholder-registry.md`
- `template-registry.md`
- `scripts/_batch_common.py`
- `scripts/_builder_utils.py`
- `scripts/build_static_component.py`

#### What changed and why in v1.5

- Added explicit title-line formatting rules for ordinary song title
  slides so `{LIEDBOEK}`, `{NUMMER}` / `{VERZEN}`, and `{LIEDTITEL}`
  keep their required bold and italic styling instead of being flattened
  by plain token substitution.
- Added explicit styling rules for Meditatief and Zangbijdrage title
  slides so meditatief performers move to the third line in white italic
  text and Zangbijdrage titles and musician lines keep distinct bold /
  nonbold styling.
- Updated the batch runtime to render refrain markers like `**Ref:**`
  as actual bold runs rather than leaving markdown markers visible.
- Replaced the old single Collecte template assumption with QR-aware
  selection between `Collecte1QR v1.pptx` and `Collecte2QRs v1.pptx`,
  sourced from top-level `qr_count` or derived from top-level
  `qr_images`.
- Fixed the Collecte offering-song renderer so the same QR image set is
  repeated on every offering-song verse slide instead of only the first
  verse slide.
- Made manifest-scoped `components/...` and `outputs/...` paths resolve
  relative to the loaded dated manifest directory, so dated builds no
  longer need temporary repo-root duplicate component files.
- Updated merge, custom-show, and QA scripts to fall back to the nested
  `manifest["components"]` block used by existing dated manifests when
  resolving Intro and final output paths.
- Fixed `component_order_from_manifest()` to include the Intro component
  from that same nested `manifest["components"]` block, restoring Intro
  slides in manifest-driven merges.
- Updated `build_announcements_component.py` to auto-load the sibling
  `intro.json` for OVD when the input is a full dated manifest, so the
  Mededelingen title slide no longer loses the OVD name.
- Extended that same manifest-mode fallback so `build_announcements_component.py`
  loads the sibling `announcements.json` for topic content when the full
  dated manifest itself does not embed the announcement topics.

## v1.4 -- 2026-04-01

### Implemented the initial batch script runtime and smoke-tested it

#### Files changed in v1.4

- `CHANGELOG.md`
- `scripts/_batch_common.py`
- `scripts/_variant_utils.py`
- `scripts/_docx_utils.py`
- `scripts/_pptx_utils.py`
- `scripts/_builder_utils.py`
- `scripts/detect_variant.py`
- `scripts/normalize_bilingual_docx.py`
- `scripts/build_intro_component.py`
- `scripts/build_announcements_component.py`
- `scripts/build_song_component.py`
- `scripts/build_scripture_component.py`
- `scripts/build_sermon_component.py`
- `scripts/build_static_component.py`
- `scripts/combine_component_decks.py`
- `scripts/create_intro_custom_show.py`
- `scripts/qa_scan_batch.py`

#### What changed and why in v1.4

- Implemented the shared runtime helpers and all batch script contracts
  defined by the skill docs so the workflow is now executable instead
  of documentation-only.
- Added DOCX normalization helpers for bilingual sermon and
  Mededelingen inputs, including media and video URL extraction.
- Added component builders for Intro, announcements, songs,
  Schriftlezing, Prediking, and static liturgy components, then added
  final deck merge and Intro custom-show creation.
- Added QA scanning for component existence, notes coverage, unresolved
  placeholders, hidden slides, and Intro custom-show membership.
- Hardened runtime behavior after smoke tests by accepting UTF-8 BOM in
  JSON inputs, supporting both numeric `id` and legacy `r:id` custom
  show members, and rewriting saved PPTX archives so duplicate ZIP
  members are removed before the output is finalized.

## v1.3 -- 2026-04-01

### Added batch placeholder registry and corrected scripture template mapping

#### Files changed in v1.3

- `SKILL.md`
- `placeholder-registry.md`
- `template-registry.md`
- `01-parse.md`
- `02a-roles-announcements.md`
- `02b-songs.md`
- `02c-sermon.md`
- `02d-bible-verses.md`
- `03-build.md`
- `04-qa.md`
- `script-contracts.md`
- `CHANGELOG.md`

#### What changed and why in v1.3

- Added `placeholder-registry.md` to carry over the actual curly-brace
  placeholder mapping and placeholder-specific rules from the original
  skill into the batch skill.
- Documented notes placeholders retained by the batch templates for
  Mededelingen and Prediking translations.
- Corrected the `Schriftlezing1Taal v1.pptx` /
  `Schriftlezing2Talen v1.pptx` mapping to match the real batch
  templates.
- Added placeholder-specific guidance for Intro roles, KND groups,
  songs, Zangbijdrage, scripture, sermon, QR images, and QA.

## v1.2 -- 2026-04-01

### Renamed skill folder for validator compliance

#### Files changed in v1.2

- `SKILL.md`
- `CHANGELOG.md`
- `script-contracts.md`
- `template-registry.md`

#### What changed and why in v1.2

- Renamed the skill folder from `CLAUDE_BATCH/` to `batch-pptx-liturgy-generator/` so
  the folder name matches the skill name in frontmatter.
- Updated internal path references to use the new canonical folder
  name.
- Normalized document headings so the batch skill name is consistent
  across the support docs.

## v1.1 -- 2026-04-01

### Clarified two-lector Schriftlezing handling

#### Files changed in v1.1

- `01-parse.md`
- `02a-roles-announcements.md`
- `02d-bible-verses.md`
- `03-build.md`
- `template-registry.md`
- `CHANGELOG.md`

#### What changed and why in v1.1

- Added `manifest["two_lectors"]` as explicit batch manifest state
  sourced from the `Vandaag hebben een taak` docx.
- Clarified that `schriftlezing_1taal` is the two-lector service case,
  not a generic one-language fallback.
- Defined the reader-language mapping for that case: `lector1` reads in
  Indonesian and `lector2` reads in Dutch.
- Updated the scripture phase, template registry, and build guidance so
  the Schriftlezing layout is chosen from roles data consistently.

## v1.0 -- 2026-04-01

### Initial batch-pptx-liturgy-generator skill scaffold

Created a new sibling skill for generating church liturgy PPTX decks
from component templates in `pptx_templates_HD/` using a batch-first
workflow.

#### Files added in v1.0

- `SKILL.md`
- `00-questions.md`
- `01-parse.md`
- `02a-roles-announcements.md`
- `02b-songs.md`
- `02c-sermon.md`
- `02d-bible-verses.md`
- `03-build.md`
- `04-qa.md`
- `template-registry.md`
- `variant-matrix.md`
- `script-contracts.md`
- `CHANGELOG.md`

#### What was added in v1.0

- Separate batch-skill identity and trigger description.
- Batch-first workflow: build component PPTX files first, merge second.
- Explicit support for T1-T6, including Avondmaal via
  `HeiligAvondmaal v1.pptx`.
- Sermon and Mededelingen rules for selected slide language plus
  translation in notes.
- Intro generation from `Vandaag hebben een taak` plus final custom
  slide show named `Intro`.
- Initial script contracts and template registry for future pipeline
  implementation.
