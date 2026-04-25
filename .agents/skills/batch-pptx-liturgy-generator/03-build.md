# 03 -- Batch Build and Final Merge

Read this file only after all manifest phases are approved.

This phase is batch-first:

1. build component PPTX files
2. review or checkpoint them
3. merge them into the final PPTX
4. create the `Intro` custom slide show

---

## Pre-build verification

Before building anything, verify:

- [ ] Phase 1 approved
- [ ] Phase 2A approved
- [ ] Phase 2B approved
- [ ] Phase 2C approved
- [ ] Phase 2D approved
- [ ] Every liturgy item has a `component_output`
- [ ] Variant is inside `T1-T6`
- [ ] Intro output path is present
- [ ] Final output path is present

---

## Mandatory batch script contracts

Use the contracts in `script-contracts.md`.
Use `placeholder-registry.md` as the canonical placeholder map.

If a required batch script is not implemented yet, stop and tell the
user the batch pipeline is incomplete.

Do not fall back to the monolithic `CLAUDE/` script names.

---

## Output folders

Use these logical output areas:

```text
components/
outputs/
```

Suggested outputs:

```text
components/00_intro.pptx
components/01_mededelingen.pptx
components/02_intochtslied.pptx
...
outputs/LITURGIE_YYYYMMDD_BATCH.pptx
```

---

## Placeholder and notes rules

- Preserve template paragraph properties when replacing multiline
  placeholders such as `{MEDEDELINGSINHOUD}`, `{LIEDTEKST}`,
  `{LIEDTEKSTBIJ}`, `{LIEDTEKSTBIJVERTALING}`, `{PREEK}`,
  `{TEKST}`, and `{TEKS}`.
- `{VOORGANGER}` in `Intro v1.pptx` is split across runs. The builder
  must collapse it cleanly with no stray `}` left on the slide.
- For multi-name role placeholders such as `{VOORZANGERS}`,
  `{MUZIEKALEBEGELEIDING}`, `{ONTVANGSTTEAM}`, and `{KOFFIEDIENST}`,
  use one paragraph per person.
- The same one-person-per-line rule applies to `{GELUID}`,
  `{BEAMER}`, `{PREEKVERTALING}`, `{LECTOR1}`, and `{LECTOR2}` in
  Intro. Never let these render as raw Python list literals.
- When an Intro role section spans multiple value lines, keep every
  rendered value line on the template's role-name style and do not let
  later labels shift onto the wrong paragraph formatting.
- For Mededelingen, Q1 chooses `{MEDEDELINGSTITEL}` and
  `{MEDEDELINGSINHOUD}`. The opposite language goes into the notes
  placeholders `{MEDEDELINGSTITELVERTALING}`,
  `{MEDEDELINGSINHOUDVERTALING}`, and `{MEDEDELINGSEINDVERTALING}` or
  the equivalent notes text frame.
- If the Mededelingen build starts from `announcements.json`, auto-load
  the sibling `intro.json` so `{OVD}` is still filled.
- Poster slides default to a separate slide immediately after the
  relevant topic. That slide must use a solid-black background.
- If a confirmed local poster file exists, maximize the poster while
  preserving aspect ratio.
- If there is only a poster URL and no confirmed local poster file, use
  a solid-black reminder slide that tells the operator to download the
  poster manually instead of auto-downloading or reusing another poster.
- For Prediking, Q2 chooses `{PREEK}`. The opposite language goes into
  `{PREEKVERTALING}` or the equivalent notes text frame.
- If a dated `sermon.json` only provides plain bilingual `pairs` /
  `sentence_pairs` text without explicit `*_runs`, synthesize
  quote-aware fallback runs before chunking `{PREEK}` and
  `{PREEKVERTALING}` so `Q4` still styles quoted spans correctly.
- Keep `{PREEKTITEL}` and `{JUDULKHOTBAH}` populated on the Prediking
  title slide. If a dated `sermon.json` is missing title metadata,
  recover it from the sibling `manifest.json` before building.
- `{QR}`, `{QR1}`, and `{QR2}` are image placeholders, never text.
- Replace Collecte QR placeholders with actual images even when those
  placeholder shapes live inside grouped shapes. Do not leave empty
  white QR boxes visible on the slide.
- Ordinary song title slides must keep their line formatting:
  `{LIEDBOEK}` bold on line 1, `{NUMMER}` / `{VERZEN}` bold on line 2,
  and `{LIEDTITEL}` italic nonbold on its own title line.
- If a song lacks real catalog metadata, omit the header-number line
  entirely instead of showing a verses-only line.
- `MeditatiefMoment v1.pptx`: when `{DIENARENMEDITATIEF}` is present,
  place it on the third line below `Saat Teduh` in white italic text.
- `Zangbijdrage1Taal v1.pptx` / `Zangbijdrage2Talen v1.pptx`:
  `{LIEDTITEL}` is bold, nonitalic; `{DIENARENZANGBIJDRAGE}` is
  italic, nonbold.
- Any slide filled with warning text must stay in the deck and be hidden
  with `show="0"`.
- Exception: if a Collecte offering-song verse slide must remain visible
  to carry QR images, blank the lyric area instead of projecting the
  warning text.
- Scripture reference placeholders may use normal substitution, but the
  verse-body placeholders require full paragraph/text-frame injection.
- Scripture header rendering must show both Dutch and Indonesian book
  names unless they are identical; identical names collapse to one book
  name with no dangling slash.
- Scripture reference headers `{BOEK} / {KITAB} {HOOFDSTUK} : {VERZEN}`
  must render in white, bold, 40pt text on bible-reading title slides.
- Bible verse-slide headers keep the template's original styling.

---

## Build order

### 1. Generate the Intro component

Build `components/00_intro.pptx` from `Intro v1.pptx` using the parsed
`manifest["intro"]` data from the roles document.

### 2. Generate the Mededelingen component

Build the Mededelingen deck in the selected slide language.
Write the translation into slide notes.

### 3. Generate song-based components

Generate separate component PPTX files for:

- Intochtslied
- every Samenzang instance
- every Zangbijdrage instance
- Slotlied

### 4. Generate scripture-based components

Generate a separate PPTX file for each scripture section and any needed
`KJ473` response component.

When a `KJ473` response component is required, fill the renamed
placeholders `{KJ473NL}` and `{KJ473ID}` as a bilingual pair. The
default pair is `Halleluja` / `Haleluya`; the other supported pairs are
`Hosianna` / `Hosiana` and `Maranatha` / `Maranatha`.

For `schriftlezing`, the build must honor `manifest["two_lectors"]`:

- `true` -> build `schriftlezing_2talen` as two separate reader tracks: lector 1 Indonesian, then lector 2 Dutch
- `false` -> build `schriftlezing_1taal` with `{LECTOR1}` plus both languages on each scripture slide

For `schriftlezing_2talen`, use a 70-word limit per language track and
move whole trailing verses to the next slide rather than splitting a
verse in the middle.

### 5. Generate the sermon component

Build a separate sermon PPTX from the normalized sermon manifest.
The chosen language goes on the slides. The translation goes in notes.

### 6. Generate generic liturgy components

Generate the remaining item components from their mapped templates:

- Stil Gebed
- Votum en Groet
- Gebed van Toenadering
- Gebed om Verlichting
- Meditatief Moment
- Apostolische Geloofsbelijdenis
- Voorbeden
- Collecte block
- Avondmaal block
- Heenzending/Stil Gebed closing block

For the Collecte block, choose the component template from the top-level
QR data:

- `qr_count == 1` -> `Collecte1QR v1.pptx`
- `qr_count == 2` -> `Collecte2QRs v1.pptx`
- if `qr_count` is absent, derive the choice from `len(qr_images)`
- if the offering song uses more than one verse slide, copy the same QR
  image set onto every offering-song verse slide
- if offering-song lyrics are missing but QR images are present, keep
  the QR-bearing verse slide visible and leave the lyric body blank

### 7. Checkpoint component outputs

Before merging, verify that every expected `component_output` exists.
If `Q5 = components_only`, stop here and present the component files to
the user.

### 8. Merge the final deck

Merge the component decks in this order:

1. Intro component first
2. all liturgy items in `manifest["items"]` sequence order

The merge must preserve:

- slide notes
- slide order
- component provenance
- hidden-slide status

Implementation rule:

- do not merge component decks by rebuilding slides through `python-pptx`
- on Windows, use PowerPoint-native slide import so each component deck keeps its original slide/package fidelity during the merge

### 9. Create the custom slide show

After merge, create a custom slide show named `Intro` containing
exactly the slides that originated from `components/00_intro.pptx`.

This membership must come from component provenance, not a guessed
position range.

### 10. Run QA

Run the batch QA contract after the merge and before delivery.
On Windows, QA must include a PowerPoint COM component-merge smoke-test.

---

## Final deliverables

Required:

- all generated component PPTX files
- final merged PPTX

Optional but recommended:

- a manifest snapshot used for the build
- a component-order report
- a QA report

---

## STOP checkpoint

- [ ] every expected component PPTX generated first
- [ ] final merge performed only after component generation
- [ ] final PPTX created
- [ ] custom slide show `Intro` created
- [ ] QA run completed
