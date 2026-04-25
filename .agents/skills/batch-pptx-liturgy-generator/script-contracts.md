# Script Contracts -- batch-pptx-liturgy-generator

These are the supported batch pipeline contracts. They define what the
documented entrypoint scripts in `scripts/` are expected to provide.

All contract scripts must honor `placeholder-registry.md` for both
visible-slide placeholders and notes placeholders.

If a contract script is missing, the skill must stop and tell the user
the batch pipeline is not yet runnable.

## Helper modules and debug utilities

The files below are part of the script package but are not standalone
workflow entrypoints:

- `_batch_common.py` -- shared repository/template discovery, JSON I/O,
  manifest path handling, and common helpers.
- `_variant_utils.py` -- sequence normalization, variant detection, and
  manifest planning helpers used by `detect_variant.py`.
- `_docx_utils.py` -- DOCX parsing, bilingual normalization, media
  extraction, and language/layout heuristics used by the parser tools.
- `_builder_utils.py` -- shared component-building logic used by the
  `build_*` scripts.
- `_pptx_utils.py` -- low-level PPTX editing, merge, custom-show, and
  PowerPoint COM smoke-test helpers.
- `_debug_blocks.py` -- temporary debug utility to inspect DOCX block
  structure during parser troubleshooting.
- `_dump_roles.py` -- one-shot debug utility to print paragraph/table
  blocks from a roles DOCX.

Only the numbered sections below are contract entrypoints for the batch
workflow.

## 1. detect_variant.py

Purpose:

- read the normalized liturgy sequence
- detect whether the service matches `T1-T6`
- output the ordered item list for the manifest

Input:

- liturgy docx or normalized liturgy text

Output:

- `variant`
- ordered `items[]`

## 2. normalize_bilingual_docx.py

Purpose:

- normalize bilingual docx content for sermon or announcements

Required source-layout support:

- language A followed by language B
- language B followed by language A
- two-column bilingual tables

Input:

- docx path
- content kind: `sermon` or `announcements`

Output:

- normalized bilingual paragraph or topic pairs
- extracted embedded media saved to a sibling `extracted_media/` folder
  when an output JSON path is provided

## 3. build_intro_component.py

Purpose:

- generate `components/00_intro.pptx` from `Intro v1.pptx`

Input:

- manifest intro section
- template path

Output:

- intro component PPTX
- intro slide provenance metadata

Requirements:

- Intro role lists render one person per line
- multiple Intro lectors stay on separate lines
- raw Python list literals never appear on the slide

## 4. build_announcements_component.py

Purpose:

- generate the Mededelingen component in the selected slide language
- write the opposite language into slide notes

Input:

- normalized announcements
- `Q1`
- template path

Output:

- Mededelingen component PPTX

Requirements:

- auto-load sibling `intro.json` for `{OVD}` when the build starts from
  `announcements.json`
- support separate poster slides after the relevant topic when poster
  signals or mappings are present
- poster slides use a solid-black background and preserve aspect ratio
  while maximizing the poster on the slide

## 5. build_song_component.py

Purpose:

- generate component PPTX files for Intochtslied, Samenzang,
  Slotlied, and Zangbijdrage

Input:

- song manifest entry
- mapped template key

Output:

- one component PPTX per song item

Requirements:

- do not render a verses-only header line when song catalog metadata is
  missing

## 6. build_scripture_component.py

Purpose:

- generate component PPTX files for scripture-based items

Input:

- scripture manifest entry
- template key

Output:

- scripture component PPTX

Requirements:

- scripture headers show both Dutch and Indonesian book names unless
  they are identical
- identical book names collapse to one displayed name with no dangling
  separator
- `schriftlezing_2talen` uses a 70-word, whole-verse split rule per
  lector track
- when a follow-up `KJ473` response component is requested, fill
  `{KJ473NL}` / `{KJ473ID}` as a bilingual pair with the default
  `Halleluja` / `Haleluya` values unless another supported response pair
  is explicitly selected

## 7. build_sermon_component.py

Purpose:

- generate the sermon component with one chosen language on slides and
  the translation in notes

Input:

- normalized sermon manifest
- `Q2`
- `Q4`
- template path

Output:

- sermon component PPTX

Requirements:

- accept normalized sermon manifests that provide plain bilingual
  `pairs` / `sentence_pairs` without explicit `*_runs`
- synthesize quote-aware fallback runs so `Q4` quote styling still
  works on manually curated sermons
- do not split fallback plain-text sermon chunks at `.`, `!`, or `?`
  that still belong to an open quote span

## 8. build_static_component.py

Purpose:

- generate fixed or near-fixed components such as Stil Gebed,
  Gebed van Toenadering, Voorbeden, Creed, Collecte block, Avondmaal,
  and the closing block

Input:

- manifest item
- template key

Output:

- component PPTX

Requirements:

- if a Collecte offering song spans multiple verse slides, repeat the
  same QR image set on every verse slide
- if offering-song lyrics are missing but QR images are present, keep
  the QR-bearing verse slide visible and blank the lyric body instead
  of projecting the warning text

## 9. combine_component_decks.py

Purpose:

- merge Intro plus the ordered component PPTX files into one final deck

Requirements:

- preserve slide notes
- preserve hidden-slide state
- preserve component provenance
- preserve exact merge order
- do not rebuild the final deck by cloning slides through `python-pptx`; use a fidelity-preserving merge path

Input:

- ordered component file list
- final output path

Output:

- merged final PPTX
- slide provenance map

## 10. create_intro_custom_show.py

Purpose:

- create a custom slide show named `Intro` in the final merged PPTX

Requirements:

- include every Intro slide
- include only Intro slides
- preserve Intro order

Input:

- final PPTX
- intro slide provenance map

Output:

- final PPTX updated with `Intro` custom show

## 11. qa_scan_batch.py

Purpose:

- validate both component outputs and the final merged deck

Checks:

- expected component files exist
- notes preserved where required
- no missing or duplicated component merges
- PowerPoint COM component-merge smoke-test passes on Windows
- `Intro` custom slide show exists and is correct
- no raw Python list literals on visible slides
- no blank Mededelingen OVD slide when Intro data exists
- no dangling scripture `/` separators in collapsed same-name headers

Input:

- manifest
- component folder
- final PPTX path

Output:

- QA report
