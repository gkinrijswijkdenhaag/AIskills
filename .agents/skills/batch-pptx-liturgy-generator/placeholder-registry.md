# Placeholder Registry -- batch-pptx-liturgy-generator

This registry maps the actual curly-brace placeholders used by the
batch templates in the `pptx_templates_HD/` template family to their
manifest sources and required build rules.

Those template files are loaded from the bundled skill assets.

Use this together with `template-registry.md`:

- `template-registry.md` answers which component template to use.
- `placeholder-registry.md` answers which placeholders inside that
  template must be filled and what rules apply.

## Global rules

- Use only the current batch placeholder names. Never reintroduce
  legacy names such as `{LECTOR}`, `{SONGTEKST}`,
  `{SONGTEKST_BIJ}`, `{SONGTEKST_BIJ_VERTALING}`,
  `{MUZIEKALE_BEGELEIDING}`, `{KND_MARANATHA}`,
  `{KND_AGAPE}`, `{KND_SHALOM}`, `{VERZ#}`, or `{AYAT#}`.
- For multiline placeholders or repeated names, preserve the template
  paragraph properties and emit one paragraph per line or person.
  This applies to `{MUZIEKALEBEGELEIDING}`, `{VOORZANGERS}`,
  `{ONTVANGSTTEAM}`, `{KOFFIEDIENST}`, `{MEDEDELINGSINHOUD}`,
  `{LIEDTEKST}`, `{LIEDTEKSTBIJ}`, `{LIEDTEKSTBIJVERTALING}`,
  `{PREEK}`, `{TEKST}`, and `{TEKS}`.
- The same one-person-per-line rule applies to `{GELUID}`,
  `{BEAMER}`, `{PREEKVERTALING}`, `{LECTOR1}`, and `{LECTOR2}` in
  Intro. Never serialize these values as Python list literals.
- When content is missing but the liturgy slot must remain, keep the
  slide, inject `⚠️ TEKST ONTBREEKT — controleer dit voor de dienst`,
  and hide the slide with `show="0"`.
- Announcement and sermon translations belong in slide notes. In the
  batch templates this means replacing the notes placeholders
  `{MEDEDELINGSTITELVERTALING}`,
  `{MEDEDELINGSINHOUDVERTALING}`,
  `{MEDEDELINGSEINDVERTALING}`, and `{PREEKVERTALING}` or replacing the
  notes text frame with equivalent content. Do not put the translation
  back onto the slide.
- Scripture verse text must be injected as full paragraph content, not
  by naive one-off token replacement. The title/reference placeholders
  may use ordinary substitution, but the verse body placeholders require
  full text-frame replacement.
- If `{BOEK}` and `{KITAB}` resolve to the same string on a scripture
  slide, leave `{KITAB}` blank instead of duplicating the book name.

## Intro component -- `Intro v1.pptx`

| Placeholder | Manifest source | Rule |
| --- | --- | --- |
| `{DATE}` | `manifest["intro"]["service_date"]` or `manifest["service"]["service_date_nl"]` | Welcome-slide date text |
| `{VOORGANGER}` | `manifest["intro"]["voorganger"]` or `manifest["service"]["voorganger"]` | Placeholder is split across runs; builder must collapse it cleanly with no stray `}` |
| `{OVD}` | `manifest["intro"]["ouderling_van_dienst"]` | Also reused in Mededelingen slide 1 |
| `{MUZIEKALEBEGELEIDING}` | `manifest["intro"]["muzikale_begeleiding"]` | One instrument or name per paragraph |
| `{VOORZANGERS}` | `manifest["intro"]["voorzangers"]` | One name per paragraph |
| `{LECTOR1}` | `manifest["intro"]["lector1"]` | Never use `{LECTOR}` |
| `{LECTOR2}` | `manifest["intro"]["lector2"]` | For single-lector services, leave blank or render a neutral filler such as `—`; do not synthesize `{LECTOR}` |
| `{KNDMARANATHA}` | `manifest["intro"]["knd_maranatha"]` | Normalize KND assignments into explicit group slots |
| `{KNDAGAPE}` | `manifest["intro"]["knd_agape"]` | Normalize KND assignments into explicit group slots |
| `{KNDSHALOM}` | `manifest["intro"]["knd_shalom"]` | Normalize KND assignments into explicit group slots |
| `{GELUID}` | `manifest["intro"]["geluid"]` | One name per paragraph if multiple people |
| `{BEAMER}` | `manifest["intro"]["beamer"]` | One name per paragraph if multiple people |
| `{PREEKVERTALING}` | `manifest["intro"]["preekvertaling"]` | One name per paragraph if multiple people |
| `{ONTVANGSTTEAM}` | `manifest["intro"]["ontvangstteam"]` | One name per paragraph |
| `{KOFFIEDIENST}` | `manifest["intro"]["koffiedienst"]` | One name per paragraph |

## KND transition component -- `Kindernevendienst v1.pptx`

| Placeholder | Source | Rule |
| --- | --- | --- |
| `{KINDERNEVENDIENST}` | Derived KND status from liturgy docx | Use `De kinderen gaan naar de kindernevendienst` when present, otherwise `Er is geen kindernevendienst` |
| `{SEKOLAHMINGGU}` | Derived KND status from liturgy docx | Use `Anak-anak pergi ke kebaktian anak` when present, otherwise `Tidak ada Sekolah Minggu` |

Both placeholders must always describe the same KND status.

## Mededelingen component -- `Mededelingen v1.pptx`

| Placeholder | Manifest source | Rule |
| --- | --- | --- |
| `{OVD}` | `manifest["intro"]["ouderling_van_dienst"]` | Repeats the Intro OVD value |
| `{MEDEDELINGSTITEL}` | `title_nl` or `title_id` from the current topic | Must use the same language as Q1 |
| `{MEDEDELINGSINHOUD}` | `body_nl` or `body_id` from the current topic | Copy verbatim, preserve bullets and line breaks |
| `{MEDEDELINGSEIND}` | Closing topic body in slide language | Use for the final closing slide only |
| `{MEDEDELINGSTITELVERTALING}` | Opposite-language topic title in notes | Replace in notes or replace the notes text frame with equivalent content |
| `{MEDEDELINGSINHOUDVERTALING}` | Opposite-language topic body in notes | Replace in notes or replace the notes text frame with equivalent content |
| `{MEDEDELINGSEINDVERTALING}` | Opposite-language closing body in notes | Replace in notes or replace the notes text frame with equivalent content |

Rules:

- Q1 chooses both the on-slide title and the on-slide body language.
- The opposite language goes into notes, not onto the slide.
- If poster signals are detected and the user gives no custom override,
  default to a separate poster slide after the corresponding topic.
- Poster slides use a solid-black background, maximize the poster on
  the slide, and preserve its aspect ratio.

## Song header and verse placeholders -- `Intochtslied v1.pptx`, `Samenzang v1.pptx`, `Slotlied v1.pptx`

| Placeholder | Manifest source | Rule |
| --- | --- | --- |
| `{LIEDBOEK}` | `song["liedboek"]` | Use display name, not abbreviation |
| `{NUMMER}` | `song["nummer"]` | Preserve number verbatim |
| `{VERZEN}` | `song["verzen"]` | Preserve verse list verbatim |
| `{LIEDTITEL}` | `song["titel"]` | Preserve punctuation |
| `{VERS#}` | `verse["verse_num"]` | Contains only the number, never `1.` or `Verse 1` |
| `{LIEDTEKST}` | `verse["lyrics_text"]` | Must not start with the verse number; max 11 lines per slide |

Rules:

- Render the title slide as three lines: `{LIEDBOEK}` bold on line 1,
  `{NUMMER}` / `{VERZEN}` bold on line 2, and `{LIEDTITEL}` italic,
  nonbold on its own title line.
- If `liedboek` or `nummer` is missing, do not render a synthetic
  numbers-only header line from `verzen`.
- Refrain markers like `**Ref:**` stay bold-ready in the manifest and
  must render as bold in the component.
- If one verse exceeds 11 lines, split it into multiple slides while
  preserving order.

## Zangbijdrage placeholders -- `Zangbijdrage1Taal v1.pptx`, `Zangbijdrage2Talen v1.pptx`

| Placeholder | Manifest source | Rule |
| --- | --- | --- |
| `{LIEDTITEL}` | `song["titel"]` | Preserve title verbatim |
| `{DIENARENZANGBIJDRAGE}` | Zangbijdrage singer or group name | Separate from `{DIENARENMEDITATIEF}` |
| `{VERS#}` | `verse["verse_num"]` | Contains only the number |
| `{LIEDTEKSTBIJ}` | Original lyrics line(s) | For one-language variant, holds all visible lyrics |
| `{LIEDTEKSTBIJVERTALING}` | Translation line(s) | Only used in `Zangbijdrage2Talen v1.pptx` |

Rules:

- The title slide must render `{LIEDTITEL}` bold and nonitalic, while
  `{DIENARENZANGBIJDRAGE}` remains italic and nonbold.
- If Q3 = English only, use `Zangbijdrage1Taal v1.pptx` and fill only
  `{LIEDTEKSTBIJ}`.
- If Q3 = translation present, use `Zangbijdrage2Talen v1.pptx` and
  interleave original and translation lines in order.
- When the visible translation line is Dutch, render
  `{LIEDTEKSTBIJVERTALING}` in italic plus Gold Accent 4.
- If lyrics are missing, keep the slide, fill `{LIEDTEKSTBIJ}` with the
  warning text, and hide the slide.

## Scripture placeholders -- generic scripture sections

These placeholders appear in `Aanvangstekst v1.pptx`,
`Genadeverkondiging v1.pptx`, `GodsWoordVoorLevensvernieuwing v1.pptx`,
`Collecte v1.pptx`, and the Schriftlezing templates.

| Placeholder | Manifest source | Rule |
| --- | --- | --- |
| `{BOEK}` | `reading_ref_nl` split into book/chapter/verses | Full Dutch reference header |
| `{KITAB}` | `reading_ref_id` split into book/chapter/verses | Blank if identical to `{BOEK}` |
| `{HOOFDSTUK}` | Chapter from the section-level reference | Same on every slide in the section |
| `{VERZEN}` | Verse range from the section-level reference | Same on every slide in the section |
| `{VERSBIB#}` | Dutch verse number(s) | Render as superscript/gold-style verse number |
| `{TEKST}` | Dutch verse text | Inject as full paragraph content |
| `{AYATALK#}` | Indonesian verse number(s) | Render as superscript/gold-style verse number |
| `{TEKS}` | Indonesian verse text | Inject as full paragraph content |

Rules:

- Always fill the title bar from section-level `reading_ref_nl` and
  `reading_ref_id`, never from a per-slide verse subset.
- Never use TB for New Testament Indonesian text.
- Keep verse text verbatim; do not add fake line breaks inside prose.
- Show both Dutch and Indonesian book names unless they are identical.
  If they are identical, collapse the display to one book name with no
  dangling `/` separator.

## Schriftlezing placeholder layouts

### `Schriftlezing1Taal v1.pptx` -- single lector, bilingual scripture text on the slide

| Placeholder | Source | Rule |
| --- | --- | --- |
| `{LECTOR1}` | Sole lector name | Keep any confirmed `Zr.` / `Br.` prefix and spoken-language label |
| `{TAAL}` | Sole lector spoken language in Dutch | Example: `Nederlands` or `Indonesisch` |
| `{BAHASA}` | Sole lector spoken language in Indonesian | Example: `Belanda` or `Indonesia` |
| `{VERSBIB#}`, `{TEKST}` | Dutch verses | Stay on the same slide as Indonesian text |
| `{AYATALK#}`, `{TEKS}` | Indonesian verses | Stay on the same slide as Dutch text |

### `Schriftlezing2Talen v1.pptx` -- two lectors, separate Indonesian and Dutch tracks

| Placeholder | Source | Rule |
| --- | --- | --- |
| `{LECTOR1}` | Indonesian lector | Reader intro slide for the Indonesian track |
| `{AYATALK#}`, `{TEKS}` | Indonesian verses | Filled only on the Indonesian text slide(s) |
| `{LECTOR2}` | Dutch lector | Reader intro slide for the Dutch track |
| `{VERSBIB#}`, `{TEKST}` | Dutch verses | Filled only on the Dutch text slide(s) |

Rule: do not choose the Schriftlezing layout from the template name
alone. Choose it from `manifest["two_lectors"]`.

For `Schriftlezing2Talen v1.pptx`, use a 70-word limit per lector track
and keep every verse whole on one slide.

## KJ473 response component -- `KJ473 v1.pptx`

| Placeholder | Source | Rule |
| --- | --- | --- |
| `{KJ473NL}` | Dutch response word or phrase | Default to `Halleluja`; supported named alternatives are `Hosianna` and `Maranatha` |
| `{KJ473ID}` | Indonesian response word or phrase | Default to `Haleluya`; supported named alternatives are `Hosiana` and `Maranatha` |

Rules:

- Treat KJ473 as a bilingual paired response component.
- The default response pair is `Halleluja` / `Haleluya`.
- The other supported named response pairs are `Hosianna` / `Hosiana`
  and `Maranatha` / `Maranatha`.
- If the builder is given one of those named response presets, fill both
  placeholders from the matching Dutch/Indonesian pair.

## Sermon component -- `Prediking v1.pptx`

| Placeholder | Source | Rule |
| --- | --- | --- |
| `{PREEKTITEL}` | Sermon title or theme in Dutch | Keep verbatim |
| `{JUDULKHOTBAH}` | Sermon title or theme in Indonesian | Keep verbatim |
| `{PREEK}` | Slide-language sermon body | Apply salutation merge, aligned paragraph splits, DOCX emphasis preservation, and quote styling as needed |
| `{PREEKVERTALING}` | Notes-language sermon body | Lives in notes, synchronized to the same split boundaries as `{PREEK}` and should preserve DOCX emphasis in the notes text as well |

Rules:

- Q2 chooses the slide language for `{PREEK}`.
- The opposite language goes into notes via `{PREEKVERTALING}` or an
  equivalent notes-text replacement.
- If a dated sermon manifest omits explicit `slide_runs` /
  `notes_runs` and only provides plain bilingual `pairs` or
  `sentence_pairs`, synthesize quote-aware fallback runs before
  splitting and rendering `{PREEK}` and `{PREEKVERTALING}`.
- Preserve DOCX bold / italic / underline when rendering sermon body text,
  but keep the template font family and default text color unless `Q4`
  explicitly requests Gold Accent 4 for quoted spans.
- When fallback chunking uses plain text only, do not treat `.`, `!`,
  or `?` inside an open quote span as a sentence boundary.
- Video reminder slides may reuse `{PREEK}` for the visible URL text.

## Meditatief moment component -- `MeditatiefMoment v1.pptx`

| Placeholder | Source | Rule |
| --- | --- | --- |
| `{DIENARENMEDITATIEF}` | Performer name from the liturgy docx | Only use the meditatief performer here, never the Zangbijdrage singer |

Rule: when a performer is present, render it on the third line below
`Saat Teduh` in white italic text.

## Collecte component -- `Collecte1QR v1.pptx`, `Collecte2QRs v1.pptx`

| Placeholder | Source | Rule |
| --- | --- | --- |
| `{COLLECTE}` | `manifest["qr_count"]` or explicit liturgy value | Use `1x`, `2x`, or the confirmed collection count |
| `{LIEDBOEK}`, `{NUMMER}`, `{VERZEN}`, `{LIEDTITEL}`, `{VERS#}`, `{LIEDTEKST}` | Optional offering-song record | Same rules as the ordinary song templates |
| `{QR}` | Single QR image | Image placeholder, never text |
| `{QR1}` | First QR image | Image placeholder, never text |
| `{QR2}` | Second QR image | Image placeholder, never text |

Rules:

- Choose `Collecte1QR v1.pptx` when the top-level `qr_count` is 1.
- Choose `Collecte2QRs v1.pptx` when the top-level `qr_count` is 2.
- If `qr_count` is absent, derive it from the top-level `qr_images`
  list before selecting the template.
- If one QR is present, fill the single-QR layout only.
- If two QRs are present, fill both `{QR1}` and `{QR2}` and do not
  stack them into one image placeholder.
- If the offering song spans more than one verse slide, repeat the same
  QR image set on every offering-song verse slide, not just the first
  one.
- If QR images are present but the offering-song lyrics are missing,
  keep the QR-bearing verse slide visible and blank the lyric body
  instead of showing the warning text on the projected slide.
- The optional offering-song title slide follows the same line-formatting
  rules as the ordinary song templates.

## Templates without dynamic curly-brace placeholders

These templates are still part of the batch workflow but do not expose
dynamic curly-brace placeholders in their visible slide content:

- `ApostolischeGeloofbelijdenis v1.pptx`
- `GebedomverlichtingmetdeHeiligeGeest v1.pptx`
- `GebedvanToenadering v1.pptx`
- `HeenzendingStilGebed v1.pptx`
- `HeiligAvondmaal v1.pptx`
- `StilGebed v1.pptx`
- `Voorbeden v1.pptx`
- `VotumEnGroet v1.pptx`

They still inherit the global rules for hidden slides, notes
preservation, and final merge ordering.
