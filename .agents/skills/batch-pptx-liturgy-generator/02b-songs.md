# 02B -- Songs and Zangbijdrage (Manifest Fill)

Read this file when starting Phase 2B. No PPTX work in this phase.
After approval, read `02c-sermon.md`.

---

## Scope

Write `manifest["songs"]` from the liturgy docx inline lyrics.

This phase prepares later component outputs for:

- Intochtslied
- Samenzang
- Slotlied
- Zangbijdrage
- Dankofferande lied inside the Collecte component when needed

---

## Song object model

For every song item, store:

```python
{
    "item_id": "item_02_intochtslied",
    "type": "intochtslied / samenzang / slotlied / zangbijdrage / dankofferande_lied",
    "template_key": "intochtslied / samenzang / slotlied / zangbijdrage_1taal / zangbijdrage_2talen",
    "liedboek": "Kidung Jemaat",
    "nummer": "243",
    "verzen": "1,2,3",
    "titel": "Haleluya! Terpujilah",
    "component_output": "components/11_samenzang_03.pptx",
    "verses": [
        {"verse_num": "1", "lyrics_text": "..."},
    ],
}
```

---

## Core rules

1. Expand abbreviated songbook names to their display names.
2. Strip the leading verse number from the lyrics body.
3. Keep only verses that actually have lyrics in the source docx.
4. Preserve lyrics verbatim, including line breaks.
5. Keep refrain labels bold-ready in the manifest using `**Ref:**` style
   markers.
6. If a verse exceeds 11 lines, split it into multiple component slides.

These rules map directly to the song placeholders in
`placeholder-registry.md`:

- `{VERS#}` contains only the verse number.
- `{LIEDTEKST}` must not start with the verse number.
- `{LIEDTEKST}` may contain at most 11 visible lines per slide.
- `**Ref:**` markers must survive into the build so the refrain label can
    render bold.

---

## Zangbijdrage rule

Based on `Q3`:

- English only -> `template_key = "zangbijdrage_1taal"`
- Non-English with translation -> `template_key = "zangbijdrage_2talen"`
- Missing lyrics -> keep the component slot, insert a warning payload,
  and flag it for QA

The lyrics component still remains a separate PPTX file and must be
merged in order later.

Placeholder-specific rules:

- `Zangbijdrage1Taal v1.pptx` fills `{LIEDTEKSTBIJ}` only.
- `Zangbijdrage2Talen v1.pptx` fills `{LIEDTEKSTBIJ}` and
    `{LIEDTEKSTBIJVERTALING}` in alternating original/translation order.
- When the visible translation line is Dutch, render that
  `{LIEDTEKSTBIJVERTALING}` text in italic plus Gold Accent 4 on the
  slide.
- Missing lyrics keep the component, inject the warning text into
    `{LIEDTEKSTBIJ}`, and hide the slide.
- `{DIENARENZANGBIJDRAGE}` is the singer or group for the Zangbijdrage
    title slide and is never interchangeable with `{DIENARENMEDITATIEF}`.

---

## Dankofferande lied rule

If the offering block includes a song, store it as a song record but
mark it as belonging to the Collecte component.

```python
"parent_component": "collecte"
```

The later build phase may render that song inside the Collecte output
instead of creating a standalone song component.

If QR codes are present in the offering block, `{QR}`, `{QR1}`, and
`{QR2}` are image placeholders, not text placeholders. Store the QR
image paths at top-level `manifest["qr_images"]`, store the count at
top-level `manifest["qr_count"]`, and let the build phase inject them
as images.

If the offering-song lyrics are still missing but QR codes are present,
keep the QR-bearing verse slide visible and leave the lyric area blank
instead of projecting the warning text over the QR slide.

Build-phase title styling for these records is fixed:

- ordinary song title slides render `{LIEDBOEK}` on line 1 in bold,
    `{NUMMER}` / `{VERZEN}` on line 2 in bold, and `{LIEDTITEL}` on its
    own italic nonbold title line.
- if a song does not have real catalog metadata, do not invent a
    numbers-only header line from `verzen` alone
- the Zangbijdrage title slide renders `{LIEDTITEL}` bold nonitalic and
    `{DIENARENZANGBIJDRAGE}` italic nonbold.

---

## Summary and approval

Print:

- one line per song item: `[type] liedboek nummer:verzen -- titel`
- one line per verse: `verse N | first 8 words`

Then wait for explicit approval.

---

## STOP checkpoint

- [ ] `manifest["songs"]` filled
- [ ] every song has a `component_output` or `parent_component`
- [ ] Zangbijdrage template choice stored from `Q3`
- [ ] summary shown to the user
- [ ] user explicitly approved before Phase 2C
