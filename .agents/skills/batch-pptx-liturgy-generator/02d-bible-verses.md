# 02D -- Bible Verses and Scripture Sections

Read this file when starting Phase 2D. No PPTX work in this phase.
After approval, read `03-build.md`.

---

## Scope

Write `manifest["scripture"]` with fetched verse texts and split logic
for every scripture-based liturgy item:

- Aanvangstekst
- Genadeverkondiging
- Gods Woord voor levensvernieuwing
- Schriftlezing
- Dankofferande vers when present

Each scripture section later becomes a separate component PPTX.

---

## Bible version rules

- Dutch: NBV21
- Indonesian OT: TB
- Indonesian NT: TB2 / PBTB2

Never use TB for New Testament passages.

Scripture text must be copied verbatim from the authoritative sources.

---

## Section model

```python
{
    "type": "schriftlezing",
    "template_key": "schriftlezing_1taal or schriftlezing_2talen",
    "component_output": "components/14_schriftlezing.pptx",
    "reading_ref_nl": "Johannes 17:1-13",
    "reading_ref_id": "Yohanes 17:1-13",
    "slides": [
        {
            "verses_nl": [{"num": "1", "text": "..."}],
            "verses_id": [{"num": "1", "text": "..."}],
        }
    ],
}
```

---

## Layout choice rule

Use the roles data from `Vandaag hebben een taak` to choose the
Schriftlezing layout. Do not infer it from the template name alone.

If `manifest["two_lectors"] = true`, use:

- `template_key = "schriftlezing_2talen"`

This is the two-reader service case:

- `lector1` reads in Indonesian
- `lector2` reads in Dutch
- scripture slides are separate Indonesian and Dutch reader/text tracks

If `manifest["two_lectors"] = false`, use:

- `template_key = "schriftlezing_1taal"`

This is the one-reader case where `{LECTOR1}` is the sole lector and
both languages appear on the same scripture text slide.

If the roles docx is missing or the lector split is unclear, stop and
ask the user.

---

## Word-count rule

Use the displayed slide language as the controlling count.

- generic scripture sections: 40 words or fewer per slide
- over 40 words with multiple verses: move trailing verse(s) to the
  next slide
- over 40 words with one long verse in generic scripture sections:
  split at a natural sentence boundary

For `schriftlezing_2talen`, apply the rule separately to lector 1's
Indonesian slides and lector 2's Dutch slides using a 70-word limit per
track. Move whole trailing verses to the next slide and never split a
verse in the middle. The two lector tracks may need different numbers
of slides.

For `schriftlezing_1taal`, preserve verse grouping across both
languages because both languages appear on the same slide.

---

## Formatting rules

- store each prose verse as one continuous string
- do not insert fake line breaks inside prose verses
- preserve intentional poetic line breaks only when the source has them
- keep `reading_ref_nl` and `reading_ref_id` stable across every slide
  in a multi-slide section

The actual placeholder mapping is defined in
`placeholder-registry.md`, including:

- `{LECTOR1}` / `{LECTOR2}` for reader slides
- `{TAAL}` / `{BAHASA}` for the sole lector spoken language in
  `Schriftlezing1Taal v1.pptx`
- `{BOEK}`, `{KITAB}`, `{HOOFDSTUK}`, `{VERZEN}` for the section-level
  reference header on every slide
- `{VERSBIB#}` / `{TEKST}` and `{AYATALK#}` / `{TEKS}` for the verse body

If `{BOEK}` and `{KITAB}` resolve to the same string, blank `{KITAB}`
and collapse the displayed header to a single book name with no dangling
separator.

---

## KJ473 rule

If the Schriftlezing response is required, store a follow-up component
reference to the `kj473` template so the build phase can append it after
the scripture-reading component when needed.

For the KJ473 response component, fill the bilingual placeholders as a
paired response:

- default: `Halleluja` in `{KJ473NL}` and `Haleluya` in `{KJ473ID}`
- alternate pair: `Hosianna` in `{KJ473NL}` and `Hosiana` in `{KJ473ID}`
- alternate pair: `Maranatha` in `{KJ473NL}` and `Maranatha` in `{KJ473ID}`

Manifest convention:

- prefer `kj473_response: "halleluja"`, `"hosianna"`, or
  `"maranatha"` on the scripture entry
- optional overrides may be stored as `kj473_nl` and `kj473_id`
- legacy manifest keys `response_text_key`, `response_text_nl`, and
  `response_text_id` are still accepted by the builder for compatibility

---

## Summary and approval

Print:

- one line per scripture section: `type | reading_ref_nl | slides N`
- flag any section that required a split

Then wait for explicit approval.

---

## STOP checkpoint

- [ ] all scripture sections stored
- [ ] Bible versions verified
- [ ] template layout choice stored per section
- [ ] summary shown to the user
- [ ] user explicitly approved before build
