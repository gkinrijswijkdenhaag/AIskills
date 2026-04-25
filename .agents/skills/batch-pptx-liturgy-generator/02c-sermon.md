# 02C -- Sermon Normalization and Component Content

Read this file when starting Phase 2C. No PPTX work in this phase.
After approval, read `02d-bible-verses.md`.

---

## Scope

Write `manifest["sermon"]` in a normalized bilingual form that can be
used to build a dedicated sermon component PPTX.

The chosen sermon language goes on the slide.
The translation goes into the slide notes.

---

## Required source-layout support

The sermon parser must support at least these source layouts:

1. Dutch paragraph followed by Indonesian translation.
2. Indonesian paragraph followed by Dutch translation.
3. Two-column table with Dutch in one column and Indonesian in the
   other.

If the parser cannot confidently normalize the sermon into bilingual
paragraph pairs, stop and ask the user.

---

## Normalized sermon model

Each sermon entry must become one of these manifest records:

```python
{
    "type": "paragraph",
    "slide_lang": "nl",
    "notes_lang": "id",
    "slide_text": "...",
    "notes_text": "...",
    "word_count_slide": 58,
}
```

Optional non-paragraph records may be stored if found and approved:

```python
{"type": "image", "file": "...", "position": "before or after"}
{"type": "video", "url": "...", "caption": "..."}
```

If images or videos are detected, record them and flag them.
Do not silently discard them.

Formatting-preserving `slide_runs` and `notes_runs` are preferred but
optional. If a dated `sermon.json` only carries plain bilingual `pairs`
or `sentence_pairs` text, the build phase may synthesize quote-aware
fallback runs from that text instead of rejecting the record.

---

## Steps

1. Extract paragraph and table blocks while preserving order.
2. Detect language per block.
3. Normalize the source into aligned Dutch/Indonesian paragraph pairs.
4. If the paragraph counts do not match, stop and ask the user.
5. Convert the normalized pairs into slide-language plus notes-language
   records based on `Q2`.
6. Apply the salutation-merging rule.
7. Apply the sentence-boundary word-count split rule.
8. Keep note chunks synchronized with slide chunks.

---

## Salutation-merging rule

Never leave a short salutation alone on a slide.

If a paragraph is only a salutation or address line, merge it with the
following paragraph before applying the word-count split rule.

---

## Word-count split rule

- target: 60 words or fewer per slide
- hard limit: over 70 words must split
- split only at sentence boundaries
- never split at commas, semicolons, or mid-sentence punctuation
- when only plain text is available, do not treat `.`, `!`, or `?`
   inside an open quote span as a sentence boundary

Always split the notes translation at the same semantic boundary as the
slide text.

Preserve DOCX run emphasis into PowerPoint for sermon body content:

- keep bold, italic, and underline from the DOCX where present
- keep the PPTX template font family and base text color
- if `Q4` requests quote styling, apply Gold Accent 4 only to the quoted
   sermon spans while keeping the preserved DOCX emphasis

---

## Quoted text styling rule

If `Q4` requests italic plus gold styling, ask that question explicitly
before rebuilding, then apply Gold Accent 4 to quoted sermon spans while
preserving any DOCX bold / italic / underline formatting.

For text-only normalization pipelines, quoted text spans in the
slide-language text may be represented with:

```text
[[QUOTE]]quoted text[[/QUOTE]]
```

In notes, mark the same span with plain markdown emphasis markers:

```text
*quoted text*
```

---

## Component output contract

The sermon component is always a separate output file, for example:

```text
components/15_prediking.pptx
```

Store it at:

```python
manifest["sermon_component"] = "components/15_prediking.pptx"
```

## Placeholder-driven rules

The sermon component uses the placeholders documented in
`placeholder-registry.md`:

- `{PREEKTITEL}` stores the Dutch sermon title or theme.
- `{JUDULKHOTBAH}` stores the Indonesian sermon title or theme.
- `{PREEK}` stores only the chosen slide language text.
- `{PREEKVERTALING}` belongs in notes and must stay synchronized with
   the `{PREEK}` slide splits.

If explicit `slide_runs` / `notes_runs` are absent, the builder must
still synthesize quote-aware fallback runs before rendering `{PREEK}`
and `{PREEKVERTALING}` so `Q4` can style quoted spans correctly.

If a video reminder slide is needed, it may reuse `{PREEK}` for the
visible URL text while leaving the notes blank or using a short reminder
that the operator must handle the video manually.

---

## Summary and approval

Print:

- one line per sermon record: `slide N | first 10 words | word count`
- flag any split paragraph or media record

Then wait for explicit approval.

---

## STOP checkpoint

- [ ] sermon normalized from supported source layouts
- [ ] slide language and notes language applied from `Q2`
- [ ] note chunks synchronized with slide chunks
- [ ] media records flagged if present
- [ ] summary shown to the user
- [ ] user explicitly approved before Phase 2D
