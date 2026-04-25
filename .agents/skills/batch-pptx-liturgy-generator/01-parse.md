# 01 -- Phase 1: Parse, Detect, and Plan

Read this file when starting Phase 1. After completing all steps,
save the manifest draft and read `02a-roles-announcements.md`.

---

## Scope

Phase 1 does not build any PPTX files yet.

It produces a normalized manifest with:

- service metadata
- roles metadata
- ordered liturgy items
- detected variant (`T1-T6`)
- component output names
- source-docx routing for later phases

---

## Batch parser rule

Use the batch parser contracts defined in `script-contracts.md`.

If those parser scripts are not implemented yet, stop and tell the user
the batch pipeline is incomplete. Do not fake a production pipeline by
copying the old `CLAUDE/` script names.

---

## Expected inputs

The batch skill may use any subset of these source files, depending on
the service and on what the user provided:

- liturgy docx
- sermon docx
- Mededelingen docx
- `Vandaag hebben een taak` roles docx

The liturgy docx is authoritative for the service order.

---

## Step 1 -- Parse service metadata and roles source

From the liturgy and roles documents, extract:

```python
service = {
    "service_date": "YYYY-MM-DD",
    "service_date_nl": "DD maand YYYY",
    "voorganger": "...",
    "ouderling": "...",
    "variant": "T1",
}

roles = {
    "ouderling_van_dienst": "...",
    "voorzangers": ["..."],
    "muzikale_begeleiding": ["..."],
    "lector1": "...",
    "lector2": "... or null",
    "beamer": ["..."],
    "geluid": ["..."],
    "streaming": ["..."],
    "preekvertaling": ["..."],
    "ontvangstteam": ["..."],
    "koffiedienst": ["..."],
    "knd": ["..."],
}
```

The `Vandaag hebben een taak` docx is authoritative for the
Schriftlezing reader layout.

If it lists two lectors, set:

```python
manifest["two_lectors"] = True
roles["lector1"] = "... (in het Indonesisch)"
roles["lector2"] = "... (in het Nederlands)"
```

If it lists only one lector, set:

```python
manifest["two_lectors"] = False
roles["lector2"] = None
```

When two lectors are present, `lector1` is the Indonesian reader and
`lector2` is the Dutch reader. This flag later controls the scripture
template choice:

- `two_lectors = true` -> `schriftlezing_2talen`
- `two_lectors = false` -> `schriftlezing_1taal`

Store multiple names as arrays in the manifest, not comma-joined text.

---

## Step 2 -- Detect the liturgy variant

Compare the ordered liturgy items against `variant-matrix.md`.

Supported variants in v1:

- `T1`
- `T2`
- `T3`
- `T4`
- `T5`
- `T6`

If the service does not match `T1-T6`, stop and ask the user.

---

## Step 3 -- Normalize ordered liturgy items

Create `manifest["items"]` as an ordered list.

Each item must contain at least:

```python
{
    "sequence_no": 1,
    "id": "mededelingen",
    "type": "mededelingen",
    "template_key": "mededelingen",
    "source_doc": "mededelingen.docx",
    "component_output": "components/01_mededelingen.pptx",
    "slide_lang": "id",
    "notes_lang": "nl",
    "notes_mode": "translation_in_notes",
}
```

Notes:

- `sequence_no` defines final merge order.
- `component_output` is the intermediate PPTX generated for this item.
- `notes_mode` is one of:
  - `none`
  - `translation_in_notes`
  - `shared_component`
- If the liturgy docx contains collecte QR codes, persist them at the
    top level as `manifest["qr_count"]` and `manifest["qr_images"]`
    using repo-relative image paths. Do not bury them only inside a song
    record.
- If a scripture item requires the `kj473` follow-up response component,
    store that explicitly on the scripture entry. Prefer the named field
    `kj473_response` with one of `halleluja`, `hosianna`, or
    `maranatha`. Optional per-language overrides may be stored as
    `kj473_nl` and `kj473_id` when the response text must differ from
    the named preset.

---

## Step 4 -- Map each item to a component template key

Use `template-registry.md` for the canonical mapping and
`placeholder-registry.md` for the actual placeholder behavior inside
each component template.

Examples:

- `mededelingen` -> `mededelingen`
- `intochtslied` -> `intochtslied`
- `samenzang` -> `samenzang`
- `zangbijdrage` -> `zangbijdrage_1taal` or `zangbijdrage_2talen`
- `schriftlezing` -> `schriftlezing_2talen` when `two_lectors = true`, otherwise `schriftlezing_1taal`
- `avondmaal` -> `heilig_avondmaal`
- `zending en zegen` -> `heenzending_stilgebed`

---

## Step 5 -- Build the component plan

By the end of Phase 1, the manifest must already say which component
PPTX files will be produced.

Required top-level keys:

```python
manifest = {
    "service": service,
    "roles": roles,
    "two_lectors": True or False,
    "q1": "id or nl",
    "q2": "id or nl",
    "q3": "no_translation / with_translation / missing",
    "q4": "default / italic_gold_quotes",
    "q5": "components_only / build_final",
    "qr_count": 1 or 2,
    "qr_images": ["2026/20260322/extracted_media/image1.png"],
    "variant": "T1-T6",
    "items": [...],
    "components": {
        "intro": "components/00_intro.pptx",
        "final": "outputs/LITURGIE_YYYYMMDD_BATCH.pptx",
    },
    "flags": [],
}
```

---

## Step 6 -- Print a compact plan summary

Print:

- detected variant
- one line per ordered item: `NN | type | template_key | component_output`
- one line for Intro output
- one line for final output

Then wait for approval before moving to Phase 2A.

---

## STOP checkpoint

- [ ] Variant detected and within `T1-T6`
- [ ] Ordered `manifest["items"]` built
- [ ] Every item has a `template_key` and `component_output`
- [ ] Plan summary shown to the user
- [ ] User explicitly approved before Phase 2A
