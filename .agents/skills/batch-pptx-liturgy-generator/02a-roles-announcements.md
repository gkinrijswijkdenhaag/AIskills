# 02A -- Roles, Intro, and Mededelingen (Manifest Fill)

Read this file when starting Phase 2A. No PPTX work in this phase.
After approval, read `02b-songs.md`.

---

## Scope

Write these manifest sections:

- `manifest["roles"]`
- `manifest["two_lectors"]`
- `manifest["intro"]`
- `manifest["announcements"]`

This phase prepares two later component outputs:

- `components/00_intro.pptx`
- `components/01_mededelingen.pptx` or the correct sequence slot for
  Mededelingen in the detected variant

---

## Step 1 -- Normalize the roles source for Intro

The `Vandaag hebben een taak` document feeds the Intro component.

Store the Intro-specific data separately from the general roles dict:

```python
manifest["intro"] = {
    "service_date": "...",
    "voorganger": "...",
    "ouderling_van_dienst": "...",
    "muzikale_begeleiding": ["..."],
    "voorzangers": ["..."],
    "lector1": "...",
    "lector2": "... or null",
  "knd_maranatha": ["..."],
  "knd_agape": ["..."],
  "knd_shalom": ["..."],
    "geluid": ["..."],
    "beamer": ["..."],
    "preekvertaling": ["..."],
    "ontvangstteam": ["..."],
    "koffiedienst": ["..."],
}
```

The `Vandaag hebben een taak` document is also authoritative for
`manifest["two_lectors"]`:

- two lectors listed -> `True`; `lector1` reads Indonesian and `lector2` reads Dutch
- one lector listed -> `False`; keep `lector2` as `null`

Do not infer this later from the scripture template name.

Keep one name per entry. Do not collapse multiple people into one line.

Normalize KND assignments to the three Intro placeholders
`{KNDMARANATHA}`, `{KNDAGAPE}`, and `{KNDSHALOM}`. If one group has no
assigned person, keep that group slot empty instead of shifting another
group into its place.

---

## Step 2 -- Normalize bilingual announcements

The Mededelingen parser must support at least these source layouts:

1. Dutch block followed by Indonesian block.
2. Indonesian block followed by Dutch block.
3. Two-column tables with one language per column.

Normalize every topic into:

```python
{
    "topic_id": "welcome",
    "title_nl": "Welkom",
    "title_id": "Selamat datang",
    "body_nl": "...",
    "body_id": "...",
    "poster": {
        "file": "... or null",
        "placement": "inline / separate / none",
    },
}
```

Rules:

- copy body text verbatim
- preserve line structure for bullets and numbered lists
- preserve dates, names, URLs, and euro amounts verbatim
- if bilingual pairing is ambiguous, stop and ask the user

The placeholder mapping must follow `placeholder-registry.md`:

- `{MEDEDELINGSTITEL}` uses `title_nl` or `title_id` in the same
  language as Q1.
- `{MEDEDELINGSINHOUD}` uses `body_nl` or `body_id` in the same
  language as Q1.
- `{MEDEDELINGSEIND}` is the closing-topic body in the same language as
  Q1.
- `{MEDEDELINGSTITELVERTALING}`,
  `{MEDEDELINGSINHOUDVERTALING}`, and
  `{MEDEDELINGSEINDVERTALING}` belong in notes only.

---

## Step 3 -- Slide language and notes language

For Mededelingen:

- slide language is `manifest["q1"]`
- notes language is the opposite language

Store this explicitly:

```python
manifest["announcements_meta"] = {
    "slide_lang": "id or nl",
    "notes_lang": "nl or id",
}
```

The Mededelingen component must show only the chosen slide language.
The translation belongs in slide notes, not on the slide.

For Intro and Mededelingen placeholders:

- use `{LECTOR1}` / `{LECTOR2}` only; never use `{LECTOR}`
- keep one person per paragraph for `{MUZIEKALEBEGELEIDING}`,
  `{VOORZANGERS}`, `{ONTVANGSTTEAM}`, `{KOFFIEDIENST}`,
  `{BEAMER}`, `{GELUID}`, and `{PREEKVERTALING}`
- never serialize these role values as Python list literals such as
  `['name 1', 'name 2']`
- fill `{KINDERNEVENDIENST}` and `{SEKOLAHMINGGU}` with the same KND
  present/absent status when the KND transition component is used

---

## Step 4 -- Poster rule

If the announcements docx contains poster signals such as embedded
images, URL-only flyer rows, or attachment-only follow-up records:

- ask the user which topic each poster belongs to
- ask whether it belongs inline with the topic or as a separate poster
  slide after that topic
- if the user gives no special override, default to a separate poster
  slide immediately after the relevant topic
- if a confirmed local poster file exists, preserve poster aspect ratio
  and maximize it on a solid-black slide
- if there is only a poster URL and no confirmed local poster file,
  default to a separate solid-black reminder slide that tells the
  operator to download the poster manually
- never auto-download a URL-only poster or reuse another poster image
- store the mapping in each announcement topic record

Do not silently drop poster indications.

---

## Step 5 -- Compact summary

Print:

- one line per Intro field group
- one line per announcement topic: `title_nl / title_id | first 10 words`
- one line per poster mapping if any

Then wait for explicit approval.

---

## STOP checkpoint

- [ ] `manifest["roles"]` filled
- [ ] `manifest["intro"]` filled
- [ ] `manifest["announcements"]` filled in both languages
- [ ] Mededelingen slide language and notes language stored
- [ ] Intro summary and announcement summary shown to the user
- [ ] User explicitly approved before Phase 2B
