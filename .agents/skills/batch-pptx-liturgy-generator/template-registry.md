# Template Registry -- batch-pptx-liturgy-generator

This registry is the canonical mapping from batch template keys to the
component PPTX files under the `pptx_templates_HD/` template family.

At runtime, template lookup resolves those files from the bundled skill
assets under `assets/pptx_templates_HD/` and
`assets/pptx_templates_halfHD/`.

Use `placeholder-registry.md` for the actual curly-brace placeholder
mapping inside these templates.

| Template key | PPTX file | Use | Notes |
| --- | --- | --- | --- |
| `intro` | `Intro v1.pptx` | Intro deck | Built from `Vandaag hebben een taak` data |
| `mededelingen` | `Mededelingen v1.pptx` | Mededelingen deck | Slide language from `Q1`, translation in notes |
| `intochtslied` | `Intochtslied v1.pptx` | Opening song | Separate component |
| `stil_gebed_opening` | `StilGebed v1.pptx` | Opening silent prayer | Separate component |
| `votum_en_groet` | `VotumEnGroet v1.pptx` | Fixed liturgy block | Separate component |
| `aanvangstekst` | `Aanvangstekst v1.pptx` | Scripture section | Separate component |
| `samenzang` | `Samenzang v1.pptx` | Congregational songs | Reused multiple times |
| `zangbijdrage_1taal` | `Zangbijdrage1Taal v1.pptx` | One-language contribution | Usually English only |
| `zangbijdrage_2talen` | `Zangbijdrage2Talen v1.pptx` | Two-language contribution | Original plus translation |
| `kindernevendienst` | `Kindernevendienst v1.pptx` | KND transition | Separate component |
| `gebed_van_toenadering` | `GebedvanToenadering v1.pptx` | Prayer block | Separate component |
| `genadeverkondiging` | `Genadeverkondiging v1.pptx` | Scripture section | Separate component |
| `gods_woord_levensvernieuwing` | `GodsWoordVoorLevensvernieuwing v1.pptx` | Scripture section | Separate component |
| `gebed_om_verlichting` | `GebedomverlichtingmetdeHeiligeGeest v1.pptx` | Prayer block | Separate component |
| `schriftlezing_1taal` | `Schriftlezing1Taal v1.pptx` | Single-lector bilingual reading | Use when `manifest["two_lectors"] = false`; one lector is announced with `{LECTOR1}` and both languages appear on the scripture text slide |
| `schriftlezing_2talen` | `Schriftlezing2Talen v1.pptx` | Two-lector reading | Use when `manifest["two_lectors"] = true`; lector 1 reads Indonesian and lector 2 reads Dutch on separate reader and scripture tracks |
| `kj473` | `KJ473 v1.pptx` | Reading response | Usually follows Schriftlezing |
| `prediking` | `Prediking v1.pptx` | Sermon deck | Slide language from `Q2`, translation in notes |
| `meditatief_moment` | `MeditatiefMoment v1.pptx` | Meditative item | Separate component |
| `apostolische_geloofsbelijdenis` | `ApostolischeGeloofbelijdenis v1.pptx` | Creed block | Separate component |
| `voorbeden` | `Voorbeden v1.pptx` | Prayers of intercession | Separate component |
| `collecte` | `Collecte1QR v1.pptx` | Offering block | Default single-QR Collecte template; builder switches to `Collecte2QRs v1.pptx` when `qr_count == 2` |
| `heilig_avondmaal` | `HeiligAvondmaal v1.pptx` | Communion block | Required for T3 and T5 |
| `slotlied` | `Slotlied v1.pptx` | Closing song | Separate component |
| `heenzending_stilgebed` | `HeenzendingStilGebed v1.pptx` | Closing block | Shared block for zending en zegen, Amen response, and closing stil gebed |

## Notes on combined templates

- `collecte` covers the offering block and may include a dankgebed.
- the builder must switch from `Collecte1QR v1.pptx` to
  `Collecte2QRs v1.pptx` whenever the top-level QR count is 2.
- `mededelingen` retains notes placeholders for the opposite-language
  title/body/closing translation.
- `prediking` retains a notes placeholder for the opposite-language
  sermon translation.
- `heenzending_stilgebed` covers zending en zegen, Amen response, and
  the final closing stil gebed.

If a liturgy item does not map to a template key in this registry,
stop and ask the user before proceeding.
