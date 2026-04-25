# Variant Matrix -- T1 to T6

This file defines the supported common liturgy variants for the batch
skill. `Intro` is not part of the variant definition; it is always
merged before the liturgy sequence.

Use `template-registry.md` for the actual template mapping.

## T1 -- baseline

`mededelingen -> intochtslied -> stil gebed -> votum en groet -> aanvangstekst -> samenzang -> kinderen / kindernevendienst -> gebed van toenadering -> samenzang -> genadeverkondiging -> gods woord voor levensvernieuwing -> samenzang -> gebed om verlichting -> schriftlezing -> prediking -> meditatief moment -> apostolische geloofsbelijdenis -> samenzang -> voorbeden -> collecte / dankofferande -> slotlied -> zending en zegen -> amen / respons -> stil gebed`

## T2 -- T1 plus one zangbijdrage after meditatief moment

`mededelingen -> intochtslied -> stil gebed -> votum en groet -> aanvangstekst -> samenzang -> kinderen / kindernevendienst -> gebed van toenadering -> samenzang -> genadeverkondiging -> gods woord voor levensvernieuwing -> samenzang -> gebed om verlichting -> schriftlezing -> prediking -> meditatief moment -> zangbijdrage -> apostolische geloofsbelijdenis -> samenzang -> voorbeden -> collecte / dankofferande -> slotlied -> zending en zegen -> amen / respons -> stil gebed`

## T3 -- shorter word-service path plus Avondmaal

`mededelingen -> intochtslied -> stil gebed -> votum en groet -> aanvangstekst -> samenzang -> kinderen / kindernevendienst -> gebed om verlichting -> schriftlezing -> prediking -> meditatief moment -> zangbijdrage -> apostolische geloofsbelijdenis -> samenzang -> avondmaal -> collecte / dankofferande -> voorbeden -> slotlied -> zending en zegen -> amen / respons -> stil gebed`

## T4 -- T1 plus one zangbijdrage before gebed om verlichting

`mededelingen -> intochtslied -> stil gebed -> votum en groet -> aanvangstekst -> samenzang -> kinderen / kindernevendienst -> gebed van toenadering -> samenzang -> genadeverkondiging -> gods woord voor levensvernieuwing -> samenzang -> zangbijdrage -> gebed om verlichting -> schriftlezing -> prediking -> meditatief moment -> apostolische geloofsbelijdenis -> samenzang -> voorbeden -> collecte / dankofferande -> slotlied -> zending en zegen -> amen / respons -> stil gebed`

## T5 -- shorter word-service path plus Avondmaal after creed

`mededelingen -> intochtslied -> stil gebed -> votum en groet -> aanvangstekst -> samenzang -> kinderen / kindernevendienst -> gebed om verlichting -> schriftlezing -> prediking -> meditatief moment -> apostolische geloofsbelijdenis -> samenzang -> avondmaal -> collecte / dankofferande -> voorbeden -> zangbijdrage -> slotlied -> zending en zegen -> amen / respons -> stil gebed`

## T6 -- T2 plus one extra zangbijdrage after collecte

`mededelingen -> intochtslied -> stil gebed -> votum en groet -> aanvangstekst -> samenzang -> kinderen / kindernevendienst -> gebed van toenadering -> samenzang -> genadeverkondiging -> gods woord voor levensvernieuwing -> samenzang -> gebed om verlichting -> schriftlezing -> prediking -> meditatief moment -> zangbijdrage -> apostolische geloofsbelijdenis -> samenzang -> voorbeden -> collecte / dankofferande -> zangbijdrage -> slotlied -> zending en zegen -> amen / respons -> stil gebed`

## Notes

- `amen / respons` is normally satisfied by the shared
  `heenzending_stilgebed` component.
- The closing `stil gebed` is also normally satisfied by the shared
  `heenzending_stilgebed` component.
- `collecte / dankofferande` is normally satisfied by the shared
  `collecte` component.
