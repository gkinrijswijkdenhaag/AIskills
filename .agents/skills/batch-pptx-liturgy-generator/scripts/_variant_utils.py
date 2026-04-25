from __future__ import annotations

from collections import Counter
import re
import unicodedata
from typing import Any

from _batch_common import build_component_output, build_final_output_name, derive_service_token, opposite_lang, slugify


VARIANT_SEQUENCES: dict[str, list[str]] = {
    "T1": [
        "mededelingen",
        "intochtslied",
        "stil gebed",
        "votum en groet",
        "aanvangstekst",
        "samenzang",
        "kinderen / kindernevendienst",
        "gebed van toenadering",
        "samenzang",
        "genadeverkondiging",
        "gods woord voor levensvernieuwing",
        "samenzang",
        "gebed om verlichting",
        "schriftlezing",
        "prediking",
        "meditatief moment",
        "apostolische geloofsbelijdenis",
        "samenzang",
        "voorbeden",
        "collecte / dankofferande",
        "slotlied",
        "zending en zegen",
        "amen / respons",
        "stil gebed",
    ],
    "T2": [
        "mededelingen",
        "intochtslied",
        "stil gebed",
        "votum en groet",
        "aanvangstekst",
        "samenzang",
        "kinderen / kindernevendienst",
        "gebed van toenadering",
        "samenzang",
        "genadeverkondiging",
        "gods woord voor levensvernieuwing",
        "samenzang",
        "gebed om verlichting",
        "schriftlezing",
        "prediking",
        "meditatief moment",
        "zangbijdrage",
        "apostolische geloofsbelijdenis",
        "samenzang",
        "voorbeden",
        "collecte / dankofferande",
        "slotlied",
        "zending en zegen",
        "amen / respons",
        "stil gebed",
    ],
    "T3": [
        "mededelingen",
        "intochtslied",
        "stil gebed",
        "votum en groet",
        "aanvangstekst",
        "samenzang",
        "kinderen / kindernevendienst",
        "gebed om verlichting",
        "schriftlezing",
        "prediking",
        "meditatief moment",
        "zangbijdrage",
        "apostolische geloofsbelijdenis",
        "samenzang",
        "avondmaal",
        "collecte / dankofferande",
        "voorbeden",
        "slotlied",
        "zending en zegen",
        "amen / respons",
        "stil gebed",
    ],
    "T4": [
        "mededelingen",
        "intochtslied",
        "stil gebed",
        "votum en groet",
        "aanvangstekst",
        "samenzang",
        "kinderen / kindernevendienst",
        "gebed van toenadering",
        "samenzang",
        "genadeverkondiging",
        "gods woord voor levensvernieuwing",
        "samenzang",
        "zangbijdrage",
        "gebed om verlichting",
        "schriftlezing",
        "prediking",
        "meditatief moment",
        "apostolische geloofsbelijdenis",
        "samenzang",
        "voorbeden",
        "collecte / dankofferande",
        "slotlied",
        "zending en zegen",
        "amen / respons",
        "stil gebed",
    ],
    "T5": [
        "mededelingen",
        "intochtslied",
        "stil gebed",
        "votum en groet",
        "aanvangstekst",
        "samenzang",
        "kinderen / kindernevendienst",
        "gebed om verlichting",
        "schriftlezing",
        "prediking",
        "meditatief moment",
        "apostolische geloofsbelijdenis",
        "samenzang",
        "avondmaal",
        "collecte / dankofferande",
        "voorbeden",
        "zangbijdrage",
        "slotlied",
        "zending en zegen",
        "amen / respons",
        "stil gebed",
    ],
    "T6": [
        "mededelingen",
        "intochtslied",
        "stil gebed",
        "votum en groet",
        "aanvangstekst",
        "samenzang",
        "kinderen / kindernevendienst",
        "gebed van toenadering",
        "samenzang",
        "genadeverkondiging",
        "gods woord voor levensvernieuwing",
        "samenzang",
        "gebed om verlichting",
        "schriftlezing",
        "prediking",
        "meditatief moment",
        "zangbijdrage",
        "apostolische geloofsbelijdenis",
        "samenzang",
        "voorbeden",
        "collecte / dankofferande",
        "zangbijdrage",
        "slotlied",
        "zending en zegen",
        "amen / respons",
        "stil gebed",
    ],
}


LABEL_PATTERNS: list[tuple[str, str]] = [
    ("mededelingen", r"\b(?:mededelingen?|afkondigingen?)\b"),
    ("intochtslied", r"\b(?:intochtslied|intredepsalm|intredelied|openingslied|lied\s+bij\s+binnenkomst)\b"),
    ("stil gebed", r"\bstil\s+gebed\b"),
    ("votum en groet", r"\b(?:votum\s+en\s+groet|votum\s*/\s*groet|bemoediging\s+en\s+groet|votum\s+dan\s+salam)\b"),
    ("aanvangstekst", r"\b(?:aanvangstekst|aanvangswoord)\b"),
    ("samenzang", r"\bsamenzang\b"),
    (
        "kinderen / kindernevendienst",
        r"\b(?:de\s+kinderen\s+gaan\s+naar\s+de\s+kindernevendienst|de\s+kinderen\s+gaan\s+naar\s+de\s+nevendienst|kinderen\s+gaan\s+naar\s+de\s+kindernevendienst|kindernevendienst)\b",
    ),
    ("gebed van toenadering", r"\b(?:gebed\s+van\s+toenadering|drempelgebed|openingsgebed|aanvangsgebed|doa\s+pembuka)\b"),
    ("genadeverkondiging", r"\bgenadeverkondiging\b"),
    ("gods woord voor levensvernieuwing", r"\bgods\s+woord\s+voor\s+levensvernieuwing\b"),
    ("zangbijdrage", r"\b(?:zangbijdrage|koor|jongerenkoor|mannenkoor|sumbangan\s+lagu)\b"),
    ("gebed om verlichting", r"\b(?:gebed\s+om\s+verlichting(?:\s+met\s+de\s+heilige\s+geest)?|illumination\s+prayer)\b"),
    ("schriftlezing", r"\b(?:de\s+schriftlezing|schriftlezing|bijbellezing|lezing|pembacaan\s+alkitab)\b"),
    ("prediking", r"\b(?:prediking|preek|verkondiging|overdenking|khotbah)\b"),
    ("meditatief moment", r"\bmeditatief\s+moment\b"),
    ("apostolische geloofsbelijdenis", r"\bapostolische\s+geloofsbelijdenis\b"),
    ("avondmaal", r"\b(?:heilig\s+avondmaal|viering\s+van\s+het\s+heilig\s+avondmaal|bediening\s+van\s+het\s+heilig\s+avondmaal)\b"),
    ("voorbeden", r"\b(?:voorbeden|voorbede|dankgebed\s+en\s+voorbeden|dankgebed|doa\s+syafaat)\b"),
    ("collecte / dankofferande", r"\b(?:dankofferande|collecte|inzameling|offers?|kolekte)\b"),
    ("slotlied", r"\b(?:slotlied|slotzang|zegenlied)\b"),
    ("zending en zegen", r"\b(?:zegenbede|zegen|wegzending\s+en\s+zegen|zending\s+en\s+zegen|pengiriman\s+dan\s+berkat)\b"),
    ("amen / respons", r"\b(?:gemeente\s+zingt|amen|gezongen\s+halleluja|gezongen\s+hosianna|hosianna)\b"),
]


ITEM_NUMBER_RE = re.compile(r"^\s*(\d{2})\.\s*(.*)")
GROUPED_CONTENT_RE = re.compile(
    "|".join(f"(?P<label_{index}>{pattern})" for index, (_label, pattern) in enumerate(LABEL_PATTERNS)),
    re.IGNORECASE,
)
GROUP_TO_LABEL = {f"label_{index}": label for index, (label, _pattern) in enumerate(LABEL_PATTERNS)}


def normalize_text(text: str) -> str:
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower()
    text = text.replace("’", "'")
    text = re.sub(r"[\t\r\f\v]+", " ", text)
    text = re.sub(r" +", " ", text)
    return text.strip()


def simplify_fragment(text: str) -> str:
    text = normalize_text(text)
    text = text.replace("|", " ")
    text = re.sub(r"^[\s\-:;,.|()]+", "", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def classify_fragment(fragment: str) -> str | None:
    simplified = simplify_fragment(fragment)
    if not simplified:
        return None

    head = simplified[:240]
    for label, pattern in LABEL_PATTERNS:
        if re.search(rf"^(?:\d{{2}}\.\s*)?(?:[a-z]\.\s*)?{pattern}", head, re.IGNORECASE):
            return label
    return None


def tokenize_fallback(text: str) -> list[str]:
    normalized = simplify_fragment(text)
    labels: list[str] = []
    for match in GROUPED_CONTENT_RE.finditer(normalized):
        group_name = match.lastgroup
        if not group_name:
            continue
        label = GROUP_TO_LABEL[group_name]
        if not labels or labels[-1] != label:
            labels.append(label)
    return labels


def extract_sequence_from_blocks(blocks: list[dict[str, Any]]) -> list[str]:
    numbered_fragments: list[str] = []
    current: list[str] = []
    fallback_chunks: list[str] = []
    pre_numbered_labels: list[str] = []
    first_numbered_seen: bool = False

    for block in blocks:
        if block.get("type") == "table":
            for row in block.get("rows", []):
                fallback_chunks.append(" | ".join(cell for cell in row if cell))
            continue

        text = str(block.get("text", "")).strip()
        if not text:
            continue

        fallback_chunks.append(text)
        match = ITEM_NUMBER_RE.match(text)
        if match:
            first_numbered_seen = True
            if current:
                numbered_fragments.append(" ".join(current))
            current = [match.group(2)]
            continue

        if current:
            current.append(text)
        elif not first_numbered_seen:
            # Capture section labels that appear before the first numbered item
            # (e.g. "Mededelingen" written as a standalone header without a number).
            label = classify_fragment(text)
            if label and (not pre_numbered_labels or pre_numbered_labels[-1] != label):
                pre_numbered_labels.append(label)

    if current:
        numbered_fragments.append(" ".join(current))

    if numbered_fragments:
        sequence: list[str] = []
        # Prepend any labels detected before the numbered section
        for label in pre_numbered_labels:
            if not sequence or sequence[-1] != label:
                sequence.append(label)
        for fragment in numbered_fragments:
            label = classify_fragment(fragment)
            if label and (not sequence or sequence[-1] != label):
                sequence.append(label)
        if sequence:
            return sequence

    return tokenize_fallback("\n".join(fallback_chunks))


def detect_variant(sequence: list[str]) -> str:
    for variant, expected in VARIANT_SEQUENCES.items():
        if sequence == expected:
            return variant

    mismatch_details: list[str] = []
    for variant, expected in VARIANT_SEQUENCES.items():
        shared = sum(1 for left, right in zip(sequence, expected) if left == right)
        mismatch_details.append(f"{variant}: {shared}/{max(len(sequence), len(expected))} items aligned")

    raise ValueError(
        "The detected liturgy sequence does not match T1-T6. Closest matches: "
        + "; ".join(mismatch_details)
    )


def template_key_for_label(label: str, index: int, total: int, q3: str, two_lectors: bool) -> str:
    if label == "mededelingen":
        return "mededelingen"
    if label == "intochtslied":
        return "intochtslied"
    if label == "stil gebed":
        return "heenzending_stilgebed" if index == total - 1 else "stil_gebed_opening"
    if label == "votum en groet":
        return "votum_en_groet"
    if label == "aanvangstekst":
        return "aanvangstekst"
    if label == "samenzang":
        return "samenzang"
    if label == "kinderen / kindernevendienst":
        return "kindernevendienst"
    if label == "gebed van toenadering":
        return "gebed_van_toenadering"
    if label == "genadeverkondiging":
        return "genadeverkondiging"
    if label == "gods woord voor levensvernieuwing":
        return "gods_woord_levensvernieuwing"
    if label == "gebed om verlichting":
        return "gebed_om_verlichting"
    if label == "schriftlezing":
        return "schriftlezing_2talen" if two_lectors else "schriftlezing_1taal"
    if label == "prediking":
        return "prediking"
    if label == "meditatief moment":
        return "meditatief_moment"
    if label == "zangbijdrage":
        return "zangbijdrage_2talen" if q3 == "with_translation" else "zangbijdrage_1taal"
    if label == "apostolische geloofsbelijdenis":
        return "apostolische_geloofsbelijdenis"
    if label == "voorbeden":
        return "voorbeden"
    if label == "collecte / dankofferande":
        return "collecte"
    if label == "slotlied":
        return "slotlied"
    if label == "avondmaal":
        return "heilig_avondmaal"
    if label in {"zending en zegen", "amen / respons"}:
        return "heenzending_stilgebed"
    raise KeyError(f"No template mapping defined for liturgy label '{label}'.")


def build_manifest_items(sequence: list[str], q1: str, q2: str, q3: str, two_lectors: bool) -> list[dict[str, Any]]:
    totals = Counter(sequence)
    seen: Counter[str] = Counter()
    items: list[dict[str, Any]] = []
    closing_output: str | None = None

    for index, label in enumerate(sequence):
        seen[label] += 1
        template_key = template_key_for_label(label, index, len(sequence), q3, two_lectors)
        base_slug = slugify(label)
        suffix = f"_{seen[label]}" if totals[label] > 1 and seen[label] > 1 else ""
        item_id = f"{base_slug}{suffix}"
        component_mode = "primary"

        if label == "zending en zegen":
            closing_output = build_component_output(index + 1, "heenzending_stilgebed")
            component_output = closing_output
        elif label in {"amen / respons", "stil gebed"} and closing_output and index == len(sequence) - 1 or label == "amen / respons":
            component_output = closing_output or build_component_output(index + 1, "heenzending_stilgebed")
            component_mode = "shared"
        else:
            component_output = build_component_output(index + 1, item_id)

        notes_mode = "none"
        slide_lang: str | None = None
        notes_lang: str | None = None
        if label == "mededelingen":
            slide_lang = q1
            notes_lang = opposite_lang(q1)
            notes_mode = "translation_in_notes"
        elif label == "prediking":
            slide_lang = q2
            notes_lang = opposite_lang(q2)
            notes_mode = "translation_in_notes"
        elif component_mode == "shared":
            notes_mode = "shared_component"

        items.append(
            {
                "sequence_no": index + 1,
                "id": item_id,
                "type": label,
                "template_key": template_key,
                "component_output": component_output,
                "component_mode": component_mode,
                "slide_lang": slide_lang,
                "notes_lang": notes_lang,
                "notes_mode": notes_mode,
            }
        )

    return items


def build_manifest(sequence: list[str], source_path: str, q1: str, q2: str, q3: str, q4: str, q5: str, two_lectors: bool) -> dict[str, Any]:
    variant = detect_variant(sequence)
    service_token = derive_service_token(source_path)
    return {
        "service": {
            "service_date": service_token,
            "service_date_nl": service_token,
            "variant": variant,
        },
        "source_doc": source_path,
        "q1": q1,
        "q2": q2,
        "q3": q3,
        "q4": q4,
        "q5": q5,
        "two_lectors": two_lectors,
        "variant": variant,
        "sequence": sequence,
        "items": build_manifest_items(sequence, q1=q1, q2=q2, q3=q3, two_lectors=two_lectors),
        "components": {
            "intro": "components/00_intro.pptx",
            "final": build_final_output_name(service_token),
        },
        "flags": [],
    }
