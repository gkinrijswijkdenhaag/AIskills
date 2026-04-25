from __future__ import annotations

from collections import Counter
import logging
from pathlib import Path
import re
import unicodedata

from pypdf import PdfReader


BASE = Path(r"D:\__REPO_PERSONAL__\GKIN_RWDH_PPTX_Batch")
FOLDER = BASE / "Liturgie"

logging.getLogger("pypdf").setLevel(logging.ERROR)


LABEL_PATTERNS: list[tuple[str, str]] = [
    ("mededelingen", r"\b(?:mededelingen?|afkondigingen?)\b"),
    ("welkom", r"\b(?:welkom|welkomstwoord)\b"),
    ("oproep tot eredienst", r"\boproep\s+tot\s+de\s+eredienst\b"),
    ("muziek / orgelspel", r"\b(?:orgelspel|meditatief\s+orgelspel)\b"),
    (
        "intochtslied",
        r"\b(?:intochtslied|intredepsalm|intredelied|openingslied|lied\s+bij\s+binnenkomst)\b",
    ),
    ("stil gebed", r"\bstil\s+gebed\b"),
    (
        "votum en groet",
        r"\b(?:votum\s+en\s+groet|votum\s*/\s*groet|bemoediging\s+en\s+groet|votum\s+dan\s+salam)\b",
    ),
    ("aanvangstekst", r"\b(?:aanvangstekst|aanvangswoord)\b"),
    ("samenzang", r"\bsamenzang\b"),
    ("amen / respons", r"\b(?:gemeente\s+zingt|amen|gezongen\s+halleluja|gezongen\s+hosianna)\b"),
    ("oproep / respons", r"\b(?:kyrie|gloria|lofprijzing)\b"),
    (
        "kinderen / kindernevendienst",
        r"\b(?:de\s+kinderen\s+gaan\s+naar\s+de\s+kindernevendienst|de\s+kinderen\s+gaan\s+naar\s+de\s+nevendienst|de\s+kinderen\s+blijven\s+in\s+de\s+kerkzaal|de\s+kinderen\s+blijven\s+in\s+de\s+dienst|kinderen\s+gaan\s+naar\s+de\s+kindernevendienst)\b",
    ),
    ("gedicht", r"\bgedicht\b"),
    (
        "gebed van toenadering",
        r"\b(?:gebed\s+van\s+toenadering|drempelgebed|openingsgebed|aanvangsgebed|doa\s+pembuka)\b",
    ),
    ("genadeverkondiging", r"\bgenadeverkondiging\b"),
    ("gods woord voor levensvernieuwing", r"\bgods\s+woord\s+voor\s+levensvernieuwing\b"),
    ("wet / tien geboden", r"\b(?:tien\s+geboden|wet)\b"),
    ("drama", r"\bdrama\b"),
    ("doop", r"\b(?:heilige\s+doop|doopdienst|bediening\s+van\s+het\s+sacrament\s+van\s+de\s+heilige\s+doop)\b"),
    ("openbare geloofsbelijdenis", r"\bopenbare\s+geloofsbelijdenis\b"),
    ("zangbijdrage", r"\b(?:zangbijdrage|koor|jongerenkoor|mannenkoor)\b"),
    (
        "gebed om verlichting",
        r"\b(?:gebed\s+om\s+verlichting(?:\s+met\s+de\s+heilige\s+geest)?|illumination\s+prayer)\b",
    ),
    ("schriftlezing", r"\b(?:de\s+schriftlezing|schriftlezing|bijbellezing|lezing)\b"),
    ("prediking", r"\b(?:prediking|preek|verkondiging|overdenking)\b"),
    ("meditatief moment", r"\bmeditatief\s+moment\b"),
    ("apostolische geloofsbelijdenis", r"\bapostolische\s+geloofsbelijdenis\b"),
    ("geloofsbelijdenis", r"\bgeloofsbelijdenis\b"),
    ("avondmaal", r"\b(?:heilig\s+avondmaal|viering\s+van\s+het\s+heilig\s+avondmaal|bediening\s+van\s+het\s+heilig\s+avondmaal)\b"),
    ("voorbeden", r"\b(?:voorbeden|voorbede|dankgebed\s+en\s+voorbeden|dankgebed)\b"),
    ("collecte / dankofferande", r"\b(?:dankofferande|collecte|inzameling|offers?)\b"),
    ("slotlied", r"\b(?:slotlied|slotzang|zegenlied)\b"),
    ("zending en zegen", r"\b(?:zegenbede|zegen|wegzending\s+en\s+zegen|zending\s+en\s+zegen)\b"),
    ("kerstmusical", r"\bkerstmusical\b"),
    ("band lied", r"\bband\s+lied\b"),
]

START_LABELS = {"mededelingen", "welkom", "oproep tot eredienst", "muziek / orgelspel"}

ITEM_NUMBER_RE = re.compile(r"(?<!\d)(\d{2})\.\s*")

FALLBACK_TOKEN_RE = re.compile(
    "|".join(f"(?P<label_{index}>{pattern})" for index, (_label, pattern) in enumerate(LABEL_PATTERNS)),
    re.IGNORECASE,
)

GROUP_TO_LABEL = {
    f"label_{index}": label
    for index, (label, _pattern) in enumerate(LABEL_PATTERNS)
}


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


def extract_text(pdf_path: Path) -> str:
    reader = PdfReader(str(pdf_path))
    return "\n".join(page.extract_text() or "" for page in reader.pages)


def classify_fragment(fragment: str) -> str | None:
    simplified = simplify_fragment(fragment)
    if not simplified:
        return None

    head = simplified[:240]
    for label, pattern in LABEL_PATTERNS:
        if re.search(rf"^(?:\d{{2}}\.\s*)?(?:[a-z]\.?\s*)?{pattern}", head, re.IGNORECASE):
            return label
    return None


def tokenize_fallback(text: str) -> list[str]:
    normalized = simplify_fragment(text)
    labels: list[str] = []
    for match in FALLBACK_TOKEN_RE.finditer(normalized):
        group_name = match.lastgroup
        if not group_name:
            continue
        label = GROUP_TO_LABEL[group_name]
        if label == "geloofsbelijdenis" and labels and labels[-1] == "openbare geloofsbelijdenis":
            continue
        if not labels or label != labels[-1]:
            labels.append(label)
    return labels


def extract_numbered_fragments(text: str) -> tuple[str, list[str]]:
    matches = list(ITEM_NUMBER_RE.finditer(text))
    if not matches:
        return text, []

    preamble = text[: matches[0].start()]
    fragments: list[str] = []
    for index, match in enumerate(matches):
        start = match.end()
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        fragments.append(text[start:end])
    return preamble, fragments


def extract_sequence(text: str) -> list[str]:
    preamble, numbered_fragments = extract_numbered_fragments(text)

    if not numbered_fragments:
        return tokenize_fallback(text)

    sequence: list[str] = []

    preamble_labels = [label for label in tokenize_fallback(preamble) if label in START_LABELS]
    for label in preamble_labels:
        if not sequence or label != sequence[-1]:
            sequence.append(label)

    for fragment in numbered_fragments:
        label = classify_fragment(fragment)
        if label and (not sequence or label != sequence[-1]):
            sequence.append(label)

    return sequence


def render_markdown_table(headers: list[str], rows: list[list[str]]) -> str:
    widths = [len(header) for header in headers]
    for row in rows:
        for index, cell in enumerate(row):
            widths[index] = max(widths[index], len(cell))

    def fmt(row: list[str]) -> str:
        return "| " + " | ".join(cell.ljust(widths[index]) for index, cell in enumerate(row)) + " |"

    separator = "| " + " | ".join("-" * width for width in widths) + " |"
    parts = [fmt(headers), separator]
    parts.extend(fmt(row) for row in rows)
    return "\n".join(parts)


def format_alternatives(counter: Counter[str], top_n: int = 3) -> str:
    pieces = [f"{label} ({count})" for label, count in counter.most_common(top_n)]
    return ", ".join(pieces)


def main() -> None:
    pdf_files = sorted(FOLDER.glob("*.pdf"))
    analyses: list[dict[str, object]] = []

    for pdf_file in pdf_files:
        text = extract_text(pdf_file)
        sequence = extract_sequence(text)
        analyses.append({"file": pdf_file.name, "sequence": sequence})

    non_empty = [item for item in analyses if item["sequence"]]
    empty = [item for item in analyses if not item["sequence"]]

    sequence_counter = Counter(tuple(item["sequence"]) for item in non_empty)

    top_sequence_rows: list[list[str]] = []
    total_non_empty = len(non_empty)
    for rank, (sequence, count) in enumerate(sequence_counter.most_common(10), start=1):
        share = f"{(count / total_non_empty) * 100:.1f}%" if total_non_empty else "0.0%"
        top_sequence_rows.append([str(rank), str(count), share, " -> ".join(sequence)])

    max_length = max((len(item["sequence"]) for item in non_empty), default=0)
    point_rows: list[list[str]] = []
    for position in range(max_length):
        counter: Counter[str] = Counter()
        for item in non_empty:
            sequence = item["sequence"]
            if position < len(sequence):
                counter[sequence[position]] += 1
        if not counter:
            continue
        label, count = counter.most_common(1)[0]
        share = f"{(count / total_non_empty) * 100:.1f}%" if total_non_empty else "0.0%"
        point_rows.append([
            str(position + 1),
            label,
            str(count),
            share,
            format_alternatives(counter),
        ])

    print(f"Analyzed {len(pdf_files)} PDF liturgies in {FOLDER}")
    print(f"Parsed non-empty sequences: {total_non_empty}")
    print(f"Unparsed files: {len(empty)}")
    print()
    print("Top complete sequences")
    print(
        render_markdown_table(
            ["Rank", "Count", "Share", "Structure"],
            top_sequence_rows or [["-", "0", "0.0%", "No sequences found"]],
        )
    )
    print()
    print("Point-by-point structure")
    print(
        render_markdown_table(
            ["Point", "Most common item", "Count", "Share", "Top variants"],
            point_rows or [["-", "-", "0", "0.0%", "-"]],
        )
    )
    print()
    if empty:
        print("Files needing manual review")
        for item in empty:
            print(f"- {item['file']}")


if __name__ == "__main__":
    main()