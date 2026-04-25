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

TOKEN_PATTERNS = [
    ("mededelingen", r"\b(?:mededelingen?|afkondigingen?)\b"),
    ("welkom", r"\b(?:welkom|welkomstwoord)\b"),
    (
        "intochtslied",
        r"\b(?:intochtslied|intredepsalm|intredelied|openingslied|lied\s+bij\s+binnenkomst)\b",
    ),
    ("stil gebed", r"\bstil\s+gebed\b"),
]

TOKEN_REGEX = re.compile(
    "|".join(f"(?P<label_{index}>{pattern})" for index, (_label, pattern) in enumerate(TOKEN_PATTERNS)),
    re.IGNORECASE,
)

TOKEN_GROUP_TO_LABEL = {
    f"label_{index}": label
    for index, (label, _pattern) in enumerate(TOKEN_PATTERNS)
}


def normalize_text(text: str) -> str:
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower()
    text = text.replace("’", "'")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def extract_text_and_lines(pdf_path: Path) -> tuple[str, list[str]]:
    reader = PdfReader(str(pdf_path))
    pages: list[str] = []
    lines: list[str] = []
    for page in reader.pages:
        text = page.extract_text() or ""
        pages.append(text)
        for raw_line in text.splitlines():
            line = raw_line.strip()
            if not line:
                continue
            lines.append(line)
    return "\n".join(pages), lines


def tokenize_labels(text: str) -> list[str]:
    normalized = normalize_text(text)
    labels: list[str] = []
    for match in TOKEN_REGEX.finditer(normalized):
        group_name = match.lastgroup
        if not group_name:
            continue
        label = TOKEN_GROUP_TO_LABEL[group_name]
        if not labels or label != labels[-1]:
            labels.append(label)
    return labels


def extract_segment(text: str, lines: list[str]) -> tuple[list[str], list[str]]:
    labels = tokenize_labels(text)
    try:
        start_index = labels.index("mededelingen")
    except ValueError:
        return [], []

    end_index = None
    for index in range(start_index, len(labels)):
        if labels[index] == "stil gebed":
            end_index = index
            break

    if end_index is None:
        return lines, labels[start_index:]

    return lines, labels[start_index : end_index + 1]


def render_markdown_table(headers: list[str], rows: list[list[str]]) -> str:
    widths = [len(header) for header in headers]
    for row in rows:
        for index, cell in enumerate(row):
            widths[index] = max(widths[index], len(cell))

    def fmt(row: list[str]) -> str:
        return "| " + " | ".join(cell.ljust(widths[index]) for index, cell in enumerate(row)) + " |"

    separator = "| " + " | ".join("-" * width for width in widths) + " |"
    body = [fmt(headers), separator]
    body.extend(fmt(row) for row in rows)
    return "\n".join(body)


def main() -> None:
    pdf_files = sorted(FOLDER.glob("*.pdf"))
    analyses = []

    for pdf_file in pdf_files:
        text, lines = extract_text_and_lines(pdf_file)
        segment_lines, labels = extract_segment(text, lines)
        analyses.append(
            {
                "file": pdf_file.name,
                "lines": lines,
                "segment_lines": segment_lines,
                "labels": labels,
            }
        )

    valid = [item for item in analyses if item["labels"] and item["labels"][-1] == "stil gebed"]
    missing = [item for item in analyses if not item["labels"] or item["labels"][-1] != "stil gebed"]

    sequence_counter = Counter(tuple(item["labels"]) for item in valid)
    top_rows: list[list[str]] = []
    total_valid = len(valid)
    for rank, (sequence, count) in enumerate(sequence_counter.most_common(10), start=1):
        share = f"{(count / total_valid) * 100:.1f}%" if total_valid else "0.0%"
        top_rows.append([str(rank), str(count), share, " -> ".join(sequence)])

    position_counter: Counter[tuple[int, str]] = Counter()
    max_length = 0
    for item in valid:
        max_length = max(max_length, len(item["labels"]))
        for index, label in enumerate(item["labels"], start=1):
            position_counter[(index, label)] += 1

    position_rows: list[list[str]] = []
    for position in range(1, max_length + 1):
        ranked = [
            (label, count)
            for (pos, label), count in position_counter.items()
            if pos == position
        ]
        ranked.sort(key=lambda item: (-item[1], item[0]))
        if not ranked:
            continue
        label, count = ranked[0]
        share = f"{(count / total_valid) * 100:.1f}%" if total_valid else "0.0%"
        position_rows.append([str(position), label, str(count), share])

    print(f"Analyzed {len(pdf_files)} PDF liturgies in {FOLDER}")
    print(f"Valid Mededeling -> Stil Gebed windows: {total_valid}")
    print(f"Missing or incomplete windows: {len(missing)}")
    print()
    print("Top sequences")
    print(render_markdown_table(["Rank", "Count", "Share", "Structure"], top_rows or [["-", "0", "0.0%", "No valid sequences found"]]))
    print()
    print("Most common label per position")
    print(render_markdown_table(["Pos", "Most common label", "Count", "Share"], position_rows or [["-", "-", "0", "0.0%"]]))
    print()
    if missing:
        print("Files needing manual review")
        for item in missing:
            preview_source = item["segment_lines"] or item["lines"]
            preview = " | ".join(preview_source[:15]) if preview_source else "No extractable text found"
            print(f"- {item['file']}: {preview}")


if __name__ == "__main__":
    main()