from __future__ import annotations

from collections.abc import Iterable
import math
import re
from pathlib import Path
import zipfile
from typing import Any

from lxml import etree

from _batch_common import join_lines, normalize_whitespace, slugify


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"w": W_NS, "r": R_NS, "pr": PKG_REL_NS}

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"


URL_RE = re.compile(r"https?://\S+", re.IGNORECASE)
DUTCH_MARKERS = {
    "de", "het", "een", "van", "voor", "niet", "met", "tot", "welkom", "gemeente",
    "dienst", "kerk", "wij", "u", "zijn", "wordt", "heeft", "door", "onze",
}
INDONESIAN_MARKERS = {
    "yang", "dan", "dengan", "untuk", "tidak", "selamat", "jemaat", "kebaktian",
    "saudara", "akan", "kami", "anda", "dalam", "berkat", "pengumuman", "hari",
    "lalu", "apa", "bagi", "kita", "artinya", "yesus", "ada", "ini", "siapa",
}


def _zip_xml(docx_path: Path, member: str) -> etree._Element:
    with zipfile.ZipFile(docx_path) as archive:
        with archive.open(member) as handle:
            return etree.parse(handle).getroot()


def _document_relationships(docx_path: Path) -> dict[str, str]:
    rels_path = "word/_rels/document.xml.rels"
    with zipfile.ZipFile(docx_path) as archive:
        if rels_path not in archive.namelist():
            return {}
        with archive.open(rels_path) as handle:
            root = etree.parse(handle).getroot()
    rels: dict[str, str] = {}
    for rel in root.findall("pr:Relationship", namespaces=NS):
        rel_id = rel.get("Id")
        target = rel.get("Target")
        if rel_id and target:
            rels[rel_id] = target
    return rels


def _paragraph_style_id(para: etree._Element) -> str:
    style = para.find("w:pPr/w:pStyle", namespaces=NS)
    return style.get(f"{{{W_NS}}}val", "") if style is not None else ""


def _paragraph_has_bold(para: etree._Element) -> bool:
    for bold in para.findall(".//w:rPr/w:b", namespaces=NS):
        value = bold.get(f"{{{W_NS}}}val", "true")
        if value not in {"false", "0"}:
            return True
    return False


def _iter_run_text(run: etree._Element) -> Iterable[str]:
    for node in run.iterchildren():
        if node.tag == W + "t":
            yield node.text or ""
        elif node.tag in {W + "br", W + "cr"}:
            yield "\n"
        elif node.tag == W + "tab":
            yield "\t"


def _run_has_format(run: etree._Element, tag: str) -> bool:
    r_pr = run.find("w:rPr", namespaces=NS)
    if r_pr is None:
        return False
    node = r_pr.find(f"w:{tag}", namespaces=NS)
    if node is None:
        return False
    value = node.get(f"{{{W_NS}}}val", "true")
    return value not in {"false", "0", "none"}


def _append_formatted_run(runs: list[dict[str, Any]], text: str, bold: bool, italic: bool, underline: bool) -> None:
    if not text:
        return
    entry = {
        "text": text,
        "bold": bold,
        "italic": italic,
        "underline": underline,
    }
    if runs and all(runs[-1].get(key) == entry[key] for key in ("bold", "italic", "underline")):
        runs[-1]["text"] = str(runs[-1].get("text", "")) + text
        return
    runs.append(entry)


def _paragraph_runs(para: etree._Element, rels: dict[str, str]) -> list[dict[str, Any]]:
    runs: list[dict[str, Any]] = []
    for child in para.iterchildren():
        candidate_runs: list[etree._Element] = []
        if child.tag == W + "hyperlink":
            candidate_runs = child.findall("w:r", namespaces=NS)
        elif child.tag == W + "r":
            candidate_runs = [child]

        for run in candidate_runs:
            text = "".join(_iter_run_text(run)).replace("\xa0", " ")
            if not text:
                continue
            _append_formatted_run(
                runs,
                text,
                bold=_run_has_format(run, "b"),
                italic=_run_has_format(run, "i"),
                underline=_run_has_format(run, "u"),
            )

    return runs


def _paragraph_text(para: etree._Element, rels: dict[str, str]) -> tuple[str, list[str]]:
    pieces: list[str] = []
    urls: list[str] = []
    for child in para.iterchildren():
        if child.tag == W + "hyperlink":
            rel_id = child.get(R + "id")
            if rel_id and rel_id in rels:
                urls.append(rels[rel_id])
            for run in child.findall("w:r", namespaces=NS):
                pieces.extend(_iter_run_text(run))
        elif child.tag == W + "r":
            pieces.extend(_iter_run_text(child))
    text = "".join(pieces)
    text = text.replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    text = text.strip()
    return text, urls


def _table_rows(table: etree._Element, rels: dict[str, str]) -> list[list[str]]:
    rows: list[list[str]] = []
    for row in table.findall("w:tr", namespaces=NS):
        cells: list[str] = []
        for cell in row.findall("w:tc", namespaces=NS):
            paras: list[str] = []
            for para in cell.findall("w:p", namespaces=NS):
                text, _urls = _paragraph_text(para, rels)
                if text:
                    paras.append(text)
            cells.append("\n".join(paras).strip())
        if any(cell for cell in cells):
            rows.append(cells)
    return rows


def extract_docx_blocks(docx_path: str | Path) -> list[dict[str, Any]]:
    path = Path(docx_path)
    root = _zip_xml(path, "word/document.xml")
    rels = _document_relationships(path)
    body = root.find("w:body", namespaces=NS)
    if body is None:
        return []

    blocks: list[dict[str, Any]] = []
    for child in body.iterchildren():
        if child.tag == W + "p":
            text, urls = _paragraph_text(child, rels)
            if not text:
                continue
            blocks.append(
                {
                    "type": "paragraph",
                    "text": text,
                    "runs": _paragraph_runs(child, rels),
                    "style_id": _paragraph_style_id(child),
                    "bold": _paragraph_has_bold(child),
                    "urls": urls,
                }
            )
        elif child.tag == W + "tbl":
            rows = _table_rows(child, rels)
            if rows:
                blocks.append(
                    {
                        "type": "table",
                        "rows": rows,
                        "text": "\n".join(" | ".join(cell for cell in row if cell) for row in rows),
                    }
                )
    return blocks


def extract_docx_media(docx_path: str | Path, output_dir: str | Path | None = None) -> list[dict[str, str]]:
    path = Path(docx_path)
    saved: list[dict[str, str]] = []
    target_dir = Path(output_dir) if output_dir else None
    with zipfile.ZipFile(path) as archive:
        for member in archive.namelist():
            if not member.startswith("word/media/"):
                continue
            file_name = Path(member).name
            record = {"internal_path": member, "file": file_name}
            if target_dir is not None:
                target_dir.mkdir(parents=True, exist_ok=True)
                destination = target_dir / file_name
                destination.write_bytes(archive.read(member))
                record["saved_path"] = str(destination)
            saved.append(record)
    return saved


def extract_video_urls(docx_path: str | Path, blocks: list[dict[str, Any]] | None = None) -> list[str]:
    path = Path(docx_path)
    urls: list[str] = []
    blocks = blocks or extract_docx_blocks(path)
    for block in blocks:
        urls.extend(URL_RE.findall(str(block.get("text", ""))))
        urls.extend(url for url in block.get("urls", []) if URL_RE.match(url))

    rels = _document_relationships(path)
    urls.extend(
        target
        for target in rels.values()
        if re.search(r"(?:youtu\.be|youtube\.com|vimeo\.com)", target, re.IGNORECASE)
    )

    deduped: list[str] = []
    for url in urls:
        if url not in deduped:
            deduped.append(url)
    return deduped


def detect_language(text: str) -> str:
    tokens = re.findall(r"[a-zA-ZÀ-ÿ']+", text.lower())
    if not tokens:
        return "unknown"
    nl_score = sum(1 for token in tokens if token in DUTCH_MARKERS)
    id_score = sum(1 for token in tokens if token in INDONESIAN_MARKERS)
    if nl_score == id_score == 0:
        return "unknown"
    if nl_score >= id_score + 1:
        return "nl"
    if id_score >= nl_score + 1:
        return "id"
    return "unknown"


def looks_like_title(block: dict[str, Any]) -> bool:
    text = normalize_whitespace(str(block.get("text", "")))
    if not text:
        return False
    style = str(block.get("style_id", "")).lower()
    if any(token in style for token in ("heading", "kop", "title")):
        return True
    if block.get("bold") and len(text) <= 120:
        return True
    if len(text) <= 80 and text[-1] not in ".,;:" and len(text.split()) <= 4:
        return True
    return False


def _opposite_lang(lang: str) -> str:
    if lang == "nl":
        return "id"
    if lang == "id":
        return "nl"
    raise ValueError(f"Unsupported language code: {lang}")


def _is_sermon_footer(text: str) -> bool:
    normalized = normalize_whitespace(text).rstrip(".").lower()
    return normalized in {"amen", "amin"}


_SERMON_HEADER_PREFIX_RE = re.compile(
    r"^(?:pemb(?:\s+alk)?|pembacaan(?:\s+alkitab)?|sch(?:riftlezing)?|schriftlezing|teks|tekst)\s*:",
    re.IGNORECASE,
)
_SERMON_QUOTE_CHARS = '"\'“”‘’'


def _looks_like_sermon_header_line(text: str) -> bool:
    normalized = normalize_whitespace(text)
    if not normalized:
        return False
    if _SERMON_HEADER_PREFIX_RE.match(normalized):
        return True

    # Some sermon DOCX files start with quoted bilingual title lines that are
    # short enough to be front-matter but too long for the generic title
    # heuristic's 4-word cutoff.
    if normalized[0] in _SERMON_QUOTE_CHARS and normalized[-1] in _SERMON_QUOTE_CHARS:
        word_count = len(normalized.strip(_SERMON_QUOTE_CHARS).split())
        if 2 <= word_count <= 18:
            return True

    return False


def _parse_dual_label_line(text: str, left_label: str, right_label: str) -> tuple[str, str] | None:
    pattern = re.compile(
        rf"{re.escape(left_label)}\s*:\s*(.*?)\s+{re.escape(right_label)}\s*:\s*(.+)$",
        re.IGNORECASE,
    )
    match = pattern.match(normalize_whitespace(text))
    if not match:
        return None
    return normalize_whitespace(match.group(1)), normalize_whitespace(match.group(2))


def _extract_sermon_metadata(blocks: list[dict[str, Any]]) -> dict[str, str]:
    metadata: dict[str, str] = {}
    for block in blocks:
        if block.get("type") != "paragraph":
            continue
        text = normalize_whitespace(str(block.get("text", "")))
        if not text:
            continue
        if "Tema:" in text and "Thema:" in text:
            parsed = _parse_dual_label_line(text, "Tema", "Thema")
            if parsed:
                metadata["title_id"], metadata["title_nl"] = parsed
            continue
        if "Teks:" in text and "Tekst:" in text:
            parsed = _parse_dual_label_line(text, "Teks", "Tekst")
            if parsed:
                metadata["reading_ref_id"], metadata["reading_ref_nl"] = parsed
    return metadata


def _concat_formatted_runs(left: list[dict[str, Any]], right: list[dict[str, Any]], separator: str = " ") -> list[dict[str, Any]]:
    output = [
        {
            "text": str(run.get("text", "")),
            "bold": bool(run.get("bold")),
            "italic": bool(run.get("italic")),
            "underline": bool(run.get("underline")),
        }
        for run in left
        if str(run.get("text", ""))
    ]
    right_runs = [
        {
            "text": str(run.get("text", "")),
            "bold": bool(run.get("bold")),
            "italic": bool(run.get("italic")),
            "underline": bool(run.get("underline")),
        }
        for run in right
        if str(run.get("text", ""))
    ]
    if output and right_runs and separator:
        _append_formatted_run(output, separator, False, False, False)
    for run in right_runs:
        _append_formatted_run(output, run["text"], run["bold"], run["italic"], run["underline"])
    return output


def _formatted_runs_text(runs: list[dict[str, Any]]) -> str:
    return "".join(str(run.get("text", "")) for run in runs)


def _normalized_formatted_runs(runs: list[dict[str, Any]] | None, fallback_text: str = "") -> list[dict[str, Any]]:
    source = runs or ([{"text": fallback_text, "bold": False, "italic": False, "underline": False}] if fallback_text else [])
    normalized: list[dict[str, Any]] = []
    for run in source:
        text = str(run.get("text", ""))
        if not text:
            continue
        entry = {
            "text": text,
            "bold": bool(run.get("bold")),
            "italic": bool(run.get("italic")),
            "underline": bool(run.get("underline")),
        }
        if normalized and all(normalized[-1].get(key) == entry[key] for key in ("bold", "italic", "underline")):
            normalized[-1]["text"] = str(normalized[-1].get("text", "")) + text
        else:
            normalized.append(entry)
    return normalized


def _strip_formatted_runs(runs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    trimmed = [dict(run) for run in runs if str(run.get("text", ""))]
    while trimmed and not str(trimmed[0].get("text", "")).strip():
        trimmed.pop(0)
    while trimmed and not str(trimmed[-1].get("text", "")).strip():
        trimmed.pop()
    if trimmed:
        trimmed[0]["text"] = str(trimmed[0].get("text", "")).lstrip()
        trimmed[-1]["text"] = str(trimmed[-1].get("text", "")).rstrip()
    return _normalized_formatted_runs(trimmed)


def _consume_formatted_prefix(runs: list[dict[str, Any]], length: int) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    consumed: list[dict[str, Any]] = []
    remaining: list[dict[str, Any]] = []
    chars_left = max(length, 0)
    for run in _normalized_formatted_runs(runs):
        text = str(run.get("text", ""))
        if chars_left <= 0:
            remaining.append(dict(run))
            continue
        if len(text) <= chars_left:
            consumed.append(dict(run))
            chars_left -= len(text)
            continue
        consumed.append({**run, "text": text[:chars_left]})
        remaining.append({**run, "text": text[chars_left:]})
        chars_left = 0
    return _strip_formatted_runs(consumed), _normalized_formatted_runs(remaining)


def _sentence_text_segments(text: str) -> list[str]:
    if not text:
        return []

    def _toggle_quote_depth(current_depth: int, content: str, index: int, char: str) -> int:
        prev_is_alnum = index > 0 and content[index - 1].isalnum()
        next_is_alnum = index + 1 < len(content) and content[index + 1].isalnum()
        if char == "'" and current_depth == 0 and prev_is_alnum and not next_is_alnum:
            return current_depth
        if char in {"'", '"'} and prev_is_alnum and next_is_alnum:
            return current_depth
        if char in {"'", '"'} and current_depth > 0 and prev_is_alnum and not next_is_alnum:
            return current_depth - 1
        if char in {"'", '"'} and current_depth > 0 and not prev_is_alnum and next_is_alnum:
            return current_depth + 1
        if char in {"'", '"'}:
            return current_depth + 1 if current_depth == 0 else current_depth - 1
        if char in {"“", "‘"}:
            return current_depth + 1
        if char in {"”", "’"}:
            return max(current_depth - 1, 0)
        return current_depth

    segments: list[str] = []
    start = 0
    quote_depth = 0
    index = 0
    while index < len(text):
        char = text[index]
        if char in {"'", '"', "“", "”", "‘", "’"}:
            quote_depth = _toggle_quote_depth(quote_depth, text, index, char)

        if char in ".!?" and quote_depth == 0:
            end = index + 1
            while end < len(text) and text[end] in "\"'”’)]} ":
                end += 1
            segment = text[start:end]
            if segment:
                segments.append(segment)
            start = end
            index = end
            continue

        index += 1

    if start < len(text):
        segments.append(text[start:])
    return [segment for segment in segments if segment]


def _sentence_run_segments(runs: list[dict[str, Any]], fallback_text: str = "") -> list[list[dict[str, Any]]]:
    normalized = _normalized_formatted_runs(runs, fallback_text)
    combined_text = _formatted_runs_text(normalized)
    segments = _sentence_text_segments(combined_text)
    if len(segments) <= 1:
        return [_strip_formatted_runs(normalized)] if normalized else [[]]

    remaining = normalized
    output: list[list[dict[str, Any]]] = []
    for segment in segments:
        if not remaining:
            break
        consumed, remaining = _consume_formatted_prefix(remaining, len(segment))
        output.append(consumed)
    if remaining:
        output.append(_strip_formatted_runs(remaining))
    return [segment for segment in output if segment] or [[]]


def _formatted_run_word_count(runs: list[dict[str, Any]]) -> int:
    return len(re.findall(r"\S+", _formatted_runs_text(runs)))


def _sentence_alignment_steps(nl_count: int, id_count: int) -> list[tuple[int, int]]:
    max_group = 3
    steps: list[tuple[int, int]] = []
    for nl_step in range(1, min(max_group, nl_count) + 1):
        for id_step in range(1, min(max_group, id_count) + 1):
            steps.append((nl_step, id_step))
    steps.sort(key=lambda item: (abs(item[0] - item[1]), item[0] + item[1]))
    return steps


def _alignment_group_cost(
    nl_words: int,
    id_words: int,
    expected_ratio: float,
    nl_end: int,
    id_end: int,
    nl_total: int,
    id_total: int,
    nl_size: int,
    id_size: int,
) -> float:
    actual_ratio = (nl_words + 1.0) / (id_words + 1.0)
    ratio_cost = abs(math.log(actual_ratio / expected_ratio))
    position_cost = abs((nl_end / max(nl_total, 1)) - (id_end / max(id_total, 1))) * 6.0
    merge_cost = abs(nl_size - id_size) * 0.35
    span_cost = max(nl_size, id_size) * 0.08
    return ratio_cost + position_cost + merge_cost + span_cost


def _combine_sentence_runs(sentences: list[list[dict[str, Any]]]) -> list[dict[str, Any]]:
    combined: list[dict[str, Any]] = []
    for sentence in sentences:
        combined = _concat_formatted_runs(combined, sentence, separator=" " if combined else "")
    return _strip_formatted_runs(combined)


def _align_bilingual_sentence_pairs(
    nl_text: str,
    id_text: str,
    nl_runs: list[dict[str, Any]] | None,
    id_runs: list[dict[str, Any]] | None,
    paragraph_index: int,
) -> list[dict[str, Any]]:
    nl_sentences = _sentence_run_segments(list(nl_runs or []), nl_text)
    id_sentences = _sentence_run_segments(list(id_runs or []), id_text)
    if not nl_sentences or not id_sentences:
        return []

    nl_word_counts = [_formatted_run_word_count(sentence) for sentence in nl_sentences]
    id_word_counts = [_formatted_run_word_count(sentence) for sentence in id_sentences]
    expected_ratio = (sum(nl_word_counts) + 1.0) / (sum(id_word_counts) + 1.0)

    nl_count = len(nl_sentences)
    id_count = len(id_sentences)
    steps = _sentence_alignment_steps(nl_count, id_count)
    best_cost: dict[tuple[int, int], float] = {(0, 0): 0.0}
    best_prev: dict[tuple[int, int], tuple[int, int, int, int]] = {}

    for nl_index in range(nl_count + 1):
        for id_index in range(id_count + 1):
            state = (nl_index, id_index)
            if state not in best_cost:
                continue
            current_cost = best_cost[state]
            for nl_step, id_step in steps:
                next_nl = nl_index + nl_step
                next_id = id_index + id_step
                if next_nl > nl_count or next_id > id_count:
                    continue
                nl_words = sum(nl_word_counts[nl_index:next_nl])
                id_words = sum(id_word_counts[id_index:next_id])
                candidate_cost = current_cost + _alignment_group_cost(
                    nl_words,
                    id_words,
                    expected_ratio,
                    next_nl,
                    next_id,
                    nl_count,
                    id_count,
                    nl_step,
                    id_step,
                )
                next_state = (next_nl, next_id)
                if candidate_cost < best_cost.get(next_state, float("inf")):
                    best_cost[next_state] = candidate_cost
                    best_prev[next_state] = (nl_index, id_index, nl_step, id_step)

    final_state = (nl_count, id_count)
    if final_state not in best_prev and final_state != (0, 0):
        return []

    groups: list[dict[str, Any]] = []
    state = final_state
    while state != (0, 0):
        prev_nl, prev_id, nl_step, id_step = best_prev[state]
        nl_slice = nl_sentences[prev_nl:prev_nl + nl_step]
        id_slice = id_sentences[prev_id:prev_id + id_step]
        groups.append(
            {
                "paragraph_index": paragraph_index,
                "group_index": 0,
                "nl_sentence_indices": list(range(prev_nl + 1, prev_nl + nl_step + 1)),
                "id_sentence_indices": list(range(prev_id + 1, prev_id + id_step + 1)),
                "nl": _formatted_runs_text(_combine_sentence_runs(nl_slice)),
                "id": _formatted_runs_text(_combine_sentence_runs(id_slice)),
                "nl_runs": _combine_sentence_runs(nl_slice),
                "id_runs": _combine_sentence_runs(id_slice),
            }
        )
        state = (prev_nl, prev_id)

    groups.reverse()
    for index, group in enumerate(groups, start=1):
        group["group_index"] = index
    return groups


def _pair_adjacent_language_sections(paragraphs: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], str] | None:
    sections: list[tuple[str, list[dict[str, Any]]]] = []
    pending_unknown: list[dict[str, Any]] = []

    for block in paragraphs:
        text = normalize_whitespace(str(block.get("text", "")))
        if not text or _is_sermon_footer(text):
            continue

        lang = detect_language(text)
        if lang == "unknown":
            if sections:
                sections[-1][1].append(block)
            else:
                pending_unknown.append(block)
            continue

        if not sections or sections[-1][0] != lang:
            sections.append((lang, [*pending_unknown, block]))
            pending_unknown = []
        else:
            sections[-1][1].append(block)

    if pending_unknown or len(sections) < 2 or len(sections) % 2 != 0:
        return None

    output: list[dict[str, Any]] = []
    for index in range(0, len(sections), 2):
        left_lang, left_texts = sections[index]
        right_lang, right_texts = sections[index + 1]
        if left_lang == right_lang or len(left_texts) != len(right_texts):
            return None
        for left_block, right_block in zip(left_texts, right_texts):
            output.append(
                {
                    left_lang: normalize_whitespace(str(left_block.get("text", ""))),
                    right_lang: normalize_whitespace(str(right_block.get("text", ""))),
                    f"{left_lang}_runs": list(left_block.get("runs") or []),
                    f"{right_lang}_runs": list(right_block.get("runs") or []),
                }
            )

    if not output:
        return None

    return output, f"sectionwise_{sections[0][0]}_{sections[1][0]}"


def _pair_sermon_paragraphs(blocks: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], str]:
    paragraphs = [
        block
        for block in blocks
        if block.get("type") == "paragraph"
        and str(block.get("text", "")).strip()
        and not (block.get("bold") and ("Tema:" in str(block.get("text", "")) or "Teks:" in str(block.get("text", ""))))
    ]
    if not paragraphs:
        raise ValueError("No sermon paragraphs found in the DOCX after filtering title lines.")

    # Skip contiguous leading title/header blocks (e.g. scripture reference + sermon title).
    # Some DOCX files split the NL header into two separate blocks while the ID header
    # combines them into one block, producing an unbalanced block count that causes all
    # subsequent pairs to be misaligned and leaves a trailing unmatched block.
    # Only skip if the leading run is contiguous (stop at first non-title,
    # non-header, known-language block).
    contiguous_skip = 0
    for block in paragraphs:
        text = str(block.get("text", ""))
        if (
            looks_like_title(block)
            or _looks_like_sermon_header_line(text)
        ):
            contiguous_skip += 1
        else:
            break
    if contiguous_skip > 0:
        paragraphs = paragraphs[contiguous_skip:]
    if not paragraphs:
        raise ValueError("No sermon paragraphs found after skipping leading title blocks.")

    sectionwise_pairs = _pair_adjacent_language_sections(paragraphs)
    if sectionwise_pairs is not None:
        return sectionwise_pairs

    first_known_lang = next(
        (detect_language(normalize_whitespace(str(block.get("text", "")))) for block in paragraphs if detect_language(normalize_whitespace(str(block.get("text", "")))) in {"nl", "id"}),
        None,
    )
    if first_known_lang is None:
        raise ValueError("Could not determine the sermon paragraph language sequence.")

    expected_lang = first_known_lang
    current: dict[str, str] = {}
    current_runs: dict[str, list[dict[str, Any]]] = {}
    pairs: list[dict[str, Any]] = []

    for block in paragraphs:
        text = normalize_whitespace(str(block.get("text", "")))
        if not text or _is_sermon_footer(text):
            continue

        lang = detect_language(text)
        if lang == "unknown":
            lang = expected_lang

        if lang in current and _opposite_lang(lang) not in current:
            current[lang] = f"{current[lang]} {text}".strip()
            current_runs[lang] = _concat_formatted_runs(current_runs.get(lang, []), list(block.get("runs") or []), separator=" ")
            continue

        if lang in current and _opposite_lang(lang) in current:
            pairs.append(
                {
                    "nl": current.get("nl", ""),
                    "id": current.get("id", ""),
                    "nl_runs": current_runs.get("nl", []),
                    "id_runs": current_runs.get("id", []),
                }
            )
            current = {}
            current_runs = {}

        current[lang] = text
        current_runs[lang] = list(block.get("runs") or [])
        expected_lang = _opposite_lang(lang)

        if "nl" in current and "id" in current:
            pairs.append(
                {
                    "nl": current["nl"],
                    "id": current["id"],
                    "nl_runs": current_runs.get("nl", []),
                    "id_runs": current_runs.get("id", []),
                }
            )
            current = {}
            current_runs = {}

    if current:
        remaining = next(iter(current.values()), "")
        if remaining and not _is_sermon_footer(remaining):
            raise ValueError("Could not normalize the bilingual sermon DOCX into aligned language pairs.")

    if not pairs:
        raise ValueError("Could not normalize the bilingual sermon DOCX into aligned language pairs.")

    return pairs, f"alternating_flexible_{first_known_lang}_{_opposite_lang(first_known_lang)}"


def _pair_rows_by_language(rows: list[list[str]]) -> tuple[list[dict[str, Any]], str]:
    pairs: list[dict[str, str]] = []
    left_lang_votes: list[str] = []
    right_lang_votes: list[str] = []
    for row in rows:
        if len(row) < 2:
            continue
        left = normalize_whitespace(row[0])
        right = normalize_whitespace(row[1])
        if not left or not right:
            continue
        left_lang_votes.append(detect_language(left))
        right_lang_votes.append(detect_language(right))
        pairs.append({"left": left, "right": right})

    if not pairs:
        raise ValueError("No usable two-column bilingual rows found.")

    left_lang = "id" if left_lang_votes.count("id") > left_lang_votes.count("nl") else "nl"
    right_lang = "id" if left_lang == "nl" else "nl"
    output: list[dict[str, Any]] = []
    for pair in pairs:
        output.append({left_lang: pair["left"], right_lang: pair["right"]})
    layout = "table_nl_id" if left_lang == "nl" else "table_id_nl"
    return output, layout


def pair_bilingual_paragraphs(blocks: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], str]:
    table_rows: list[list[str]] = []
    for block in blocks:
        if block.get("type") == "table":
            table_rows.extend(block.get("rows", []))
    if table_rows:
        return _pair_rows_by_language(table_rows)

    paragraphs = [block for block in blocks if block.get("type") == "paragraph" and str(block.get("text", "")).strip()]
    if not paragraphs:
        raise ValueError("No paragraph content found in the bilingual DOCX.")

    languages = [detect_language(str(block.get("text", ""))) for block in paragraphs]

    alternating = True
    for index in range(1, len(languages)):
        if languages[index] == languages[index - 1]:
            alternating = False
            break

    if alternating and len(paragraphs) % 2 == 0 and all(lang in {"nl", "id"} for lang in languages):
        output: list[dict[str, Any]] = []
        for index in range(0, len(paragraphs), 2):
            first_text = normalize_whitespace(str(paragraphs[index]["text"]))
            second_text = normalize_whitespace(str(paragraphs[index + 1]["text"]))
            first_lang = languages[index]
            second_lang = languages[index + 1]
            if first_lang == second_lang or "unknown" in {first_lang, second_lang}:
                raise ValueError("Could not confidently pair alternating bilingual paragraphs.")
            output.append(
                {
                    first_lang: first_text,
                    second_lang: second_text,
                    f"{first_lang}_runs": list(paragraphs[index].get("runs") or []),
                    f"{second_lang}_runs": list(paragraphs[index + 1].get("runs") or []),
                }
            )
        layout = f"alternating_{languages[0]}_{languages[1]}"
        return output, layout

    sections: list[tuple[str, list[dict[str, Any]]]] = []
    for block, lang in zip(paragraphs, languages):
        if lang == "unknown":
            continue
        if not sections or sections[-1][0] != lang:
            sections.append((lang, [block]))
        else:
            sections[-1][1].append(block)

    if len(sections) == 2 and len(sections[0][1]) == len(sections[1][1]):
        output = []
        left_lang, left_blocks = sections[0]
        right_lang, right_blocks = sections[1]
        for left, right in zip(left_blocks, right_blocks):
            output.append(
                {
                    left_lang: normalize_whitespace(str(left["text"])),
                    right_lang: normalize_whitespace(str(right["text"])),
                    f"{left_lang}_runs": list(left.get("runs") or []),
                    f"{right_lang}_runs": list(right.get("runs") or []),
                }
            )
        return output, f"sequential_{left_lang}_{right_lang}"

    raise ValueError("Could not normalize the bilingual DOCX into aligned language pairs.")


def _split_title_and_body(text: str) -> tuple[str, str]:
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    if not lines:
        return "", ""
    if len(lines) == 1:
        return lines[0], ""
    return lines[0], "\n".join(lines[1:]).strip()


def _split_runs_at_first_newline(runs: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    title_runs: list[dict[str, Any]] = []
    body_runs: list[dict[str, Any]] = []
    seen_newline = False
    for run in runs:
        text = str(run.get("text", ""))
        if not text:
            continue
        if not seen_newline and "\n" in text:
            before, after = text.split("\n", 1)
            if before:
                title_runs.append({**run, "text": before})
            if after:
                body_runs.append({**run, "text": after})
            seen_newline = True
            continue
        if seen_newline:
            body_runs.append(dict(run))
        else:
            title_runs.append(dict(run))
    return title_runs, body_runs


def _join_formatted_run_blocks(blocks: list[list[dict[str, Any]]], separator: str = "\n") -> list[dict[str, Any]]:
    output: list[dict[str, Any]] = []
    for block in blocks:
        block_runs = [dict(run) for run in block if str(run.get("text", ""))]
        if not block_runs:
            continue
        if output and separator:
            output = _concat_formatted_runs(output, [{"text": separator, "bold": False, "italic": False, "underline": False}], separator="")
        output = _concat_formatted_runs(output, block_runs, separator="")
    return output


def _topics_from_blocks(blocks: list[dict[str, Any]]) -> list[dict[str, Any]]:
    topics: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None
    for block in blocks:
        raw_text = str(block.get("text", "")).strip()
        if not raw_text:
            continue

        inline_title = ""
        inline_body = ""
        inline_title_runs: list[dict[str, Any]] = []
        inline_body_runs: list[dict[str, Any]] = []
        if "\n" in raw_text and block.get("bold"):
            candidate_title, candidate_body = _split_title_and_body(raw_text)
            if candidate_title and candidate_body:
                inline_title = normalize_whitespace(candidate_title)
                inline_body = normalize_whitespace(candidate_body)
            inline_title_runs, inline_body_runs = _split_runs_at_first_newline(list(block.get("runs") or []))

        text = inline_title or normalize_whitespace(raw_text)
        if not text:
            continue
        closing = text.lower().startswith(("tot zover", "sekian warta", "sekian pengumuman"))
        title_block = looks_like_title({**block, "text": text})
        if current is None or inline_title or title_block or closing:
            if current is not None:
                current["body"] = "\n".join(current["body_lines"]).strip()
                current["body_runs"] = _join_formatted_run_blocks(current.get("body_run_blocks", []))
                current.pop("body_lines", None)
                current.pop("body_run_blocks", None)
                topics.append(current)
            current = {
                "title": text if inline_title or title_block or closing else "",
                "title_runs": inline_title_runs if inline_title else list(block.get("runs") or []) if (title_block or closing) else [],
                "body_lines": [] if inline_title or title_block or closing else [text],
                "body_run_blocks": [] if inline_title or title_block or closing else [list(block.get("runs") or [])],
                "is_closing": closing,
            }
            if closing:
                current["body_lines"] = [text]
                current["body_run_blocks"] = [list(block.get("runs") or [])]
            elif inline_body:
                current["body_lines"] = [inline_body]
                current["body_run_blocks"] = [inline_body_runs]
            continue

        current.setdefault("body_lines", []).append(text)
        current.setdefault("body_run_blocks", []).append(list(block.get("runs") or []))

    if current is not None:
        current["body"] = "\n".join(current["body_lines"]).strip()
        current["body_runs"] = _join_formatted_run_blocks(current.get("body_run_blocks", []))
        current.pop("body_lines", None)
        current.pop("body_run_blocks", None)
        topics.append(current)

    if any(not topic.get("title") and topic.get("body") for topic in topics):
        raise ValueError("At least one announcement topic is missing a recognizable title line.")
    return topics


def _renderable_announcement_topics(topics: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return [
        topic
        for topic in topics
        if topic.get("body") or topic.get("is_closing")
    ]


def normalize_announcements_docx(docx_path: str | Path) -> dict[str, Any]:
    path = Path(docx_path)
    blocks = extract_docx_blocks(path)
    media = extract_docx_media(path)

    table_rows: list[list[str]] = []
    for block in blocks:
        if block.get("type") == "table":
            table_rows.extend(block.get("rows", []))

    if table_rows:
        paired_rows, layout = _pair_rows_by_language(table_rows)
        topics = []
        for row in paired_rows:
            title_nl, body_nl = _split_title_and_body(row.get("nl", ""))
            title_id, body_id = _split_title_and_body(row.get("id", ""))
            topics.append(
                {
                    "topic_id": slugify(title_nl or title_id),
                    "title_nl": title_nl,
                    "title_id": title_id,
                    "body_nl": body_nl,
                    "body_id": body_id,
                    "title_nl_runs": [],
                    "title_id_runs": [],
                    "body_nl_runs": [],
                    "body_id_runs": [],
                    "poster": {"file": None, "placement": "none"},
                    "is_closing": False,
                }
            )
        return {"kind": "announcements", "source_layout": layout, "topics": topics, "embedded_images": media}

    paragraphs = [block for block in blocks if block.get("type") == "paragraph" and str(block.get("text", "")).strip()]
    languages = [detect_language(str(block.get("text", ""))) for block in paragraphs]
    sections: list[tuple[str, list[dict[str, Any]]]] = []
    pending_unknown: list[dict[str, Any]] = []
    for block, lang in zip(paragraphs, languages):
        if lang == "unknown":
            if sections:
                sections[-1][1].append(block)
            else:
                pending_unknown.append(block)
            continue
        if not sections or sections[-1][0] != lang:
            sections.append((lang, [*pending_unknown, block]))
            pending_unknown = []
        else:
            sections[-1][1].append(block)

    if len(sections) != 2:
        raise ValueError("Announcements DOCX is ambiguous; expected two language sections or a two-column table.")

    left_lang, left_blocks = sections[0]
    right_lang, right_blocks = sections[1]
    left_topics = _renderable_announcement_topics(_topics_from_blocks(left_blocks))
    right_topics = _renderable_announcement_topics(_topics_from_blocks(right_blocks))
    if len(left_topics) != len(right_topics):
        raise ValueError("Announcement topic counts differ between languages.")

    topics: list[dict[str, Any]] = []
    for left_topic, right_topic in zip(left_topics, right_topics):
        topics.append(
            {
                "topic_id": slugify(left_topic.get("title") or right_topic.get("title") or "announcement"),
                f"title_{left_lang}": left_topic.get("title", ""),
                f"title_{right_lang}": right_topic.get("title", ""),
                f"body_{left_lang}": left_topic.get("body", ""),
                f"body_{right_lang}": right_topic.get("body", ""),
                f"title_{left_lang}_runs": left_topic.get("title_runs", []),
                f"title_{right_lang}_runs": right_topic.get("title_runs", []),
                f"body_{left_lang}_runs": left_topic.get("body_runs", []),
                f"body_{right_lang}_runs": right_topic.get("body_runs", []),
                "poster": {"file": None, "placement": "none"},
                "is_closing": bool(left_topic.get("is_closing") or right_topic.get("is_closing")),
            }
        )

    return {
        "kind": "announcements",
        "source_layout": f"sequential_{left_lang}_{right_lang}",
        "topics": topics,
        "embedded_images": media,
    }


def normalize_sermon_docx(docx_path: str | Path) -> dict[str, Any]:
    path = Path(docx_path)
    blocks = extract_docx_blocks(path)
    metadata = _extract_sermon_metadata(blocks)
    try:
        pairs, layout = pair_bilingual_paragraphs(blocks)
    except ValueError:
        pairs, layout = _pair_sermon_paragraphs(blocks)

    normalized_pairs: list[dict[str, Any]] = []
    for index, pair in enumerate(pairs, start=1):
        sentence_pairs = _align_bilingual_sentence_pairs(
            join_lines(pair.get("nl")),
            join_lines(pair.get("id")),
            pair.get("nl_runs") or [],
            pair.get("id_runs") or [],
            paragraph_index=index,
        )
        normalized_pairs.append(
            {
                "paragraph_index": index,
                "nl": join_lines(pair.get("nl")),
                "id": join_lines(pair.get("id")),
                **({"nl_runs": pair.get("nl_runs")} if pair.get("nl_runs") else {}),
                **({"id_runs": pair.get("id_runs")} if pair.get("id_runs") else {}),
                **({"sentence_pairs": sentence_pairs} if sentence_pairs else {}),
            }
        )

    return {
        "kind": "sermon",
        "source_layout": layout,
        **metadata,
        "pairs": normalized_pairs,
        "embedded_images": extract_docx_media(path),
        "video_urls": extract_video_urls(path, blocks),
    }
