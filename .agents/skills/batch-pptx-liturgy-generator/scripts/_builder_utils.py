from __future__ import annotations

from copy import deepcopy
from pathlib import Path
import re
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt

from _batch_common import (
    DEFAULT_COMPONENT_DIR,
    REPO_ROOT,
    TEMPLATE_DIR,
    choose_lang_value,
    join_lines,
    normalize_whitespace,
    opposite_lang,
    repo_path,
    resolve_template_path,
    write_json,
)
from _pptx_utils import (
    add_picture_fit,
    append_slide,
    clear_all_slides,
    copy_pptx_template,
    delete_slide,
    duplicate_slide_in_pptx,
    find_shapes_with_token,
    load_presentation,
    replace_notes_placeholders,
    replace_placeholder_by_shape_text,
    replace_placeholders_in_slide,
    replace_text_placeholders_in_pptx_xml,
    save_presentation,
    set_notes_text,
    set_shape_text,
    set_slide_hidden,
)


WARNING_TEXT = "⚠️ TEKST ONTBREEKT — controleer dit voor de dienst"
GOLD = RGBColor(0xFF, 0xC0, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
ANNOUNCEMENT_WORD_LIMIT = 60
ANNOUNCEMENT_HARD_LIMIT = 70
SCRIPTURE_WORD_LIMIT = 40
SCRIPTURE_TWO_LECTOR_WORD_LIMIT = 70
SCRIPTURE_REFERENCE_FONT_SIZE = 40
BOLD_MARKER_RE = re.compile(r"\*\*(.+?)\*\*")
URL_ONLY_RE = re.compile(r"^https?://\S+$", re.IGNORECASE)
POSTER_REMINDER_TITLE = "Poster handmatig toevoegen"
POSTER_REMINDER_BODY = "Download de poster handmatig voor de definitieve versie."


def _resolved_output(path_like: str | Path) -> Path:
    resolved = repo_path(path_like)
    if resolved is None:
        raise ValueError("Output path is required.")
    return resolved


def _component_provenance(output_path: Path, slide_count: int) -> dict[str, Any]:
    return {
        "component": str(output_path),
        "slides": [
            {
                "component": str(output_path),
                "component_slide_no": index,
            }
            for index in range(1, slide_count + 1)
        ],
    }


def _save_component(prs: Presentation, output_path: str | Path, provenance_path: str | Path | None = None) -> tuple[Path, dict[str, Any]]:
    resolved_output = _resolved_output(output_path)
    save_presentation(prs, resolved_output)
    provenance = _component_provenance(resolved_output, len(prs.slides))
    if provenance_path is not None:
        write_json(provenance, provenance_path)
    return resolved_output, provenance


def _finalize_existing_component(output_path: str | Path, provenance_path: str | Path | None = None) -> tuple[Path, dict[str, Any]]:
    resolved_output = _resolved_output(output_path)
    provenance = _component_provenance(resolved_output, len(load_presentation(resolved_output).slides))
    if provenance_path is not None:
        write_json(provenance, provenance_path)
    return resolved_output, provenance


def _warning_only_verses(verses: list[dict[str, Any]] | None) -> bool:
    texts = [normalize_whitespace(str(verse.get("text", ""))) for verse in (verses or []) if str(verse.get("text", "")).strip()]
    return bool(texts) and all(text == WARNING_TEXT for text in texts)


def _warning_only_scripture_entry(entry: dict[str, Any]) -> bool:
    verses_nl = entry.get("verses_nl") or []
    verses_id = entry.get("verses_id") or []
    return _warning_only_verses(verses_nl) and _warning_only_verses(verses_id)


def _duplicate_slide_copies(output_path: str | Path, source_slide_index: int, insert_after_index: int, copies: int) -> None:
    for _ in range(max(copies, 0)):
        duplicate_slide_in_pptx(output_path, source_slide_index=source_slide_index, insert_after_index=insert_after_index)


def _blank_from_template(template_path: str | Path) -> tuple[Presentation, Presentation]:
    source = load_presentation(template_path)
    dest = Presentation(str(template_path))
    clear_all_slides(dest)
    return source, dest


def _fill_all_slides(prs: Presentation, replacements: dict[str, Any], split_placeholders: dict[str, str] | None = None) -> None:
    for slide in prs.slides:
        replace_placeholders_in_slide(slide, replacements, clear_unknown=False)
        if split_placeholders:
            for token, value in split_placeholders.items():
                replace_placeholder_by_shape_text(slide, token, value)


def _fill_notes(slide, text: str | None = None, replacements: dict[str, Any] | None = None) -> None:
    if text is not None:
        set_notes_text(slide, text)
        return
    if replacements:
        replace_notes_placeholders(slide, replacements, clear_unknown=False)


def _format_intro_music_entries(value: Any) -> list[str]:
    if value is None:
        return []

    entries = value if isinstance(value, (list, tuple)) else [value]
    formatted: list[str] = []
    for entry in entries:
        normalized = normalize_whitespace(str(entry))
        if not normalized:
            continue

        parts = re.split(r",\s*(?=[^,:]+:)", normalized)
        for part in parts:
            item = normalize_whitespace(part)
            if not item:
                continue
            instrument, separator, name = item.partition(":")
            if separator and instrument.strip() and name.strip():
                formatted.append(f"{normalize_whitespace(name)} ({normalize_whitespace(instrument)})")
            else:
                formatted.append(item)
    return formatted


def _with_trailing_blank_separator(value: Any) -> str:
    lines = join_lines(value)
    if not lines:
        return ""
    return f"{lines}\n"


def _list_lines(value: Any) -> list[str]:
    if value is None:
        return []
    values = value if isinstance(value, (list, tuple)) else [value]
    lines: list[str] = []
    for item in values:
        normalized = normalize_whitespace(str(item))
        if not normalized:
            continue
        lines.extend(line for line in normalized.splitlines() if line.strip())
    return lines


def _plain_paragraph_runs(lines: list[str]) -> list[list[dict[str, Any]]]:
    return [[{"text": line}] if line else [] for line in lines]


def _intro_role_slot_text(value: Any) -> str:
    return ", ".join(_list_lines(value))


def _intro_assignment_paragraphs(section_specs: list[dict[str, Any]]) -> tuple[list[list[dict[str, Any]]], list[int]]:
    paragraphs: list[list[dict[str, Any]]] = [
        [{"text": "Vandaag hebben een taak", "template_paragraph_index": 0, "template_run_index": 0}],
        [{"text": "Hari ini yang bertugas", "template_paragraph_index": 1, "template_run_index": 0}],
        [],
    ]
    paragraph_indices = [0, 1, 2]

    for section in section_specs:
        blank_before = section.get("blank_before")
        if blank_before is not None:
            paragraphs.append([])
            paragraph_indices.append(int(blank_before))

        label_index = int(section["label_index"])
        paragraphs.append(
            [{
                "text": str(section["label"]),
                "template_paragraph_index": label_index,
                "template_run_index": int(section.get("label_run_index", 0)),
            }]
        )
        paragraph_indices.append(label_index)

        values = list(section.get("values") or [])
        value_indices = [int(index) for index in (section.get("value_indices") or [])]
        if not value_indices:
            value_indices = [int(section["value_index"])]
        if not values:
            values = [""]

        for value_index, value in enumerate(values):
            template_paragraph_index = value_indices[min(value_index, len(value_indices) - 1)]
            paragraphs.append(
                [{
                    "text": str(value),
                    "template_paragraph_index": template_paragraph_index,
                    "template_run_index": int(section.get("value_run_index", 0)),
                }] if value else []
            )
            paragraph_indices.append(template_paragraph_index)

    return paragraphs, paragraph_indices


def _render_intro_assignment_slides(prs: Presentation, intro: dict[str, Any]) -> None:
    assignments = [
        (
            "{MUZIEKALEBEGELEIDING}",
            [
                {"label": "Muziek:", "label_index": 3, "values": _format_intro_music_entries(intro.get("muzikale_begeleiding")), "value_indices": [4]},
                {"label": "Voorzangers:", "label_index": 5, "values": _list_lines(intro.get("voorzangers")), "value_indices": [6]},
            ],
        ),
        (
            "{LECTOR1}",
            [
                {
                    "label": "Lector:",
                    "label_index": 3,
                    "values": [*_list_lines(intro.get("lector1")), *_list_lines(intro.get("lector2"))],
                    "value_indices": [4],
                },
                {
                    "blank_before": 5,
                    "label": "Kindernevendienst:",
                    "label_index": 6,
                    "values": [
                        _intro_role_slot_text(intro.get("knd_maranatha")),
                        _intro_role_slot_text(intro.get("knd_agape")),
                        _intro_role_slot_text(intro.get("knd_shalom")),
                    ],
                    "value_indices": [7, 8, 9],
                },
            ],
        ),
        (
            "{GELUID}",
            [
                {"label": "Geluid:", "label_index": 3, "values": _list_lines(intro.get("geluid")), "value_indices": [4]},
                {"blank_before": 5, "label": "Beamer:", "label_index": 6, "values": _list_lines(intro.get("beamer")), "value_indices": [7]},
            ],
        ),
        (
            "{PREEKVERTALING}",
            [
                {"label": "Preekvertaling:", "label_index": 3, "values": _list_lines(intro.get("preekvertaling")), "value_indices": [4]},
                {"blank_before": 5, "label": "Ontvangstteam: ", "label_index": 6, "values": _list_lines(intro.get("ontvangstteam")), "value_indices": [7]},
            ],
        ),
        (
            "{KOFFIEDIENST}",
            [{"label": "Koffiedienst: ", "label_index": 3, "values": _list_lines(intro.get("koffiedienst")), "value_indices": [4]}],
        ),
    ]

    for token, section_specs in assignments:
        for slide in prs.slides:
            shape = _shape_with_token(slide.shapes, token)
            if shape is None:
                continue
            paragraphs, paragraph_indices = _intro_assignment_paragraphs(section_specs)
            _render_paragraph_runs_to_shape(shape, paragraphs, paragraph_template_indices=paragraph_indices)
            break


def _paragraph_lines(text: str) -> list[str]:
    return [line.rstrip() for line in str(text).splitlines()] or [""]


def _chunk_lines(lines: list[str], max_lines: int) -> list[list[str]]:
    if not lines:
        return [[""]]
    return [lines[index : index + max_lines] for index in range(0, len(lines), max_lines)]


def _word_count(text: str) -> int:
    return len(re.findall(r"\S+", text))


def _scripture_entry_word_count(verse: dict[str, str]) -> int:
    count = _word_count(str(verse.get("text", "")))
    if str(verse.get("num", "")).strip():
        count += 1
    return count


def _split_sentences(text: str) -> list[str]:
    pieces = re.split(r"(?<=[.!?])\s+", normalize_whitespace(text))
    return [piece.strip() for piece in pieces if piece.strip()]


def split_text_by_word_limit(text: str, target: int = 60, hard: int = 70) -> list[str]:
    normalized = normalize_whitespace(text)
    if _word_count(normalized) <= target:
        return [normalized]

    sentences = _split_sentences(normalized)
    if not sentences:
        return [normalized]

    chunks: list[str] = []
    current: list[str] = []
    current_words = 0
    for sentence in sentences:
        sentence_words = _word_count(sentence)
        if sentence_words > hard:
            if current:
                chunks.append(" ".join(current).strip())
                current = []
                current_words = 0
            words = sentence.split()
            while words:
                chunk_words = words[:target]
                chunks.append(" ".join(chunk_words))
                words = words[target:]
            continue

        if current and current_words + sentence_words > target:
            chunks.append(" ".join(current).strip())
            current = [sentence]
            current_words = sentence_words
        else:
            current.append(sentence)
            current_words += sentence_words

    if current:
        chunks.append(" ".join(current).strip())
    return chunks or [normalized]


def _formatted_runs_text(runs: list[dict[str, Any]]) -> str:
    return "".join(str(run.get("text", "")) for run in runs)


def _normalized_formatted_runs(runs: list[dict[str, Any]] | None, fallback_text: str = "") -> list[dict[str, Any]]:
    source = runs or ([{"text": fallback_text}] if fallback_text else [])
    normalized: list[dict[str, Any]] = []
    for run in source:
        text = str(run.get("text", ""))
        if not text:
            continue
        entry = {"text": text, "quote": bool(run.get("quote"))}
        for key in ("bold", "italic", "underline"):
            if key in run and run.get(key) is not None:
                entry[key] = bool(run.get(key))
        for key in ("color", "font_size", "baseline", "template_paragraph_index", "template_run_index"):
            if run.get(key) is not None:
                entry[key] = run.get(key)
        if normalized and all(normalized[-1].get(key) == entry.get(key) for key in ("bold", "italic", "underline", "quote", "color", "font_size", "baseline", "template_paragraph_index", "template_run_index")):
            normalized[-1]["text"] = str(normalized[-1].get("text", "")) + text
        else:
            normalized.append(entry)
    return normalized


def _concat_formatted_runs(left: list[dict[str, Any]], right: list[dict[str, Any]], separator: str = " ") -> list[dict[str, Any]]:
    output = [dict(run) for run in _normalized_formatted_runs(left)]
    right_runs = [dict(run) for run in _normalized_formatted_runs(right)]
    if output and right_runs and separator:
        output.append({"text": separator, "bold": False, "italic": False, "underline": False, "quote": False})
    output.extend(right_runs)
    return _normalized_formatted_runs(output)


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


def _formatted_run_word_count(runs: list[dict[str, Any]]) -> int:
    return _word_count(_formatted_runs_text(runs))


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


def _quote_aware_fallback_runs(text: str) -> list[dict[str, Any]]:
    if not text:
        return []

    runs: list[dict[str, Any]] = []
    buffer: list[str] = []
    quote_depth = 0

    def flush(current_quote: bool) -> None:
        if not buffer:
            return
        runs.append(
            {
                "text": "".join(buffer),
                "bold": False,
                "italic": False,
                "underline": False,
                "quote": current_quote,
            }
        )
        buffer.clear()

    for index, char in enumerate(text):
        if char in {"'", '"', "“", "”", "‘", "’"}:
            next_depth = _toggle_quote_depth(quote_depth, text, index, char)
            if quote_depth == 0 and next_depth > 0:
                flush(False)
                buffer.append(char)
                quote_depth = next_depth
                continue
            buffer.append(char)
            if quote_depth > 0 and next_depth == 0:
                quote_depth = next_depth
                flush(True)
                continue
            quote_depth = next_depth
            continue

        buffer.append(char)

    flush(quote_depth > 0)
    return _normalized_formatted_runs(runs)


def _sermon_runs_or_fallback(runs: list[dict[str, Any]] | None, fallback_text: str) -> list[dict[str, Any]]:
    normalized = _normalized_formatted_runs(runs)
    if normalized:
        return normalized
    return _quote_aware_fallback_runs(fallback_text)


def _sentence_text_segments(text: str) -> list[str]:
    if not text:
        return []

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


def _sentence_run_segments(runs: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    normalized = _normalized_formatted_runs(runs)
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


def _sentence_chunks_from_runs(runs: list[dict[str, Any]], target: int) -> list[list[dict[str, Any]]]:
    sentences = _sentence_run_segments(runs)
    if not sentences:
        return [[]]

    chunks: list[list[dict[str, Any]]] = []
    current: list[dict[str, Any]] = []
    current_words = 0
    for sentence_runs in sentences:
        sentence_words = _formatted_run_word_count(sentence_runs)
        if current and current_words + sentence_words > target:
            chunks.append(_strip_formatted_runs(current))
            current = [*sentence_runs]
            current_words = sentence_words
        else:
            current = _concat_formatted_runs(current, sentence_runs, separator=" " if current else "")
            current_words += sentence_words
    if current:
        chunks.append(_strip_formatted_runs(current))
    return chunks or [[]]


def _aligned_sentence_chunks_from_runs(
    slide_runs: list[dict[str, Any]],
    notes_runs: list[dict[str, Any]],
    target: int,
) -> list[tuple[list[dict[str, Any]], list[dict[str, Any]]]] | None:
    slide_sentences = _sentence_run_segments(slide_runs)
    notes_sentences = _sentence_run_segments(notes_runs)
    if not slide_sentences or not notes_sentences or len(slide_sentences) != len(notes_sentences):
        return None

    chunks: list[tuple[list[dict[str, Any]], list[dict[str, Any]]]] = []
    current_slide: list[dict[str, Any]] = []
    current_notes: list[dict[str, Any]] = []
    slide_words = 0
    notes_words = 0
    for slide_sentence, notes_sentence in zip(slide_sentences, notes_sentences):
        next_slide_words = _formatted_run_word_count(slide_sentence)
        next_notes_words = _formatted_run_word_count(notes_sentence)
        if current_slide and (slide_words + next_slide_words > target or notes_words + next_notes_words > target):
            chunks.append((_strip_formatted_runs(current_slide), _strip_formatted_runs(current_notes)))
            current_slide = []
            current_notes = []
            slide_words = 0
            notes_words = 0

        current_slide = _concat_formatted_runs(current_slide, slide_sentence, separator=" " if current_slide else "")
        current_notes = _concat_formatted_runs(current_notes, notes_sentence, separator=" " if current_notes else "")
        slide_words += next_slide_words
        notes_words += next_notes_words

    if current_slide or current_notes:
        chunks.append((_strip_formatted_runs(current_slide), _strip_formatted_runs(current_notes)))
    return chunks or None


def _sentence_partition_boundaries(sentence_words: list[int], chunk_count: int) -> list[int]:
    if chunk_count <= 1:
        return [len(sentence_words)]
    if not sentence_words:
        return [0 for _ in range(chunk_count)]
    if len(sentence_words) <= chunk_count:
        boundaries = list(range(1, len(sentence_words) + 1))
        while len(boundaries) < chunk_count:
            boundaries.append(len(sentence_words))
        return boundaries

    boundaries: list[int] = []
    sentence_index = 0
    for chunk_index in range(chunk_count):
        remaining_chunks = chunk_count - chunk_index
        remaining_sentence_count = len(sentence_words) - sentence_index
        if remaining_sentence_count <= remaining_chunks:
            sentence_index += 1
            boundaries.append(sentence_index)
            continue

        target_words = (sum(sentence_words[sentence_index:]) + remaining_chunks - 1) // remaining_chunks
        current_words = 0
        chunk_start = sentence_index
        while sentence_index < len(sentence_words):
            next_words = sentence_words[sentence_index]
            sentences_left_after = len(sentence_words) - (sentence_index + 1)
            if current_words and current_words + next_words > target_words and sentences_left_after >= remaining_chunks - 1:
                break
            current_words += next_words
            sentence_index += 1
            if len(sentence_words) - sentence_index == remaining_chunks - 1:
                break

        if sentence_index == chunk_start:
            sentence_index += 1
        boundaries.append(sentence_index)

    if boundaries:
        boundaries[-1] = len(sentence_words)
    while len(boundaries) < chunk_count:
        boundaries.append(len(sentence_words))
    return boundaries


def _chunks_from_sentence_boundaries(sentences: list[list[dict[str, Any]]], boundaries: list[int]) -> list[list[dict[str, Any]]]:
    chunks: list[list[dict[str, Any]]] = []
    start = 0
    for boundary in boundaries:
        end = max(start, min(boundary, len(sentences)))
        combined: list[dict[str, Any]] = []
        for sentence in sentences[start:end]:
            combined = _concat_formatted_runs(combined, sentence, separator=" " if combined else "")
        chunks.append(_strip_formatted_runs(combined))
        start = end
    return chunks


def _partition_sentence_runs_by_anchor(
    runs: list[dict[str, Any]],
    anchor_boundaries: list[int],
    anchor_sentence_count: int,
) -> list[list[dict[str, Any]]]:
    chunk_count = len(anchor_boundaries)
    if chunk_count <= 1:
        return [_strip_formatted_runs(_normalized_formatted_runs(runs))]

    sentences = _sentence_run_segments(runs)
    if not sentences or len(sentences) < chunk_count or anchor_sentence_count <= 0:
        return _partition_sentence_runs_to_count(runs, chunk_count)

    mapped_boundaries: list[int] = []
    previous = 0
    for index, boundary in enumerate(anchor_boundaries[:-1]):
        ratio = boundary / anchor_sentence_count
        target = int((ratio * len(sentences)) + 0.5)
        min_allowed = previous + 1
        max_allowed = len(sentences) - (chunk_count - index - 1)
        mapped = max(min_allowed, min(target, max_allowed))
        mapped_boundaries.append(mapped)
        previous = mapped
    mapped_boundaries.append(len(sentences))
    return _chunks_from_sentence_boundaries(sentences, mapped_boundaries)


def _partition_sentence_runs_to_count(runs: list[dict[str, Any]], chunk_count: int) -> list[list[dict[str, Any]]]:
    sentences = _sentence_run_segments(runs)
    if chunk_count <= 1:
        return [_strip_formatted_runs(_normalized_formatted_runs(runs))]
    if not sentences:
        return [[] for _ in range(chunk_count)]
    if len(sentences) <= chunk_count:
        chunks = [sentence for sentence in sentences]
        while len(chunks) < chunk_count:
            chunks.append([])
        return chunks

    sentence_words = [_formatted_run_word_count(sentence) for sentence in sentences]
    boundaries = _sentence_partition_boundaries(sentence_words, chunk_count)
    return _chunks_from_sentence_boundaries(sentences, boundaries)


def _aligned_formatted_chunks(
    slide_text: str,
    notes_text: str,
    slide_runs: list[dict[str, Any]] | None,
    notes_runs: list[dict[str, Any]] | None,
    target: int = 60,
    hard: int = 70,
) -> list[tuple[list[dict[str, Any]], list[dict[str, Any]]]]:
    normalized_slide_runs = _normalized_formatted_runs(slide_runs, slide_text)
    normalized_notes_runs = _normalized_formatted_runs(notes_runs, notes_text)
    aligned_sentence_chunks = _aligned_sentence_chunks_from_runs(normalized_slide_runs, normalized_notes_runs, target=target)
    if aligned_sentence_chunks is not None:
        return aligned_sentence_chunks
    slide_chunk_count = len(_sentence_chunks_from_runs(normalized_slide_runs, target=target))
    notes_chunk_count = len(_sentence_chunks_from_runs(normalized_notes_runs, target=target))
    chunk_count = max(slide_chunk_count, notes_chunk_count, 1)
    slide_sentences = _sentence_run_segments(normalized_slide_runs)
    slide_sentence_words = [_formatted_run_word_count(sentence) for sentence in slide_sentences]
    slide_boundaries = _sentence_partition_boundaries(slide_sentence_words, chunk_count)
    slide_chunks = _chunks_from_sentence_boundaries(slide_sentences, slide_boundaries)
    notes_chunks = _partition_sentence_runs_by_anchor(
        normalized_notes_runs,
        slide_boundaries,
        len(slide_sentences),
    )
    return list(zip(slide_chunks, notes_chunks))


def _formatted_run_tokens(runs: list[dict[str, Any]]) -> list[tuple[dict[str, Any], int]]:
    tokens: list[tuple[dict[str, Any], int]] = []
    for run in _normalized_formatted_runs(runs):
        for match in re.finditer(r"\S+\s*|\s+", str(run.get("text", ""))):
            token_text = match.group(0)
            if not token_text:
                continue
            tokens.append(({**run, "text": token_text}, _word_count(token_text)))
    return tokens


def _chunk_formatted_runs_by_word_limit(runs: list[dict[str, Any]], target: int) -> list[list[dict[str, Any]]]:
    normalized = _normalized_formatted_runs(runs)
    if not normalized:
        return [[]]

    chunks: list[list[dict[str, Any]]] = []
    current: list[dict[str, Any]] = []
    current_words = 0
    for token_run, token_words in _formatted_run_tokens(normalized):
        if current and token_words and current_words + token_words > target:
            chunks.append(_strip_formatted_runs(current))
            current = []
            current_words = 0

        current.append(token_run)
        current_words += token_words

    if current:
        chunks.append(_strip_formatted_runs(current))
    return chunks or [_strip_formatted_runs(normalized)]


def _partition_formatted_runs_to_count_by_words(runs: list[dict[str, Any]], chunk_count: int) -> list[list[dict[str, Any]]]:
    normalized = _normalized_formatted_runs(runs)
    if chunk_count <= 1:
        return [_strip_formatted_runs(normalized)]
    if not normalized:
        return [[] for _ in range(chunk_count)]

    tokens = _formatted_run_tokens(normalized)
    total_words = sum(word_count for _token_run, word_count in tokens)
    if total_words <= 0:
        chunks = [_strip_formatted_runs(normalized)]
        while len(chunks) < chunk_count:
            chunks.append([])
        return chunks

    effective_chunk_count = min(chunk_count, total_words)
    boundaries = [
        ((total_words * (index + 1)) + effective_chunk_count - 1) // effective_chunk_count
        for index in range(effective_chunk_count)
    ]

    chunks: list[list[dict[str, Any]]] = []
    current: list[dict[str, Any]] = []
    words_seen = 0
    boundary_index = 0
    for token_run, token_words in tokens:
        current.append(token_run)
        words_seen += token_words
        if boundary_index < len(boundaries) and words_seen >= boundaries[boundary_index]:
            chunks.append(_strip_formatted_runs(current))
            current = []
            boundary_index += 1

    if current:
        if chunks:
            chunks[-1] = _normalized_formatted_runs([*chunks[-1], *current])
        else:
            chunks.append(_strip_formatted_runs(current))

    while len(chunks) < chunk_count:
        chunks.append([])
    return chunks[:chunk_count]


def _split_runs_into_paragraphs(runs: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    paragraphs: list[list[dict[str, Any]]] = [[]]
    for run in _normalized_formatted_runs(runs):
        parts = str(run.get("text", "")).split("\n")
        for index, part in enumerate(parts):
            if part:
                paragraphs[-1].append({**run, "text": part})
            if index < len(parts) - 1:
                paragraphs.append([])
    return [_strip_formatted_runs(paragraph) for paragraph in paragraphs] or [[]]


def _shape_with_token(shapes, token: str):
    for shape in shapes:
        if getattr(shape, "has_text_frame", False) and token in shape.text:
            return shape
    return None


def _template_run_properties(shape):
    if not getattr(shape, "has_text_frame", False):
        return None
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            r_pr = getattr(run._r, "rPr", None)
            if r_pr is not None:
                return deepcopy(r_pr)
    return None


def _template_paragraph_properties(shape) -> list[Any | None]:
    if not getattr(shape, "has_text_frame", False):
        return []
    properties: list[Any | None] = []
    for paragraph in shape.text_frame.paragraphs:
        p_pr = getattr(paragraph._p, "pPr", None)
        properties.append(deepcopy(p_pr) if p_pr is not None else None)
    return properties


def _template_run_properties_by_paragraph(shape) -> list[list[Any | None]]:
    if not getattr(shape, "has_text_frame", False):
        return []
    paragraph_runs: list[list[Any | None]] = []
    for paragraph in shape.text_frame.paragraphs:
        run_properties: list[Any | None] = []
        for run in paragraph.runs:
            r_pr = getattr(run._r, "rPr", None)
            run_properties.append(deepcopy(r_pr) if r_pr is not None else None)
        paragraph_runs.append(run_properties)
    return paragraph_runs


def _apply_template_run_properties(run, template_r_pr) -> None:
    if template_r_pr is None:
        return
    existing = getattr(run._r, "rPr", None)
    if existing is not None:
        run._r.remove(existing)
    run._r.insert(0, deepcopy(template_r_pr))


def _apply_template_paragraph_properties(paragraph, template_p_pr) -> None:
    if template_p_pr is None:
        return
    existing = getattr(paragraph._p, "pPr", None)
    if existing is not None:
        paragraph._p.remove(existing)
    paragraph._p.insert(0, deepcopy(template_p_pr))


def _style_run_from_spec(run, run_spec: dict[str, Any], q4: str = "default") -> None:
    bold = run_spec.get("bold")
    italic = run_spec.get("italic")
    underline = run_spec.get("underline")
    color = run_spec.get("color")
    font_size = run_spec.get("font_size")
    baseline = run_spec.get("baseline")

    r_pr = run._r.get_or_add_rPr()
    if bold is not None:
        run.font.bold = bool(bold)
        r_pr.set("b", "1" if bold else "0")
    if italic is not None:
        run.font.italic = bool(italic)
        r_pr.set("i", "1" if italic else "0")
    if underline is not None:
        run.font.underline = bool(underline)
        r_pr.set("u", "sng" if underline else "none")

    if color == "gold":
        run.font.color.rgb = GOLD
    elif color == "white":
        run.font.color.rgb = WHITE
    elif isinstance(color, RGBColor):
        run.font.color.rgb = color
    elif q4 == "italic_gold_quotes" and (run_spec.get("quote") or italic):
        run.font.color.rgb = GOLD

    if font_size is not None:
        run.font.size = Pt(float(font_size))
    if baseline is not None:
        r_pr.set("baseline", str(baseline))


def _render_paragraph_runs_to_shape(
    shape,
    paragraphs_runs: list[list[dict[str, Any]]],
    q4: str = "default",
    paragraph_template_indices: list[int] | None = None,
) -> None:
    paragraph_templates = _template_paragraph_properties(shape)
    run_templates = _template_run_properties_by_paragraph(shape)
    text_frame = shape.text_frame
    text_frame.clear()

    normalized_paragraphs = paragraphs_runs or [[]]
    for paragraph_index, paragraph_runs in enumerate(normalized_paragraphs):
        paragraph = text_frame.paragraphs[0] if paragraph_index == 0 else text_frame.add_paragraph()
        if paragraph_template_indices and paragraph_index < len(paragraph_template_indices):
            template_paragraph_index = paragraph_template_indices[paragraph_index]
        elif paragraph_templates:
            template_paragraph_index = min(paragraph_index, len(paragraph_templates) - 1)
        else:
            template_paragraph_index = None

        if template_paragraph_index is not None and 0 <= template_paragraph_index < len(paragraph_templates):
            _apply_template_paragraph_properties(paragraph, paragraph_templates[template_paragraph_index])

        template_runs = (
            run_templates[template_paragraph_index]
            if template_paragraph_index is not None and 0 <= template_paragraph_index < len(run_templates)
            else []
        )
        default_template_run = next((template for template in template_runs if template is not None), None)

        for run_index, run_spec in enumerate(paragraph_runs):
            text = str(run_spec.get("text", ""))
            if not text:
                continue

            template_run_paragraph_index = int(run_spec.get("template_paragraph_index", template_paragraph_index or 0))
            current_template_runs = (
                run_templates[template_run_paragraph_index]
                if 0 <= template_run_paragraph_index < len(run_templates)
                else template_runs
            )
            template_run_index = int(run_spec.get("template_run_index", run_index))
            template_r_pr = (
                current_template_runs[template_run_index]
                if 0 <= template_run_index < len(current_template_runs)
                else default_template_run
            )

            run = paragraph.add_run()
            _apply_template_run_properties(run, template_r_pr)
            run.text = text
            _style_run_from_spec(run, run_spec, q4=q4)


def _topic_lang_runs(topic: dict[str, Any], field: str, lang: str) -> list[dict[str, Any]]:
    return _normalized_formatted_runs(topic.get(f"{field}_{lang}_runs") or [], choose_lang_value(topic, field, lang))


def _announcement_body_chunks(
    topic: dict[str, Any],
    slide_lang: str,
    notes_lang: str,
    target: int = ANNOUNCEMENT_WORD_LIMIT,
    hard: int = ANNOUNCEMENT_HARD_LIMIT,
) -> list[tuple[list[dict[str, Any]], list[dict[str, Any]]]]:
    slide_runs = _topic_lang_runs(topic, "body", slide_lang)
    notes_runs = _topic_lang_runs(topic, "body", notes_lang)
    if not slide_runs and not notes_runs:
        return [(slide_runs, notes_runs)]

    aligned_chunks = _aligned_formatted_chunks(
        _formatted_runs_text(slide_runs),
        _formatted_runs_text(notes_runs),
        slide_runs,
        notes_runs,
        target=target,
        hard=hard,
    ) or [(slide_runs, notes_runs)]

    slide_word_chunks = _chunk_formatted_runs_by_word_limit(slide_runs, target=target)
    notes_word_chunks = _chunk_formatted_runs_by_word_limit(notes_runs, target=target)
    needs_rechunk = any(
        _formatted_run_word_count(slide_chunk) > hard or _formatted_run_word_count(notes_chunk) > hard
        for slide_chunk, notes_chunk in aligned_chunks
    )
    if not needs_rechunk and len(aligned_chunks) >= max(len(slide_word_chunks), len(notes_word_chunks), 1):
        return aligned_chunks

    chunk_count = max(len(aligned_chunks), len(slide_word_chunks), len(notes_word_chunks), 1)
    slide_chunks = _partition_formatted_runs_to_count_by_words(slide_runs, chunk_count)
    notes_chunks = _partition_formatted_runs_to_count_by_words(notes_runs, chunk_count)
    return list(zip(slide_chunks, notes_chunks))


def _render_formatted_runs_to_shape(shape, runs: list[dict[str, Any]], q4: str = "default") -> None:
    paragraphs = _split_runs_into_paragraphs(runs)
    _render_paragraph_runs_to_shape(shape, paragraphs, q4=q4)


def _formatted_paragraph_runs_from_marked_text(
    text: str,
    *,
    italic: bool = False,
    color: str | RGBColor | None = None,
) -> list[list[dict[str, Any]]]:
    raw_lines = str(text or "").replace("\r", "").split("\n")
    paragraphs: list[list[dict[str, Any]]] = []
    for line in raw_lines:
        paragraph_runs: list[dict[str, Any]] = []
        cursor = 0
        for match in BOLD_MARKER_RE.finditer(line):
            if match.start() > cursor:
                paragraph_runs.append({"text": line[cursor:match.start()], "bold": False, "italic": italic, "underline": False, "quote": False, "color": color})
            paragraph_runs.append({"text": match.group(1), "bold": True, "italic": italic, "underline": False, "quote": False, "color": color})
            cursor = match.end()
        if cursor < len(line):
            paragraph_runs.append({"text": line[cursor:], "bold": False, "italic": italic, "underline": False, "quote": False, "color": color})
        paragraphs.append(_normalized_formatted_runs(paragraph_runs))
    return paragraphs or [[]]


def _song_header_text(number: str, verses: str) -> str:
    verses = _normalize_reference_list_spacing(verses)
    if number and verses:
        return f"{number} : {verses}"
    return number


def _render_song_title_shape(shape, song: dict[str, Any]) -> None:
    liedboek = join_lines(song.get("liedboek"))
    number = join_lines(song.get("nummer"))
    verses = join_lines(song.get("verzen"))
    title = join_lines(song.get("titel"))
    paragraph_runs = [
        [{"text": liedboek, "bold": True, "italic": False, "underline": False, "quote": False, "template_run_index": 0}],
        [{"text": _song_header_text(number, verses), "bold": True, "italic": False, "underline": False, "quote": False, "template_run_index": 0}],
        [
            {"text": f"“{title}”", "bold": False, "italic": True, "underline": False, "quote": False, "template_paragraph_index": 1, "template_run_index": 1}
        ] if title else [],
    ]
    _render_paragraph_runs_to_shape(shape, [paragraph for paragraph in paragraph_runs if paragraph], paragraph_template_indices=[0, 1, 1])


def _render_zangbijdrage_title_shape(shape, song: dict[str, Any]) -> None:
    title = join_lines(song.get("titel"))
    performer = join_lines(song.get("dienaren_zangbijdrage") or song.get("performer"))
    paragraph_runs = [
        [{"text": title, "bold": True, "italic": False, "underline": False, "quote": False, "template_run_index": 0}],
        [{"text": performer, "bold": False, "italic": True, "underline": False, "quote": False, "template_run_index": 1}] if performer else [],
    ]
    _render_paragraph_runs_to_shape(shape, [paragraph for paragraph in paragraph_runs if paragraph], paragraph_template_indices=[0, 0])


def _render_meditatief_title_shape(shape, performer: str) -> None:
    paragraphs = shape.text_frame.paragraphs
    title_line = normalize_whitespace(paragraphs[0].text.replace("{DIENARENMEDITATIEF}", "")) if paragraphs else "Meditatief moment"
    subtitle_line = normalize_whitespace(paragraphs[1].text.replace("{DIENARENMEDITATIEF}", "").replace("\x0b", " ")) if len(paragraphs) > 1 else "Saat Teduh"
    paragraph_runs = [
        [{"text": title_line, "bold": True, "italic": False, "underline": False, "quote": False, "template_run_index": 0}],
        [{"text": subtitle_line, "bold": False, "italic": True, "underline": False, "quote": False, "template_run_index": 0}],
    ]
    if performer:
        paragraph_runs.append(
            [{
                "text": performer,
                "bold": False,
                "italic": True,
                "underline": False,
                "quote": False,
                "template_paragraph_index": 1,
                "template_run_index": 1,
                "color": "white",
            }]
        )
    _render_paragraph_runs_to_shape(shape, paragraph_runs, paragraph_template_indices=[0, 1, 1])

def _render_marked_text_shape(
    shape,
    text: str,
    *,
    italic: bool = False,
    color: str | RGBColor | None = None,
) -> None:
    _render_paragraph_runs_to_shape(shape, _formatted_paragraph_runs_from_marked_text(text, italic=italic, color=color))


def _render_bilingual_zangbijdrage_shape(shape, original_text: str, translation_text: str) -> None:
    original_paragraphs = _formatted_paragraph_runs_from_marked_text(original_text)
    translation_paragraphs = _formatted_paragraph_runs_from_marked_text(translation_text, italic=True, color="gold")
    paragraphs: list[list[dict[str, Any]]] = []
    paragraph_template_indices: list[int] = []
    total = max(len(original_paragraphs), len(translation_paragraphs))
    for index in range(total):
        if index < len(original_paragraphs):
            paragraphs.append([{**run, "template_paragraph_index": 0, "template_run_index": 0} for run in original_paragraphs[index]])
            paragraph_template_indices.append(0)
        if index < len(translation_paragraphs):
            paragraphs.append([{**run, "template_paragraph_index": 1, "template_run_index": 0} for run in translation_paragraphs[index]])
            paragraph_template_indices.append(1)
    _render_paragraph_runs_to_shape(shape, paragraphs or [[]], paragraph_template_indices=paragraph_template_indices or None)


def _resolved_qr_images(item: dict[str, Any]) -> list[Path]:
    images: list[Path] = []
    for value in item.get("qr_images") or []:
        resolved = _resolve_existing_repo_file(value)
        if resolved is not None:
            images.append(resolved)
    return images


def _resolve_existing_repo_file(path_like: str | Path | None) -> Path | None:
    if path_like in {None, ""}:
        return None

    path = Path(str(path_like))
    candidates = [repo_path(path), REPO_ROOT / path]
    if not path.is_absolute() and (not path.parts or path.parts[0] != "outputs"):
        candidates.append(REPO_ROOT / "outputs" / path)

    for candidate in candidates:
        if candidate is not None and candidate.exists():
            return candidate
    return None


def _qr_count_for_item(item: dict[str, Any]) -> int:
    raw_value = item.get("qr_count")
    if raw_value not in {None, ""}:
        try:
            return max(int(raw_value), 0)
        except (TypeError, ValueError):
            pass
    return len(_resolved_qr_images(item))


def _resolve_collecte_template(template_path: str | Path | None, item: dict[str, Any]) -> Path:
    if template_path is not None:
        return resolve_template_path(template_path, fallback_key="collecte")
    template_name = "Collecte2QRs v1.pptx" if _qr_count_for_item(item) >= 2 else "Collecte1QR v1.pptx"
    return TEMPLATE_DIR / template_name


def _inject_collecte_qr_images(slide, qr_images: list[Path]) -> None:
    if len(qr_images) >= 2:
        for token, qr_image in zip(("{QR1}", "{QR2}"), qr_images[:2]):
            for shape in find_shapes_with_token(slide, token):
                left, top, width, height = shape.left, shape.top, shape.width, shape.height
                shape._element.getparent().remove(shape._element)
                add_picture_fit(slide, qr_image, left, top, width, height)
        replace_placeholders_in_slide(slide, {"{QR}": ""}, clear_unknown=False)
        return

    if len(qr_images) == 1:
        for shape in find_shapes_with_token(slide, "{QR}"):
            left, top, width, height = shape.left, shape.top, shape.width, shape.height
            shape._element.getparent().remove(shape._element)
            add_picture_fit(slide, qr_images[0], left, top, width, height)
        replace_placeholders_in_slide(slide, {"{QR1}": "", "{QR2}": ""}, clear_unknown=False)
        return

    replace_placeholders_in_slide(slide, {"{QR}": "", "{QR1}": "", "{QR2}": ""}, clear_unknown=False)


def _extract_song_segments(song: dict[str, Any]) -> list[dict[str, str]]:
    template_key = str(song.get("template_key", ""))
    verses = song.get("verses", []) or []
    segments: list[dict[str, str]] = []

    if not verses:
        return segments

    for verse in verses:
        verse_num = str(verse.get("verse_num") or verse.get("nummer") or "")
        lyrics_text = join_lines(verse.get("lyrics_text") or verse.get("text") or "")
        translation_text = join_lines(
            verse.get("translation_text")
            or verse.get("lyrics_translation")
            or verse.get("notes_text")
            or ""
        )

        if template_key == "zangbijdrage_2talen":
            original_lines = [line for line in lyrics_text.splitlines() if line.strip()]
            translation_lines = [line for line in translation_text.splitlines() if line.strip()]
            if translation_lines and len(original_lines) != len(translation_lines):
                length = min(len(original_lines), len(translation_lines))
                original_lines = original_lines[:length]
                translation_lines = translation_lines[:length]
            if not original_lines:
                original_lines = [WARNING_TEXT]
                translation_lines = []

            max_pairs = 5
            for index in range(0, len(original_lines), max_pairs):
                segments.append(
                    {
                        "verse_num": verse_num,
                        "text": "\n".join(original_lines[index : index + max_pairs]),
                        "translation_text": "\n".join(translation_lines[index : index + max_pairs]),
                    }
                )
            continue

        lines = [line for line in lyrics_text.splitlines() if line.strip()]
        if not lines:
            lines = [WARNING_TEXT]
        for chunk in _chunk_lines(lines, max_lines=11):
            segments.append({"verse_num": verse_num, "text": "\n".join(chunk)})

    return segments


def _normalize_reference_list_spacing(value: str) -> str:
    text = str(value or "").strip()
    if not text:
        return ""
    return re.sub(r",\s*(?=\S)", ", ", text)


def _parse_reference_tokens(reading_ref_nl: str, reading_ref_id: str) -> dict[str, str]:
    def parse_ref(value: str) -> tuple[str, str, str]:
        text = normalize_whitespace(value)
        match = re.match(r"^(?P<book>.+?)\s+(?P<chapter>\d+)(?::(?P<verses>.+))?$", text)
        if not match:
            return text, "", ""
        return match.group("book"), match.group("chapter"), _normalize_reference_list_spacing(match.group("verses") or "")

    book_nl, chapter_nl, verses_nl = parse_ref(reading_ref_nl)
    book_id, chapter_id, verses_id = parse_ref(reading_ref_id)
    chapter = chapter_nl or chapter_id
    verses = verses_nl or verses_id
    if book_nl == book_id:
        book_id = ""
    return {
        "{BOEK}": book_nl,
        "{KITAB}": book_id,
        "{HOOFDSTUK}": chapter,
        "{VERZEN}": verses,
    }


def _reference_parts(entry: dict[str, Any]) -> tuple[str, str, str, str]:
    tokens = _parse_reference_tokens(entry.get("reading_ref_nl", ""), entry.get("reading_ref_id", ""))
    return tokens.get("{BOEK}", ""), tokens.get("{KITAB}", ""), tokens.get("{HOOFDSTUK}", ""), tokens.get("{VERZEN}", "")


def _reference_book_text(entry: dict[str, Any]) -> str:
    book_nl, book_id, _chapter, _verses = _reference_parts(entry)
    if book_nl and book_id:
        return f"{book_nl} / {book_id}"
    return book_nl or book_id


def _reference_chapter_text(entry: dict[str, Any]) -> str:
    _book_nl, _book_id, chapter, verses = _reference_parts(entry)
    if chapter and verses:
        return f"{chapter} : {verses}"
    return chapter or verses


def _reference_inline_text(entry: dict[str, Any]) -> str:
    book_text = _reference_book_text(entry)
    chapter_text = _reference_chapter_text(entry)
    if book_text and chapter_text:
        return f"{book_text} {chapter_text}"
    return book_text or chapter_text


def _reference_style(title_style: bool) -> dict[str, Any]:
    if not title_style:
        return {}
    return {
        "color": "white",
        "bold": True,
        "font_size": SCRIPTURE_REFERENCE_FONT_SIZE,
    }


def _reference_book_runs(entry: dict[str, Any], title_style: bool = False) -> list[dict[str, Any]]:
    book_nl, book_id, _chapter, _verses = _reference_parts(entry)
    style = _reference_style(title_style)
    if book_nl and book_id:
        return [
            {"text": f"{book_nl} / ", **style, "template_run_index": 0},
            {"text": book_id, **style, "template_run_index": 1},
        ]
    if book_nl:
        return [{"text": book_nl, **style, "template_run_index": 0}]
    if book_id:
        return [{"text": book_id, **style, "template_run_index": 1}]
    return []


def _reference_chapter_runs(entry: dict[str, Any], leading_space: bool, title_style: bool = False) -> list[dict[str, Any]]:
    chapter_text = _reference_chapter_text(entry)
    if not chapter_text:
        return []
    prefix = " " if leading_space else ""
    return [{"text": f"{prefix}{chapter_text}", **_reference_style(title_style), "template_run_index": 2}]


def _reference_inline_runs(entry: dict[str, Any], template_paragraph_index: int = 0, title_style: bool = False) -> list[dict[str, Any]]:
    runs = _reference_book_runs(entry, title_style=title_style)
    runs.extend(_reference_chapter_runs(entry, leading_space=bool(runs), title_style=title_style))
    return [{**run, "template_paragraph_index": template_paragraph_index} for run in runs]


def _reference_reader_inline_runs(entry: dict[str, Any]) -> list[dict[str, Any]]:
    book_nl, book_id, chapter, verses = _reference_parts(entry)
    runs: list[dict[str, Any]] = []
    style = _reference_style(True)

    if book_nl:
        runs.append({"text": book_nl, **style, "template_paragraph_index": 1, "template_run_index": 0})
    if book_id:
        if book_nl:
            runs.append({"text": " / ", **style, "template_paragraph_index": 1, "template_run_index": 1})
        runs.append({"text": book_id, **style, "template_paragraph_index": 1, "template_run_index": 2})

    chapter_parts: list[tuple[str, int]] = []
    if chapter:
        chapter_parts.append((" ", 3))
        chapter_parts.append((chapter, 4))
    if verses:
        chapter_parts.append((" : ", 5))
        chapter_parts.append((verses, 6))

    for text, template_run_index in chapter_parts:
        runs.append(
            {
                "text": text,
                **style,
                "template_paragraph_index": 1,
                "template_run_index": template_run_index,
            }
        )

    return runs


def _reference_multiline_runs(entry: dict[str, Any], title_style: bool = False) -> list[list[dict[str, Any]]]:
    book_runs = _reference_book_runs(entry, title_style=title_style)
    chapter_runs = _reference_chapter_runs(entry, leading_space=False, title_style=title_style)
    paragraphs: list[list[dict[str, Any]]] = []
    if book_runs:
        paragraphs.append([{**run, "template_paragraph_index": 0} for run in book_runs])
    if chapter_runs:
        paragraphs.append([{**run, "template_paragraph_index": 1} for run in chapter_runs])
    return paragraphs or [[]]


def _render_reference_shape(shape, entry: dict[str, Any], multiline: bool, title_style: bool = False) -> None:
    if multiline:
        _render_paragraph_runs_to_shape(shape, _reference_multiline_runs(entry, title_style=title_style), paragraph_template_indices=[0, 1])
        return
    _render_paragraph_runs_to_shape(shape, [_reference_inline_runs(entry, title_style=title_style)])


def _render_scripture_reader_shape(
    shape,
    entry: dict[str, Any],
    reader_line_nl: str,
    reader_line_id: str,
    lector_text: str,
) -> None:
    paragraphs = [
        _reference_reader_inline_runs(entry),
        [],
        [{"text": reader_line_nl, "template_paragraph_index": 3, "template_run_index": 0}],
        [{"text": reader_line_id, "template_paragraph_index": 4, "template_run_index": 0}],
        [],
        [{
            "text": lector_text,
            "template_paragraph_index": 6,
            "template_run_index": 0,
            "color": "white",
            "font_size": 35,
        }],
    ]
    _render_paragraph_runs_to_shape(shape, paragraphs, paragraph_template_indices=[1, 2, 3, 4, 5, 6])


def _slides_from_entry(
    entry: dict[str, Any],
    lang_key: str,
    max_words: int = SCRIPTURE_WORD_LIMIT,
    split_long_single: bool = True,
) -> list[list[dict[str, str]]]:
    if entry.get("slides"):
        groups: list[list[dict[str, str]]] = []
        for slide_entry in entry["slides"]:
            verses = slide_entry.get(lang_key) or []
            groups.append([
                {"num": str(verse.get("num", "")), "text": str(verse.get("text", ""))}
                for verse in verses
            ])
        return groups

    top_level_key = "verses_nl" if lang_key == "verses_nl" else "verses_id"
    verses = entry.get(top_level_key) or []
    if not verses:
        return []
    flattened = [{"num": str(verse.get("num", "")), "text": str(verse.get("text", ""))} for verse in verses]
    return _group_verses_for_slides(flattened, max_words, split_long_single=split_long_single)


def _group_verses_for_slides(
    verses: list[dict[str, str]],
    max_words: int,
    split_long_single: bool = True,
) -> list[list[dict[str, str]]]:
    slides: list[list[dict[str, str]]] = []
    current: list[dict[str, str]] = []
    current_words = 0

    for verse in verses:
        verse_words = _scripture_entry_word_count(verse)
        if verse_words > max_words and not current:
            if not split_long_single:
                slides.append([verse])
                continue
            chunks = split_text_by_word_limit(verse["text"], target=max_words, hard=max_words + 10)
            for index, chunk in enumerate(chunks):
                slides.append([
                    {
                        "num": verse["num"] if index == 0 else "",
                        "text": chunk,
                    }
                ])
            continue

        if current and current_words + verse_words > max_words:
            slides.append(current)
            current = [verse]
            current_words = verse_words
        else:
            current.append(verse)
            current_words += verse_words

    if current:
        slides.append(current)
    return slides


def _group_aligned_bilingual_verses_for_slides(
    verses_nl: list[dict[str, str]],
    verses_id: list[dict[str, str]],
    max_words: int,
) -> tuple[list[list[dict[str, str]]], list[list[dict[str, str]]]] | None:
    if not verses_nl or not verses_id or len(verses_nl) != len(verses_id):
        return None

    for verse_nl, verse_id in zip(verses_nl, verses_id):
        if str(verse_nl.get("num", "")) != str(verse_id.get("num", "")):
            return None
        if _scripture_entry_word_count(verse_nl) > max_words or _scripture_entry_word_count(verse_id) > max_words:
            return None

    slides_nl: list[list[dict[str, str]]] = []
    slides_id: list[list[dict[str, str]]] = []
    current_nl: list[dict[str, str]] = []
    current_id: list[dict[str, str]] = []
    current_words_nl = 0
    current_words_id = 0

    for verse_nl, verse_id in zip(verses_nl, verses_id):
        next_words_nl = _scripture_entry_word_count(verse_nl)
        next_words_id = _scripture_entry_word_count(verse_id)
        if current_nl and (current_words_nl + next_words_nl > max_words or current_words_id + next_words_id > max_words):
            slides_nl.append(current_nl)
            slides_id.append(current_id)
            current_nl = []
            current_id = []
            current_words_nl = 0
            current_words_id = 0

        current_nl.append(verse_nl)
        current_id.append(verse_id)
        current_words_nl += next_words_nl
        current_words_id += next_words_id

    if current_nl:
        slides_nl.append(current_nl)
        slides_id.append(current_id)

    return slides_nl, slides_id


def _slides_from_aligned_entry(entry: dict[str, Any]) -> tuple[list[list[dict[str, str]]], list[list[dict[str, str]]]] | None:
    if entry.get("slides"):
        return _slides_from_entry(entry, "verses_nl"), _slides_from_entry(entry, "verses_id")

    verses_nl = [
        {"num": str(verse.get("num", "")), "text": str(verse.get("text", ""))}
        for verse in (entry.get("verses_nl") or [])
    ]
    verses_id = [
        {"num": str(verse.get("num", "")), "text": str(verse.get("text", ""))}
        for verse in (entry.get("verses_id") or [])
    ]
    return _group_aligned_bilingual_verses_for_slides(verses_nl, verses_id, SCRIPTURE_WORD_LIMIT)


def _fill_verse_shape(shape, verses: list[dict[str, str]], italic: bool = False) -> None:
    paragraphs: list[list[dict[str, Any]]] = []
    for verse in verses:
        paragraph_runs: list[dict[str, Any]] = []
        if verse.get("num"):
            paragraph_runs.append(
                {
                    "text": str(verse["num"]),
                    "italic": italic,
                    "color": "gold",
                    "baseline": 30000,
                    "template_paragraph_index": 0,
                    "template_run_index": 0,
                }
            )
        paragraph_runs.append(
            {
                "text": (" " if verse.get("num") else "") + normalize_whitespace(str(verse.get("text", ""))),
                "italic": italic,
                "template_paragraph_index": 0,
                "template_run_index": 1,
            }
        )
        paragraphs.append(paragraph_runs)
    _render_paragraph_runs_to_shape(shape, paragraphs or [[]], paragraph_template_indices=[0] * max(len(paragraphs), 1))


def build_intro_component(
    intro: dict[str, Any],
    template_path: str | Path | None = None,
    output_path: str | Path | None = None,
    provenance_path: str | Path | None = None,
) -> tuple[Path, dict[str, Any]]:
    template = resolve_template_path(template_path, fallback_key="intro")
    output = _resolved_output(output_path or DEFAULT_COMPONENT_DIR / "00_intro.pptx")
    copy_pptx_template(template, output)

    replacements = {
        "{DATE}": join_lines(intro.get("service_date") or intro.get("service_date_nl") or ""),
        "{VOORGANGER}": join_lines(intro.get("voorganger")),
        "{OVD}": join_lines(intro.get("ouderling_van_dienst")),
    }
    replace_text_placeholders_in_pptx_xml(output, replacements, clear_unknown=False)
    prs = load_presentation(output)
    _render_intro_assignment_slides(prs, intro)
    save_presentation(prs, output)
    provenance = _component_provenance(output, len(prs.slides))
    if provenance_path is not None:
        write_json(provenance, provenance_path)
    return output, provenance


def _set_black_background(slide) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = BLACK


def _url_only_value(text: str) -> str | None:
    normalized = normalize_whitespace(text)
    if normalized and URL_ONLY_RE.fullmatch(normalized):
        return normalized
    return None


def _topic_poster_url(topic: dict[str, Any], slide_lang: str) -> str | None:
    poster = topic.get("poster") or {}
    for key in (f"url_{slide_lang}", "url"):
        value = poster.get(key)
        if value:
            return normalize_whitespace(str(value))
    return _url_only_value(choose_lang_value(topic, "body", slide_lang))


def _topic_is_poster_indicator(topic: dict[str, Any]) -> bool:
    titles = {
        normalize_whitespace(str(topic.get("title_nl", ""))).lower(),
        normalize_whitespace(str(topic.get("title_id", ""))).lower(),
    }
    titles.discard("")
    bodies = [
        _url_only_value(choose_lang_value(topic, "body", "nl")),
        _url_only_value(choose_lang_value(topic, "body", "id")),
    ]
    return bool(titles.intersection({"flyer", "poster"})) and any(bodies)


def _resolve_topic_poster_path(topic: dict[str, Any]) -> Path | None:
    poster = topic.get("poster") or {}
    poster_file = poster.get("file")
    if poster_file:
        resolved = _resolve_existing_repo_file(poster_file)
        if resolved is not None:
            return resolved
    return None


def _topic_poster_urls(topic: dict[str, Any]) -> list[str]:
    poster = topic.get("poster") or {}
    urls: list[str] = []
    for key in ("url_nl", "url_id", "url"):
        value = poster.get(key)
        if value:
            normalized = normalize_whitespace(str(value))
            if normalized and normalized not in urls:
                urls.append(normalized)
    for lang in ("nl", "id"):
        body_url = _url_only_value(choose_lang_value(topic, "body", lang))
        if body_url and body_url not in urls:
            urls.append(body_url)
    return urls


def _poster_notes_text(urls: list[str]) -> str:
    if not urls:
        return ""
    return "Poster handmatig downloaden:\n" + "\n".join(urls)


def _topic_title(topic: dict[str, Any], slide_lang: str) -> str:
    return normalize_whitespace(str(choose_lang_value(topic, "title", slide_lang) or ""))


def _poster_render_spec(topic: dict[str, Any], owner_topic: dict[str, Any], slide_lang: str) -> dict[str, Any] | None:
    poster_path = _resolve_topic_poster_path(topic)
    if poster_path is not None:
        return {"type": "poster", "poster_path": poster_path, "notes_text": ""}

    urls = _topic_poster_urls(topic)
    if urls:
        return {
            "type": "poster_reminder",
            "owner_topic": owner_topic,
            "notes_text": _poster_notes_text(urls),
            "slide_lang": slide_lang,
        }
    return None


def _render_poster_reminder_slide(slide, owner_topic: dict[str, Any], slide_lang: str, notes_text: str) -> None:
    _set_black_background(slide)
    title_shape = _shape_with_token(slide.shapes, "{MEDEDELINGSTITEL}")
    body_shape = _shape_with_token(slide.shapes, "{MEDEDELINGSINHOUD}")

    if title_shape is not None:
        _render_paragraph_runs_to_shape(title_shape, [[{"text": POSTER_REMINDER_TITLE, "bold": True, "color": "white"}]])

    body_paragraphs: list[list[dict[str, Any]]] = []
    owner_title = _topic_title(owner_topic, slide_lang)
    if owner_title:
        body_paragraphs.append([{"text": owner_title, "bold": True, "color": "white"}])
        body_paragraphs.append([])
    body_paragraphs.append([{"text": POSTER_REMINDER_BODY, "color": "white"}])

    if body_shape is not None:
        _render_paragraph_runs_to_shape(body_shape, body_paragraphs)

    if notes_text:
        set_notes_text(slide, notes_text)


def build_announcements_component(
    announcements: dict[str, Any],
    slide_lang: str,
    template_path: str | Path | None = None,
    output_path: str | Path | None = None,
    ovd: str = "",
    provenance_path: str | Path | None = None,
) -> tuple[Path, dict[str, Any]]:
    template = resolve_template_path(template_path, fallback_key="mededelingen")
    output = _resolved_output(output_path or DEFAULT_COMPONENT_DIR / "01_mededelingen.pptx")
    copy_pptx_template(template, output)

    topics = announcements.get("topics", [])
    closing_topics = [topic for topic in topics if topic.get("is_closing")]
    body_topics = [topic for topic in topics if not topic.get("is_closing")]
    notes_lang = opposite_lang(slide_lang)

    render_specs: list[dict[str, Any]] = []
    last_topic_spec: dict[str, Any] | None = None
    for topic in body_topics:
        if _topic_is_poster_indicator(topic) and last_topic_spec is not None:
            poster_spec = _poster_render_spec(topic, last_topic_spec.get("topic", topic), slide_lang)
            if poster_spec is not None:
                render_specs.append(poster_spec)
                continue

        title_runs = _topic_lang_runs(topic, "title", slide_lang)
        notes_title_runs = _topic_lang_runs(topic, "title", notes_lang)
        topic_specs: list[dict[str, Any]] = []
        for body_runs, notes_body_runs in _announcement_body_chunks(topic, slide_lang, notes_lang):
            topic_specs.append(
                {
                    "type": "topic",
                    "topic": topic,
                    "title_runs": title_runs,
                    "body_runs": body_runs,
                    "notes_title_runs": notes_title_runs,
                    "notes_body_runs": notes_body_runs,
                }
            )

        if not topic_specs:
            topic_specs.append(
                {
                    "type": "topic",
                    "topic": topic,
                    "title_runs": title_runs,
                    "body_runs": [],
                    "notes_title_runs": notes_title_runs,
                    "notes_body_runs": [],
                }
            )

        render_specs.extend(topic_specs)
        last_topic_spec = topic_specs[-1]

        poster = topic.get("poster") or {}
        if poster.get("placement") in {"inline", "separate"} or poster.get("file") or poster.get("url") or poster.get(f"url_{slide_lang}"):
            poster_spec = _poster_render_spec(topic, topic, slide_lang)
            if poster_spec is not None:
                if poster.get("placement") == "inline" and poster_spec.get("type") == "poster":
                    topic_specs[0]["inline_poster_path"] = poster_spec["poster_path"]
                else:
                    render_specs.append(poster_spec)

    for _ in range(max(len(render_specs) - 1, 0)):
        duplicate_slide_in_pptx(output, source_slide_index=3, insert_after_index=3)

    prs = load_presentation(output)
    replace_placeholder_by_shape_text(prs.slides[0], "{OVD}", ovd)

    for slide_index, spec in enumerate(render_specs, start=2):
        topic_slide = prs.slides[slide_index]
        if spec.get("type") == "poster":
            _set_black_background(topic_slide)
            for shape in topic_slide.shapes:
                if getattr(shape, "has_text_frame", False):
                    set_shape_text(shape, "")
            add_picture_fit(topic_slide, spec["poster_path"], 0, 0, prs.slide_width, prs.slide_height)
            if spec.get("notes_text"):
                set_notes_text(topic_slide, str(spec["notes_text"]))
            continue
        if spec.get("type") == "poster_reminder":
            _render_poster_reminder_slide(topic_slide, spec.get("owner_topic", {}), str(spec.get("slide_lang") or slide_lang), str(spec.get("notes_text") or ""))
            continue

        topic = spec["topic"]
        title_shape = _shape_with_token(topic_slide.shapes, "{MEDEDELINGSTITEL}")
        body_shape = _shape_with_token(topic_slide.shapes, "{MEDEDELINGSINHOUD}")
        if title_shape is not None:
            _render_formatted_runs_to_shape(title_shape, spec.get("title_runs") or [])
        if body_shape is not None:
            _render_formatted_runs_to_shape(body_shape, spec.get("body_runs") or [])

        notes_title_shape = _shape_with_token(topic_slide.notes_slide.shapes, "{MEDEDELINGSTITELVERTALING}")
        notes_body_shape = _shape_with_token(topic_slide.notes_slide.shapes, "{MEDEDELINGSINHOUDVERTALING}")
        if notes_title_shape is not None:
            _render_formatted_runs_to_shape(notes_title_shape, spec.get("notes_title_runs") or [])
        if notes_body_shape is not None:
            _render_formatted_runs_to_shape(notes_body_shape, spec.get("notes_body_runs") or [])

        inline_poster_path = spec.get("inline_poster_path")
        if inline_poster_path:
            add_picture_fit(
                topic_slide,
                inline_poster_path,
                int(prs.slide_width * 0.55),
                int(prs.slide_height * 0.20),
                int(prs.slide_width * 0.40),
                int(prs.slide_height * 0.65),
            )

    if closing_topics:
        closing_topic = closing_topics[0]
        closing_slide_index = 2 + max(len(render_specs), 1)
        closing_slide = prs.slides[closing_slide_index]
        closing_body_shape = _shape_with_token(closing_slide.shapes, "{MEDEDELINGSEIND}")
        closing_notes_shape = _shape_with_token(closing_slide.notes_slide.shapes, "{MEDEDELINGSEINDVERTALING}")
        if closing_body_shape is not None:
            _render_formatted_runs_to_shape(closing_body_shape, _topic_lang_runs(closing_topic, "body", slide_lang))
        if closing_notes_shape is not None:
            _render_formatted_runs_to_shape(closing_notes_shape, _topic_lang_runs(closing_topic, "body", notes_lang))

    save_presentation(prs, output)
    provenance = _component_provenance(output, len(prs.slides))
    if provenance_path is not None:
        write_json(provenance, provenance_path)
    return output, provenance


def build_song_component(
    song: dict[str, Any],
    template_path: str | Path | None = None,
    output_path: str | Path | None = None,
    provenance_path: str | Path | None = None,
) -> tuple[Path, dict[str, Any]]:
    template_key = str(song.get("template_key"))
    template = resolve_template_path(template_path, fallback_key=template_key)
    output = _resolved_output(output_path or song.get("component_output") or DEFAULT_COMPONENT_DIR / "song_component.pptx")
    copy_pptx_template(template, output)

    segments = _extract_song_segments(song)
    if not segments:
        segments = [{"verse_num": "", "text": WARNING_TEXT}]

    _duplicate_slide_copies(output, source_slide_index=2, insert_after_index=2, copies=len(segments) - 1)
    prs = load_presentation(output)
    title_slide = prs.slides[0]
    if template_key.startswith("zangbijdrage"):
        title_shape = _shape_with_token(title_slide.shapes, "{LIEDTITEL}") or _shape_with_token(title_slide.shapes, "{DIENARENZANGBIJDRAGE}")
        if title_shape is not None:
            _render_zangbijdrage_title_shape(title_shape, song)
    else:
        title_shape = _shape_with_token(title_slide.shapes, "{LIEDBOEK}") or _shape_with_token(title_slide.shapes, "{LIEDTITEL}")
        if title_shape is not None:
            _render_song_title_shape(title_shape, song)

    hidden_slide_indices: list[int] = []
    for slide_index, segment in enumerate(segments, start=1):
        slide = prs.slides[slide_index]
        if template_key == "zangbijdrage_2talen":
            replace_placeholders_in_slide(slide, {"{VERS#}": segment.get("verse_num", "")}, clear_unknown=False)
            original_shapes = find_shapes_with_token(slide, "{LIEDTEKSTBIJ}")
            translation_shapes = find_shapes_with_token(slide, "{LIEDTEKSTBIJVERTALING}")
            handled_shapes: set[int] = set()
            for shape in original_shapes:
                if "{LIEDTEKSTBIJVERTALING}" in shape.text:
                    _render_bilingual_zangbijdrage_shape(shape, segment.get("text", ""), segment.get("translation_text", ""))
                    handled_shapes.add(int(shape.shape_id))
                else:
                    _render_marked_text_shape(shape, segment.get("text", ""))
                    handled_shapes.add(int(shape.shape_id))
            for shape in translation_shapes:
                if int(shape.shape_id) in handled_shapes:
                    continue
                _render_marked_text_shape(shape, segment.get("translation_text", ""), italic=True, color="gold")
        elif template_key.startswith("zangbijdrage"):
            replace_placeholders_in_slide(slide, {"{VERS#}": segment.get("verse_num", "")}, clear_unknown=False)
            for shape in find_shapes_with_token(slide, "{LIEDTEKSTBIJ}"):
                _render_marked_text_shape(shape, segment.get("text", ""))
        else:
            replace_placeholders_in_slide(slide, {"{VERS#}": segment.get("verse_num", "")}, clear_unknown=False)
            for shape in find_shapes_with_token(slide, "{LIEDTEKST}"):
                _render_marked_text_shape(shape, segment.get("text", ""))

        if segment.get("text") == WARNING_TEXT:
            hidden_slide_indices.append(slide_index)

    if hidden_slide_indices:
        for slide_index in hidden_slide_indices:
            set_slide_hidden(prs.slides[slide_index], True)
    save_presentation(prs, output)

    return _finalize_existing_component(output, provenance_path)


def _build_generic_scripture_slides(dest: Presentation, source: Presentation, entry: dict[str, Any]) -> None:
    reference_replacements = _parse_reference_tokens(entry.get("reading_ref_nl", ""), entry.get("reading_ref_id", ""))
    reference_slide = append_slide(dest, source.slides[0], same_package=False)
    header_shape = _shape_with_token(reference_slide.shapes, "{BOEK}")
    if header_shape is not None:
        _render_reference_shape(header_shape, entry, multiline=True, title_style=True)
    else:
        replace_placeholders_in_slide(reference_slide, reference_replacements, clear_unknown=False)

    slide_groups_nl = _slides_from_entry(entry, "verses_nl")
    slide_groups_id = _slides_from_entry(entry, "verses_id")
    total = max(len(slide_groups_nl), len(slide_groups_id))
    for index in range(total):
        text_slide = append_slide(dest, source.slides[1], same_package=False)
        header_shape = _shape_with_token(text_slide.shapes, "{BOEK}")
        if header_shape is not None:
            _render_reference_shape(header_shape, entry, multiline=False, title_style=False)
        else:
            replace_placeholders_in_slide(text_slide, reference_replacements, clear_unknown=False)
        nl_shape = find_shapes_with_token(text_slide, "{VERSBIB#}")[0]
        id_shape = find_shapes_with_token(text_slide, "{AYATALK#}")[0]
        _fill_verse_shape(nl_shape, slide_groups_nl[index] if index < len(slide_groups_nl) else [])
        _fill_verse_shape(id_shape, slide_groups_id[index] if index < len(slide_groups_id) else [])


def build_kj473_component(
    response_text_nl: str,
    response_text_id: str,
    output_path: str | Path,
    template_path: str | Path | None = None,
    provenance_path: str | Path | None = None,
) -> tuple[Path, dict[str, Any]]:
    template = resolve_template_path(template_path, fallback_key="kj473")
    output = _resolved_output(output_path)
    copy_pptx_template(template, output)
    replace_text_placeholders_in_pptx_xml(
        output,
        {
            "{KJ473NL}": response_text_nl,
            "{KJ473ID}": response_text_id,
        },
        clear_unknown=False,
    )
    return _finalize_existing_component(output, provenance_path)


def build_scripture_component(
    entry: dict[str, Any],
    template_path: str | Path | None = None,
    output_path: str | Path | None = None,
    provenance_path: str | Path | None = None,
) -> tuple[Path, dict[str, Any]]:
    template_key = str(entry.get("template_key"))
    template = resolve_template_path(template_path, fallback_key=template_key)
    output = _resolved_output(output_path or entry.get("component_output") or DEFAULT_COMPONENT_DIR / "scripture_component.pptx")
    copy_pptx_template(template, output)
    warning_only_entry = _warning_only_scripture_entry(entry)

    if template_key == "schriftlezing_1taal":
        aligned_groups = _slides_from_aligned_entry(entry)
        if aligned_groups is not None:
            slide_groups_nl, slide_groups_id = aligned_groups
        else:
            slide_groups_nl = _slides_from_entry(entry, "verses_nl")
            slide_groups_id = _slides_from_entry(entry, "verses_id")
        total = max(len(slide_groups_nl), len(slide_groups_id))
        _duplicate_slide_copies(output, source_slide_index=2, insert_after_index=2, copies=total - 1)

        prs = load_presentation(output)
        reader_slide = prs.slides[0]
        reader_shape = _shape_with_token(reader_slide.shapes, "{LECTOR1}") or _shape_with_token(reader_slide.shapes, "{BOEK}")
        if reader_shape is not None:
            _render_scripture_reader_shape(
                reader_shape,
                entry,
                f"Voorgelezen in het {join_lines(entry.get('reader_lang_nl') or 'Nederlands')} door",
                f"Dibacakan dalam Bahasa {join_lines(entry.get('reader_lang_id') or 'Belanda')} oleh",
                join_lines(entry.get("lector1")),
            )

        for index in range(total):
            text_slide = prs.slides[index + 1]
            header_shape = _shape_with_token(text_slide.shapes, "{BOEK}")
            if header_shape is not None:
                _render_reference_shape(header_shape, entry, multiline=False, title_style=False)
            nl_shape = find_shapes_with_token(text_slide, "{VERSBIB#}")[0]
            id_shape = find_shapes_with_token(text_slide, "{AYATALK#}")[0]
            _fill_verse_shape(nl_shape, slide_groups_nl[index] if index < len(slide_groups_nl) else [])
            _fill_verse_shape(id_shape, slide_groups_id[index] if index < len(slide_groups_id) else [], italic=True)
        if warning_only_entry:
            for slide in prs.slides:
                set_slide_hidden(slide, True)
        save_presentation(prs, output)
    elif template_key == "schriftlezing_2talen":
        slide_groups_id = _slides_from_entry(entry, "verses_id", max_words=SCRIPTURE_TWO_LECTOR_WORD_LIMIT, split_long_single=False)
        slide_groups_nl = _slides_from_entry(entry, "verses_nl", max_words=SCRIPTURE_TWO_LECTOR_WORD_LIMIT, split_long_single=False)
        _duplicate_slide_copies(output, source_slide_index=2, insert_after_index=2, copies=len(slide_groups_id) - 1)
        reader_nl_index = 3 + max(len(slide_groups_id) - 1, 0)
        text_nl_index = reader_nl_index + 1
        _duplicate_slide_copies(output, source_slide_index=text_nl_index, insert_after_index=text_nl_index, copies=len(slide_groups_nl) - 1)

        prs = load_presentation(output)
        reader_id = prs.slides[0]
        reader_shape = _shape_with_token(reader_id.shapes, "{LECTOR1}") or _shape_with_token(reader_id.shapes, "{BOEK}")
        if reader_shape is not None:
            _render_scripture_reader_shape(
                reader_shape,
                entry,
                "Voorgelezen in het Indonesisch door",
                "Dibacakan dalam Bahasa Indonesia oleh",
                join_lines(entry.get("lector1")),
            )

        for index, group in enumerate(slide_groups_id):
            text_slide = prs.slides[index + 1]
            header_shape = _shape_with_token(text_slide.shapes, "{BOEK}")
            if header_shape is not None:
                _render_reference_shape(header_shape, entry, multiline=False, title_style=False)
            id_shape = find_shapes_with_token(text_slide, "{AYATALK#}")[0]
            _fill_verse_shape(id_shape, group, italic=True)

        reader_nl = prs.slides[len(slide_groups_id) + 1]
        reader_shape = _shape_with_token(reader_nl.shapes, "{LECTOR2}") or _shape_with_token(reader_nl.shapes, "{BOEK}")
        if reader_shape is not None:
            _render_scripture_reader_shape(
                reader_shape,
                entry,
                "Voorgelezen in het Nederlands door",
                "Dibacakan dalam Bahasa Belanda oleh",
                join_lines(entry.get("lector2")),
            )

        text_nl_start = len(slide_groups_id) + 2
        for index, group in enumerate(slide_groups_nl):
            text_slide = prs.slides[text_nl_start + index]
            header_shape = _shape_with_token(text_slide.shapes, "{BOEK}")
            if header_shape is not None:
                _render_reference_shape(header_shape, entry, multiline=False, title_style=False)
            nl_shape = find_shapes_with_token(text_slide, "{VERSBIB#}")[0]
            _fill_verse_shape(nl_shape, group)
        if warning_only_entry:
            for slide in prs.slides:
                set_slide_hidden(slide, True)
        save_presentation(prs, output)
    else:
        aligned_groups = _slides_from_aligned_entry(entry)
        if aligned_groups is not None:
            slide_groups_nl, slide_groups_id = aligned_groups
        else:
            slide_groups_nl = _slides_from_entry(entry, "verses_nl")
            slide_groups_id = _slides_from_entry(entry, "verses_id")
        total = max(len(slide_groups_nl), len(slide_groups_id))
        _duplicate_slide_copies(output, source_slide_index=2, insert_after_index=2, copies=total - 1)

        prs = load_presentation(output)
        reference_slide = prs.slides[0]
        header_shape = _shape_with_token(reference_slide.shapes, "{BOEK}")
        if header_shape is not None:
            _render_reference_shape(header_shape, entry, multiline=True, title_style=True)
        for index in range(total):
            text_slide = prs.slides[index + 1]
            header_shape = _shape_with_token(text_slide.shapes, "{BOEK}")
            if header_shape is not None:
                _render_reference_shape(header_shape, entry, multiline=False, title_style=False)
            nl_shape = find_shapes_with_token(text_slide, "{VERSBIB#}")[0]
            id_shape = find_shapes_with_token(text_slide, "{AYATALK#}")[0]
            _fill_verse_shape(nl_shape, slide_groups_nl[index] if index < len(slide_groups_nl) else [])
            _fill_verse_shape(id_shape, slide_groups_id[index] if index < len(slide_groups_id) else [], italic=True)
        if warning_only_entry:
            for slide in prs.slides:
                set_slide_hidden(slide, True)
        save_presentation(prs, output)

    return _finalize_existing_component(output, provenance_path)


def _normalize_sermon_records(sermon: dict[str, Any], slide_lang: str, notes_lang: str) -> list[dict[str, Any]]:
    if sermon.get("records"):
        return list(sermon["records"])
    if sermon.get("sermon"):
        return list(sermon["sermon"])

    records: list[dict[str, Any]] = []
    pairs = sermon.get("pairs") or sermon.get("paragraph_pairs") or []
    for pair in pairs:
        sentence_pairs = []
        for sentence_pair in pair.get("sentence_pairs") or []:
            slide_text = join_lines(sentence_pair.get(slide_lang))
            notes_text = join_lines(sentence_pair.get(notes_lang))
            sentence_pairs.append(
                {
                    "paragraph_index": sentence_pair.get("paragraph_index", pair.get("paragraph_index")),
                    "group_index": sentence_pair.get("group_index"),
                    "slide_text": slide_text,
                    "notes_text": notes_text,
                    "slide_runs": _sermon_runs_or_fallback(sentence_pair.get(f"{slide_lang}_runs"), slide_text),
                    "notes_runs": _sermon_runs_or_fallback(sentence_pair.get(f"{notes_lang}_runs"), notes_text),
                    "slide_sentence_indices": list(sentence_pair.get(f"{slide_lang}_sentence_indices") or []),
                    "notes_sentence_indices": list(sentence_pair.get(f"{notes_lang}_sentence_indices") or []),
                }
            )
        slide_text = join_lines(pair.get(slide_lang))
        notes_text = join_lines(pair.get(notes_lang))
        records.append(
            {
                "type": "paragraph",
                "paragraph_index": pair.get("paragraph_index"),
                "slide_lang": slide_lang,
                "notes_lang": notes_lang,
                "slide_text": slide_text,
                "notes_text": notes_text,
                "slide_runs": _sermon_runs_or_fallback(pair.get(f"{slide_lang}_runs"), slide_text),
                "notes_runs": _sermon_runs_or_fallback(pair.get(f"{notes_lang}_runs"), notes_text),
                "sentence_pairs": sentence_pairs,
            }
        )

    for image in sermon.get("embedded_images", []):
        if image.get("saved_path"):
            records.append({"type": "image", "file": image["saved_path"], "position": "after"})
    for url in sermon.get("video_urls", []):
        records.append({"type": "video", "url": url, "caption": ""})
    return records


def _merge_salutation_records(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    merged: list[dict[str, Any]] = []
    index = 0
    while index < len(records):
        current = deepcopy(records[index])
        if (
            current.get("type") == "paragraph"
            and _word_count(str(current.get("slide_text", ""))) <= 6
            and index + 1 < len(records)
            and records[index + 1].get("type") == "paragraph"
        ):
            next_record = records[index + 1]
            current_slide_text = str(current.get("slide_text", "")).strip()
            next_slide_text = str(next_record.get("slide_text", "")).strip()
            current_notes_text = str(current.get("notes_text", "")).strip()
            next_notes_text = str(next_record.get("notes_text", "")).strip()

            current["slide_text"] = (current_slide_text + " " + next_slide_text).strip()
            current["notes_text"] = (current_notes_text + " " + next_notes_text).strip()
            current["slide_runs"] = _normalized_formatted_runs(
                _normalized_formatted_runs(current.get("slide_runs") or [], current_slide_text)
                + [{"text": " ", "bold": False, "italic": False, "underline": False, "quote": False}]
                + _normalized_formatted_runs(next_record.get("slide_runs") or [], next_slide_text)
            )
            current["notes_runs"] = _normalized_formatted_runs(
                _normalized_formatted_runs(current.get("notes_runs") or [], current_notes_text)
                + [{"text": " ", "bold": False, "italic": False, "underline": False, "quote": False}]
                + _normalized_formatted_runs(next_record.get("notes_runs") or [], next_notes_text)
            )
            current["sentence_pairs"] = [
                *deepcopy(current.get("sentence_pairs") or []),
                *deepcopy(next_record.get("sentence_pairs") or []),
            ]
            index += 2
            merged.append(current)
            continue
        merged.append(current)
        index += 1
    return merged


def _chunk_mapped_sentence_pairs(
    sentence_pairs: list[dict[str, Any]],
    target: int = 60,
) -> list[tuple[list[dict[str, Any]], list[dict[str, Any]]]]:
    chunks: list[tuple[list[dict[str, Any]], list[dict[str, Any]]]] = []
    current_slide: list[dict[str, Any]] = []
    current_notes: list[dict[str, Any]] = []
    slide_words = 0
    notes_words = 0

    for sentence_pair in sentence_pairs:
        slide_unit = _normalized_formatted_runs(sentence_pair.get("slide_runs") or [], str(sentence_pair.get("slide_text", "")))
        notes_unit = _normalized_formatted_runs(sentence_pair.get("notes_runs") or [], str(sentence_pair.get("notes_text", "")))
        if not slide_unit and not notes_unit:
            continue
        next_slide_words = _formatted_run_word_count(slide_unit)
        next_notes_words = _formatted_run_word_count(notes_unit)
        if current_slide and (slide_words + next_slide_words > target or notes_words + next_notes_words > target):
            chunks.append((_strip_formatted_runs(current_slide), _strip_formatted_runs(current_notes)))
            current_slide = []
            current_notes = []
            slide_words = 0
            notes_words = 0

        current_slide = _concat_formatted_runs(current_slide, slide_unit, separator=" " if current_slide else "")
        current_notes = _concat_formatted_runs(current_notes, notes_unit, separator=" " if current_notes else "")
        slide_words += next_slide_words
        notes_words += next_notes_words

    if current_slide or current_notes:
        chunks.append((_strip_formatted_runs(current_slide), _strip_formatted_runs(current_notes)))
    return chunks


def build_sermon_component(
    sermon: dict[str, Any],
    slide_lang: str,
    q4: str = "default",
    template_path: str | Path | None = None,
    output_path: str | Path | None = None,
    provenance_path: str | Path | None = None,
) -> tuple[Path, dict[str, Any]]:
    template = resolve_template_path(template_path, fallback_key="prediking")
    output = _resolved_output(output_path or sermon.get("component_output") or DEFAULT_COMPONENT_DIR / "prediking_component.pptx")
    copy_pptx_template(template, output)
    notes_lang = opposite_lang(slide_lang)
    records = _merge_salutation_records(_normalize_sermon_records(sermon, slide_lang, notes_lang))

    body_specs: list[dict[str, Any]] = []
    for record in records:
        if record.get("type") == "image":
            body_specs.append({"type": "image", "file": record.get("file")})
            continue

        if record.get("type") == "video":
            body_specs.append(
                {
                    "type": "video",
                    "slide_text": f"▶ Video — speel af voor / na de dienst:\n{record.get('url', '')}".strip(),
                    "notes_text": "[Video — controleer URL op slide]",
                    "slide_runs": [],
                    "notes_runs": [],
                }
            )
            continue

        sentence_pairs = list(record.get("sentence_pairs") or [])
        aligned_chunks = _chunk_mapped_sentence_pairs(sentence_pairs, target=60) if sentence_pairs else []
        if not aligned_chunks:
            aligned_chunks = _aligned_formatted_chunks(
                str(record.get("slide_text", "")),
                str(record.get("notes_text", "")),
                record.get("slide_runs") or [],
                record.get("notes_runs") or [],
                target=60,
                hard=70,
            )

        for slide_chunk_runs, notes_chunk_runs in aligned_chunks:
            body_specs.append(
                {
                    "type": "paragraph",
                    "slide_text": _formatted_runs_text(slide_chunk_runs),
                    "notes_text": _formatted_runs_text(notes_chunk_runs),
                    "slide_runs": slide_chunk_runs,
                    "notes_runs": notes_chunk_runs,
                }
            )

    _duplicate_slide_copies(output, source_slide_index=2, insert_after_index=2, copies=len(body_specs) - 1)

    prs = load_presentation(output)
    replace_placeholders_in_slide(
        prs.slides[0],
        {
            "{PREEKTITEL}": join_lines(sermon.get("title_nl") or sermon.get("preektitel") or ""),
            "{JUDULKHOTBAH}": join_lines(sermon.get("title_id") or sermon.get("judulkhotbah") or ""),
        },
        clear_unknown=False,
    )
    if not body_specs:
        delete_slide(prs, 1)
    else:
        hidden_slide_indices: list[int] = []
        for index, spec in enumerate(body_specs, start=1):
            if spec.get("type") == "paragraph":
                text_slide = prs.slides[index]
                sermon_shape = _shape_with_token(text_slide.shapes, "{PREEK}")
                if sermon_shape is not None:
                    _render_formatted_runs_to_shape(sermon_shape, spec.get("slide_runs") or [], q4=q4)
                notes_shape = _shape_with_token(text_slide.notes_slide.shapes, "{PREEKVERTALING}")
                if notes_shape is not None:
                    _render_formatted_runs_to_shape(notes_shape, spec.get("notes_runs") or [], q4=q4)
                if normalize_whitespace(str(spec.get("slide_text", ""))) == WARNING_TEXT:
                    hidden_slide_indices.append(index)
                continue
            if spec.get("type") != "image":
                continue
            image_slide = prs.slides[index]
            for shape in list(image_slide.shapes):
                if getattr(shape, "has_text_frame", False):
                    set_shape_text(shape, "")
            image_path = repo_path(spec.get("file"))
            if image_path and image_path.exists():
                add_picture_fit(image_slide, image_path, 0, 0, prs.slide_width, prs.slide_height)
        for slide_index in hidden_slide_indices:
            set_slide_hidden(prs.slides[slide_index], True)
    save_presentation(prs, output)

    return _finalize_existing_component(output, provenance_path)


def build_static_component(
    item: dict[str, Any],
    template_path: str | Path | None = None,
    output_path: str | Path | None = None,
    provenance_path: str | Path | None = None,
) -> tuple[Path, dict[str, Any]]:
    template_key = str(item.get("template_key"))
    if template_key == "meditatief_moment":
        template = resolve_template_path(template_path, fallback_key=template_key)
        output = _resolved_output(output_path or item.get("component_output") or DEFAULT_COMPONENT_DIR / "meditatief_component.pptx")
        copy_pptx_template(template, output)
        prs = load_presentation(output)
        performer = join_lines(item.get("dienaren_meditatief") or item.get("performer"))
        title_shape = _shape_with_token(prs.slides[0].shapes, "{DIENARENMEDITATIEF}")
        if title_shape is not None:
            _render_meditatief_title_shape(title_shape, performer)
        save_presentation(prs, output)
        return _finalize_existing_component(output, provenance_path)

    if template_key == "kindernevendienst":
        template = resolve_template_path(template_path, fallback_key=template_key)
        output = _resolved_output(output_path or item.get("component_output") or DEFAULT_COMPONENT_DIR / "kindernevendienst_component.pptx")
        copy_pptx_template(template, output)
        present = bool(item.get("knd_present", True))
        replace_text_placeholders_in_pptx_xml(
            output,
            {
                "{KINDERNEVENDIENST}": "De kinderen gaan naar de kindernevendienst" if present else "Er is geen kindernevendienst",
                "{SEKOLAHMINGGU}": "Anak-anak pergi ke kebaktian anak" if present else "Tidak ada Sekolah Minggu",
            },
            clear_unknown=False,
        )
        return _finalize_existing_component(output, provenance_path)

    if template_key == "collecte":
        template = _resolve_collecte_template(template_path, item)
        output = _resolved_output(output_path or item.get("component_output") or DEFAULT_COMPONENT_DIR / "collecte_component.pptx")
        copy_pptx_template(template, output)
        song = item.get("song")
        verse_segments = _extract_song_segments(song) if song else []
        qr_images = _resolved_qr_images(item)
        if song and len(verse_segments) > 1:
            _duplicate_slide_copies(output, source_slide_index=6, insert_after_index=6, copies=len(verse_segments) - 1)
        dest = load_presentation(output)
        replacements = {"{COLLECTE}": str(item.get("collecte", item.get("collecte_count", "1x")))}
        _fill_all_slides(dest, replacements)
        _inject_collecte_qr_images(dest.slides[3], qr_images)

        if item.get("reading_ref_nl") and item.get("reading_ref_id"):
            header_shape = _shape_with_token(dest.slides[1].shapes, "{BOEK}")
            if header_shape is not None:
                _render_reference_shape(header_shape, item, multiline=True, title_style=True)
            header_shape = _shape_with_token(dest.slides[2].shapes, "{BOEK}")
            if header_shape is not None:
                _render_reference_shape(header_shape, item, multiline=False, title_style=False)
            nl_shape = find_shapes_with_token(dest.slides[2], "{VERSBIB#}")[0]
            id_shape = find_shapes_with_token(dest.slides[2], "{AYATALK#}")[0]
            _fill_verse_shape(nl_shape, (item.get("verses_nl") or []))
            _fill_verse_shape(id_shape, (item.get("verses_id") or []))
            if _warning_only_scripture_entry(item):
                set_slide_hidden(dest.slides[1], True)
                set_slide_hidden(dest.slides[2], True)

        if song:
            song_title_slide = dest.slides[4]
            verse_slides = [dest.slides[5 + index] for index in range(max(len(verse_segments), 1))]
            song_title_shape = _shape_with_token(song_title_slide.shapes, "{LIEDBOEK}") or _shape_with_token(song_title_slide.shapes, "{LIEDTITEL}")
            if song_title_shape is not None:
                _render_song_title_shape(song_title_shape, song)
            hidden_slide_indices: list[int] = []
            if verse_segments:
                for slide_offset, (verse_slide, segment) in enumerate(zip(verse_slides, verse_segments), start=5):
                    segment_text = str(segment.get("text", ""))
                    warning_only_segment = segment_text == WARNING_TEXT
                    visible_text = "" if warning_only_segment and qr_images else segment_text
                    visible_verse_num = "" if warning_only_segment and qr_images else segment.get("verse_num", "")
                    replace_placeholders_in_slide(verse_slide, {"{VERS#}": visible_verse_num}, clear_unknown=False)
                    for shape in find_shapes_with_token(verse_slide, "{LIEDTEKST}"):
                        _render_marked_text_shape(shape, visible_text)
                    if warning_only_segment and not qr_images:
                        hidden_slide_indices.append(slide_offset)
            else:
                replace_placeholders_in_slide(verse_slides[0], {"{VERS#}": "", "{LIEDTEKST}": ""}, clear_unknown=False)
                set_slide_hidden(verse_slides[0], True)

            for verse_slide in verse_slides:
                _inject_collecte_qr_images(verse_slide, qr_images)
            for slide_index in hidden_slide_indices:
                set_slide_hidden(dest.slides[slide_index], True)
        else:
            for slide in (dest.slides[4], dest.slides[5]):
                replace_placeholders_in_slide(
                    slide,
                    {
                        "{LIEDBOEK}": "",
                        "{NUMMER}": "",
                        "{VERZEN}": "",
                        "{LIEDTITEL}": "",
                        "{VERS#}": "",
                        "{LIEDTEKST}": "",
                        "{QR}": "",
                        "{QR1}": "",
                        "{QR2}": "",
                    },
                    clear_unknown=False,
                )
                set_slide_hidden(slide, True)

        save_presentation(dest, output)
        replace_text_placeholders_in_pptx_xml(
            output,
            {
                "{QR}": "",
                "{QR1}": "",
                "{QR2}": "",
                "{LIEDBOEK}": "",
                "{NUMMER}": "",
                "{VERZEN}": "",
                "{LIEDTITEL}": "",
                "{VERS#}": "",
                "{LIEDTEKST}": "",
            },
            clear_unknown=False,
        )
        return _finalize_existing_component(output, provenance_path)

    template = resolve_template_path(template_path, fallback_key=template_key)
    output = _resolved_output(output_path or item.get("component_output") or DEFAULT_COMPONENT_DIR / f"{template_key}.pptx")
    copy_pptx_template(template, output)
    return _finalize_existing_component(output, provenance_path)
