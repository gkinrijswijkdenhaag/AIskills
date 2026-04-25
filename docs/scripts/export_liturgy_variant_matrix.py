from __future__ import annotations

from collections import Counter, defaultdict
from pathlib import Path
import csv

from docs.scripts.analyze_liturgy_pdf_full import FOLDER, extract_sequence, extract_text, render_markdown_table


BASE = Path(r"D:\__REPO_PERSONAL__\GKIN_RWDH_PPTX_Batch")
CSV_OUTPUT = BASE / "liturgy_variant_matrix.csv"
MD_OUTPUT = BASE / "liturgy_variant_matrix.md"
DATES_CSV_OUTPUT = BASE / "liturgy_variant_dates.csv"
DATES_MD_OUTPUT = BASE / "liturgy_variant_dates.md"


def compute_alignment_ops(master: list[str], sequence: list[str]) -> list[tuple[str, int | None, int | None]]:
    master_len = len(master)
    seq_len = len(sequence)
    dp = [[0] * (seq_len + 1) for _ in range(master_len + 1)]

    for master_index in range(master_len - 1, -1, -1):
        for seq_index in range(seq_len - 1, -1, -1):
            if master[master_index] == sequence[seq_index]:
                dp[master_index][seq_index] = 1 + dp[master_index + 1][seq_index + 1]
            else:
                dp[master_index][seq_index] = max(dp[master_index + 1][seq_index], dp[master_index][seq_index + 1])

    ops: list[tuple[str, int | None, int | None]] = []
    master_index = 0
    seq_index = 0
    while master_index < master_len or seq_index < seq_len:
        if (
            master_index < master_len
            and seq_index < seq_len
            and master[master_index] == sequence[seq_index]
            and dp[master_index][seq_index] == 1 + dp[master_index + 1][seq_index + 1]
        ):
            ops.append(("match", master_index, seq_index))
            master_index += 1
            seq_index += 1
            continue

        if seq_index < seq_len and (master_index == master_len or dp[master_index][seq_index + 1] >= dp[master_index + 1][seq_index]):
            ops.append(("insert", None, seq_index))
            seq_index += 1
            continue

        ops.append(("keep_master", master_index, None))
        master_index += 1

    return ops


def integrate_sequence(
    master: list[str],
    columns: list[list[str]],
    sequence: list[str],
) -> tuple[list[str], list[list[str]]]:
    ops = compute_alignment_ops(master, sequence)
    new_master: list[str] = []
    new_columns = [[] for _ in columns]
    new_column: list[str] = []

    for op, master_index, seq_index in ops:
        if op in {"match", "keep_master"}:
            assert master_index is not None
            new_master.append(master[master_index])
            for column_index, column in enumerate(columns):
                new_columns[column_index].append(column[master_index])
            if op == "match":
                assert seq_index is not None
                new_column.append(str(seq_index + 1))
            else:
                new_column.append("")
            continue

        assert seq_index is not None
        new_master.append(sequence[seq_index])
        for column in new_columns:
            column.append("")
        new_column.append(str(seq_index + 1))

    new_columns.append(new_column)
    return new_master, new_columns


def pretty_label(label: str) -> str:
    return label[:1].upper() + label[1:] if label else label


def build_row_labels(master: list[str]) -> list[str]:
    totals = Counter(master)
    seen: Counter[str] = Counter()
    labels: list[str] = []
    for item in master:
        seen[item] += 1
        if totals[item] == 1:
            labels.append(pretty_label(item))
        else:
            labels.append(f"{pretty_label(item)} ({seen[item]})")
    return labels


def extract_date_token(file_name: str) -> str:
    stem = Path(file_name).stem
    prefix = stem.split(" ", 1)[0]
    if len(prefix) == 8 and prefix.isdigit():
        return prefix
    return stem


def main() -> None:
    file_sequences: list[tuple[str, list[str]]] = []
    for pdf_file in sorted(FOLDER.glob("*.pdf")):
        sequence = extract_sequence(extract_text(pdf_file))
        file_sequences.append((pdf_file.name, sequence))

    sequence_counter = Counter(tuple(sequence) for _file_name, sequence in file_sequences)
    files_by_sequence: dict[tuple[str, ...], list[str]] = defaultdict(list)
    for file_name, sequence in file_sequences:
        files_by_sequence[tuple(sequence)].append(file_name)

    ranked_variants = sequence_counter.most_common()
    if not ranked_variants:
        raise RuntimeError("No liturgy variants found.")

    master = list(ranked_variants[0][0])
    columns: list[list[str]] = [[str(index + 1) for index in range(len(master))]]

    for sequence_tuple, _count in ranked_variants[1:]:
        master, columns = integrate_sequence(master, columns, list(sequence_tuple))

    row_labels = build_row_labels(master)

    variant_headers = [f"T{index} ({count})" for index, (_sequence, count) in enumerate(ranked_variants, start=1)]
    csv_rows: list[list[str]] = []
    for row_index, row_label in enumerate(row_labels):
        row = [row_label]
        for column in columns:
            row.append(column[row_index])
        csv_rows.append(row)

    with CSV_OUTPUT.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Item", *variant_headers])
        writer.writerows(csv_rows)

    date_rows: list[list[str]] = []
    for index, (sequence_tuple, count) in enumerate(ranked_variants, start=1):
        dates = ", ".join(extract_date_token(file_name) for file_name in sorted(files_by_sequence[sequence_tuple]))
        date_rows.append([f"T{index} ({count})", dates])

    with DATES_CSV_OUTPUT.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Type", "Files"])
        writer.writerows(date_rows)

    summary_rows: list[list[str]] = []
    for index, (sequence_tuple, count) in enumerate(ranked_variants, start=1):
        share = f"{(count / len(file_sequences)) * 100:.1f}%"
        summary_rows.append([
            f"T{index}",
            str(count),
            share,
            " -> ".join(sequence_tuple),
        ])

    matrix_headers = ["Item", *variant_headers]
    matrix_rows = csv_rows

    markdown_parts = [
        "# Liturgy Variant Matrix",
        "",
        f"Analyzed {len(file_sequences)} PDF liturgies from {FOLDER.name}.",
        "",
        "## Variant Summary",
        render_markdown_table(["Variant", "Count", "Share", "Structure"], summary_rows),
        "",
        "## Matrix",
        render_markdown_table(matrix_headers, matrix_rows),
        "",
        "## Files Per Variant",
    ]

    date_markdown_parts = [
        "# Liturgy Variant Dates",
        "",
        f"Analyzed {len(file_sequences)} PDF liturgies from {FOLDER.name}.",
        "",
        render_markdown_table(["Type", "Files"], date_rows),
        "",
    ]

    for index, (sequence_tuple, count) in enumerate(ranked_variants, start=1):
        markdown_parts.append(f"### T{index} ({count})")
        for file_name in files_by_sequence[sequence_tuple]:
            markdown_parts.append(f"- {file_name}")
        markdown_parts.append("")

    MD_OUTPUT.write_text("\n".join(markdown_parts), encoding="utf-8")
    DATES_MD_OUTPUT.write_text("\n".join(date_markdown_parts), encoding="utf-8")

    print(f"Wrote {CSV_OUTPUT}")
    print(f"Wrote {MD_OUTPUT}")
    print(f"Wrote {DATES_CSV_OUTPUT}")
    print(f"Wrote {DATES_MD_OUTPUT}")
    print(f"Variants: {len(ranked_variants)}")


if __name__ == "__main__":
    main()