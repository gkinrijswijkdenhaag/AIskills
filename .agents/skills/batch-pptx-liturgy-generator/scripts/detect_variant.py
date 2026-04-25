from __future__ import annotations

import argparse
from pathlib import Path

from _batch_common import print_json, write_json
from _docx_utils import extract_docx_blocks
from _variant_utils import build_manifest, detect_variant, extract_sequence_from_blocks


def main() -> None:
    parser = argparse.ArgumentParser(description="Detect the liturgy variant T1-T6 from a liturgy DOCX or normalized text file.")
    parser.add_argument("source", help="Path to the liturgy DOCX or a normalized text file")
    parser.add_argument("--two-lectors", action="store_true", help="Use the two-lector scripture template mapping")
    parser.add_argument("--q1", default="id", choices=["id", "nl"], help="Announcement slide language")
    parser.add_argument("--q2", default="id", choices=["id", "nl"], help="Sermon slide language")
    parser.add_argument("--q3", default="no_translation", choices=["no_translation", "with_translation", "missing"], help="Zangbijdrage variant")
    parser.add_argument("--q4", default="default", choices=["default", "italic_gold_quotes"], help="Quote styling mode")
    parser.add_argument("--q5", default="build_final", choices=["components_only", "build_final"], help="Delivery mode")
    parser.add_argument("--output", help="Optional JSON output path")
    args = parser.parse_args()

    source_path = Path(args.source)
    if source_path.suffix.lower() == ".docx":
        sequence = extract_sequence_from_blocks(extract_docx_blocks(source_path))
    else:
        text = source_path.read_text(encoding="utf-8")
        blocks = [{"type": "paragraph", "text": line} for line in text.splitlines() if line.strip()]
        sequence = extract_sequence_from_blocks(blocks)

    manifest = build_manifest(
        sequence,
        source_path.name,
        q1=args.q1,
        q2=args.q2,
        q3=args.q3,
        q4=args.q4,
        q5=args.q5,
        two_lectors=args.two_lectors,
    )
    result = {
        "variant": detect_variant(sequence),
        "sequence": sequence,
        "items": manifest["items"],
        "manifest": manifest,
    }

    if args.output:
        write_json(result, args.output)
    print_json(result)


if __name__ == "__main__":
    main()
