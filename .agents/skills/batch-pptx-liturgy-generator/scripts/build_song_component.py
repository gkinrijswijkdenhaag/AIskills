from __future__ import annotations

import argparse

from _batch_common import find_matching_record, load_json, print_json
from _builder_utils import build_song_component


def main() -> None:
    parser = argparse.ArgumentParser(description="Build a song or Zangbijdrage component PPTX from a song manifest record.")
    parser.add_argument("--input", required=True, help="Path to a song-record JSON or a full manifest JSON")
    parser.add_argument("--item", help="Optional manifest item id to match against manifest['songs']")
    parser.add_argument("--output", help="Optional PPTX output path")
    parser.add_argument("--template", help="Optional template path override")
    parser.add_argument("--provenance", help="Optional JSON path for slide provenance metadata")
    args = parser.parse_args()

    data = load_json(args.input)
    song = data
    if "songs" in data:
        if not args.item:
            raise SystemExit("--item is required when --input points to a full manifest JSON.")
        item = next((entry for entry in data.get("items", []) if entry.get("id") == args.item), None)
        if item is None:
            raise SystemExit(f"Could not find manifest item '{args.item}'.")
        song = find_matching_record(data.get("songs", []), item) or {}
        song = {**song, **{key: value for key, value in item.items() if key not in song}}

    output_path, provenance = build_song_component(
        song,
        template_path=args.template,
        output_path=args.output,
        provenance_path=args.provenance,
    )
    print_json({"output_pptx": str(output_path), "provenance": provenance})


if __name__ == "__main__":
    main()