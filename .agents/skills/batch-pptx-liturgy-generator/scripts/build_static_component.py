from __future__ import annotations

import argparse

from _batch_common import find_item, find_matching_record, load_json, print_json
from _builder_utils import build_static_component


def main() -> None:
    parser = argparse.ArgumentParser(description="Build a fixed or near-fixed batch component PPTX.")
    parser.add_argument("--input", required=True, help="Path to an item JSON or a full manifest JSON")
    parser.add_argument("--item", help="Optional manifest item id when --input points to a full manifest JSON")
    parser.add_argument("--output", help="Optional PPTX output path")
    parser.add_argument("--template", help="Optional template path override")
    parser.add_argument("--provenance", help="Optional JSON path for slide provenance metadata")
    args = parser.parse_args()

    data = load_json(args.input)
    item = data
    if "items" in data:
        if not args.item:
            raise SystemExit("--item is required when --input points to a full manifest JSON.")
        item = find_item(data, args.item)
        for field in ("qr_count", "qr_images"):
            if not item.get(field):
                source_value = data.get(field, data.get("manifest", {}).get(field))
                if source_value is not None and source_value != "" and source_value != []:
                    item = {**item, field: source_value}
        scripture_record = find_matching_record(data.get("scripture", []), item) if data.get("scripture") else None
        if scripture_record:
            item = {
                **item,
                **{
                    key: value
                    for key, value in scripture_record.items()
                    if key not in item or item.get(key) is None or item.get(key) == "" or item.get(key) == []
                },
            }
        if data.get("songs") and not item.get("song"):
            parent_song = next(
                (
                    record
                    for record in data.get("songs", [])
                    if record.get("parent_component") in {item.get("id"), item.get("template_key")}
                ),
                None,
            )
            if parent_song:
                item = {**item, "song": parent_song}

    output_path, provenance = build_static_component(
        item,
        template_path=args.template,
        output_path=args.output,
        provenance_path=args.provenance,
    )
    print_json({"output_pptx": str(output_path), "provenance": provenance})


if __name__ == "__main__":
    main()
