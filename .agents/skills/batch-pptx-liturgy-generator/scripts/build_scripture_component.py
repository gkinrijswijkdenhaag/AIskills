from __future__ import annotations

import argparse
from pathlib import Path

from _batch_common import find_matching_record, load_json, print_json, repo_path
from _builder_utils import build_kj473_component, build_scripture_component


KJ473_RESPONSE_PRESETS = {
    "halleluja": ("Halleluja", "Haleluya"),
    "hosianna": ("Hosianna", "Hosiana"),
    "maranatha": ("Maranatha", "Maranatha"),
}


def _resolve_kj473_texts(args, entry: dict) -> tuple[str, str]:
    preset_key = str(entry.get("kj473_response") or entry.get("response_text_key") or args.kj473_response).strip().lower()
    if preset_key not in KJ473_RESPONSE_PRESETS:
        raise SystemExit(
            "Unsupported KJ473 response preset "
            f"'{preset_key}'. Use one of: {', '.join(sorted(KJ473_RESPONSE_PRESETS))}."
        )

    default_nl, default_id = KJ473_RESPONSE_PRESETS[preset_key]
    response_nl = str(entry.get("kj473_nl") or entry.get("response_text_nl") or args.kj473_nl_text or default_nl).strip()
    response_id = str(entry.get("kj473_id") or entry.get("response_text_id") or args.kj473_id_text or default_id).strip()
    return response_nl, response_id


def main() -> None:
    parser = argparse.ArgumentParser(description="Build a scripture-based component PPTX from a scripture manifest entry.")
    parser.add_argument("--input", required=True, help="Path to a scripture-entry JSON or a full manifest JSON")
    parser.add_argument("--item", help="Optional manifest item id to match against manifest['scripture']")
    parser.add_argument("--output", help="Optional PPTX output path")
    parser.add_argument("--template", help="Optional template path override")
    parser.add_argument("--provenance", help="Optional JSON path for slide provenance metadata")
    parser.add_argument("--kj473-output", help="Optional PPTX output path for a follow-up KJ473 component")
    parser.add_argument(
        "--kj473-response",
        default="halleluja",
        choices=sorted(KJ473_RESPONSE_PRESETS),
        help="Named bilingual response preset for the KJ473 component",
    )
    parser.add_argument(
        "--kj473-nl-text",
        help="Optional Dutch KJ473 response text override; defaults from --kj473-response",
    )
    parser.add_argument(
        "--kj473-id-text",
        help="Optional Indonesian KJ473 response text override; defaults from --kj473-response",
    )
    args = parser.parse_args()

    data = load_json(args.input)
    entry = data
    if "scripture" in data:
        if not args.item:
            raise SystemExit("--item is required when --input points to a full manifest JSON.")
        item = next((candidate for candidate in data.get("items", []) if candidate.get("id") == args.item), None)
        if item is None:
            raise SystemExit(f"Could not find manifest item '{args.item}'.")
        entry = find_matching_record(data.get("scripture", []), item) or {}
        entry = {**entry, **{key: value for key, value in item.items() if key not in entry}}

    output_path, provenance = build_scripture_component(
        entry,
        template_path=args.template,
        output_path=args.output,
        provenance_path=args.provenance,
    )

    result = {"output_pptx": str(output_path), "provenance": provenance}
    if args.kj473_output and (entry.get("include_kj473") or entry.get("kj473") or entry.get("response_component")):
        kj473_nl_text, kj473_id_text = _resolve_kj473_texts(args, entry)
        kj_output, kj_provenance = build_kj473_component(
            response_text_nl=kj473_nl_text,
            response_text_id=kj473_id_text,
            output_path=args.kj473_output,
        )
        result["kj473_output_pptx"] = str(kj_output)
        result["kj473_provenance"] = kj_provenance

    print_json(result)


if __name__ == "__main__":
    main()
