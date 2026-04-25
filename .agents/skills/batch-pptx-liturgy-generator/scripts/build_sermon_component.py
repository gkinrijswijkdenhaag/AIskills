from __future__ import annotations

import argparse
from pathlib import Path

from _batch_common import load_json, print_json, repo_path
from _builder_utils import build_sermon_component


def _is_missing(value) -> bool:
    return value is None or value == "" or value == [] or value == {}


def _merge_missing(target: dict, fallback: dict) -> dict:
    merged = dict(target)
    for key, value in fallback.items():
        if _is_missing(merged.get(key)) and not _is_missing(value):
            merged[key] = value
    return merged


def _load_optional_json(path: Path) -> dict | None:
    if not path.exists():
        return None
    data = load_json(path)
    return data if isinstance(data, dict) else None


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the sermon component PPTX with one chosen slide language and the opposite language in notes.")
    parser.add_argument("--input", required=True, help="Path to normalized sermon JSON or a full manifest JSON")
    parser.add_argument("--q2", choices=["id", "nl"], help="Sermon slide language; defaults to manifest['q2'] when available")
    parser.add_argument("--q4", choices=["default", "italic_gold_quotes"], help="Quote styling mode; defaults to manifest['q4'] when available")
    parser.add_argument("--output", help="Optional PPTX output path")
    parser.add_argument("--template", help="Optional template path override")
    parser.add_argument("--provenance", help="Optional JSON path for slide provenance metadata")
    parser.add_argument("--title-nl", help="Optional Dutch sermon title override")
    parser.add_argument("--title-id", help="Optional Indonesian sermon title override")
    args = parser.parse_args()

    input_path = repo_path(args.input)
    if input_path is None:
        raise SystemExit("The sermon input path could not be resolved.")

    data = load_json(input_path)
    if not isinstance(data, dict):
        raise SystemExit("The sermon input JSON must be an object.")

    sibling_manifest = _load_optional_json(input_path.with_name("manifest.json")) if input_path.name.lower() != "manifest.json" else data
    sibling_manifest_sermon = sibling_manifest.get("sermon") if isinstance(sibling_manifest, dict) else None
    sermon_metadata = dict(sibling_manifest_sermon) if isinstance(sibling_manifest_sermon, dict) else {}

    if "pairs" in data and "sermon" not in data:
        sermon = _merge_missing(data, sermon_metadata)
        context = sibling_manifest or data
    else:
        sermon = dict(data.get("sermon", data))
        if not any(sermon.get(key) for key in ("pairs", "records", "sermon")):
            sibling_sermon = _load_optional_json(input_path.with_name("sermon.json"))
            if sibling_sermon is None:
                raise SystemExit("No normalized sermon content was found. Provide sermon.json directly or place sibling sermon.json next to manifest.json.")
            sermon = _merge_missing(sibling_sermon, sermon)
        context = data

    if args.title_nl:
        sermon["title_nl"] = args.title_nl
    if args.title_id:
        sermon["title_id"] = args.title_id

    q2 = args.q2 or context.get("q2") or sermon.get("q2") or "id"
    q4 = args.q4 or context.get("q4") or sermon.get("q4") or "default"

    output_path, provenance = build_sermon_component(
        sermon,
        slide_lang=q2,
        q4=q4,
        template_path=args.template,
        output_path=args.output or context.get("sermon_component") or context.get("component_output") or sermon.get("component_output"),
        provenance_path=args.provenance,
    )
    print_json({"output_pptx": str(output_path), "provenance": provenance})


if __name__ == "__main__":
    main()
