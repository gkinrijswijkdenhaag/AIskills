from __future__ import annotations

import argparse

from _batch_common import component_order_from_manifest, load_json, print_json, repo_path
from _pptx_utils import merge_presentations


def main() -> None:
    parser = argparse.ArgumentParser(description="Merge ordered component PPTX files into one final batch deck.")
    parser.add_argument("--manifest", help="Optional manifest JSON that defines the ordered component list")
    parser.add_argument("--output", help="Optional output PPTX path; defaults to manifest['components']['final'] when a manifest is provided")
    parser.add_argument("--provenance", help="Optional JSON path for the merged slide provenance map")
    parser.add_argument("components", nargs="*", help="Component PPTX files to merge when no manifest is provided")
    args = parser.parse_args()

    if args.manifest:
        manifest = load_json(args.manifest)
        component_files = [repo_path(path) for path in component_order_from_manifest(manifest)]
        component_registry = manifest.get("components") or manifest.get("manifest", {}).get("components", {})
        output_path = args.output or component_registry.get("final")
    else:
        component_files = [repo_path(path) for path in args.components]
        output_path = args.output

    component_files = [path for path in component_files if path is not None]
    if not component_files:
        raise SystemExit("No component PPTX files were provided for merge.")
    if not output_path:
        raise SystemExit("An output PPTX path is required.")

    provenance = merge_presentations(component_files, output_path, provenance_path=args.provenance)
    print_json({"output_pptx": str(repo_path(output_path)), "components": [str(path) for path in component_files], "provenance": provenance})


if __name__ == "__main__":
    main()
