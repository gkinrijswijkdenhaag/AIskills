from __future__ import annotations

import argparse
from pathlib import Path

from _batch_common import load_json, print_json, repo_path
from _pptx_utils import create_custom_show


def main() -> None:
    parser = argparse.ArgumentParser(description="Create the Intro custom slide show in the merged batch PPTX using slide provenance.")
    parser.add_argument("--final", required=True, help="Path to the merged final PPTX")
    parser.add_argument("--provenance", required=True, help="Path to the merged slide provenance JSON")
    parser.add_argument("--manifest", help="Optional manifest JSON to resolve the Intro component path")
    parser.add_argument("--show-name", default="Intro", help="Custom slide show name")
    args = parser.parse_args()

    provenance = load_json(args.provenance)
    intro_component = None
    if args.manifest:
        manifest = load_json(args.manifest)
        component_registry = manifest.get("components") or manifest.get("manifest", {}).get("components", {})
        intro_component = repo_path(component_registry.get("intro"))

    if intro_component is None:
        components = [Path(entry["component"]) for entry in provenance.get("slides", [])]
        if not components:
            raise SystemExit("The provenance map does not contain any component slide entries.")
        intro_component = components[0]

    intro_slide_numbers = [
        int(entry["final_slide_no"])
        for entry in provenance.get("slides", [])
        if Path(entry["component"]).name == Path(intro_component).name
    ]
    if not intro_slide_numbers:
        raise SystemExit("Could not find Intro slides in the provenance map.")

    create_custom_show(repo_path(args.final), intro_slide_numbers, show_name=args.show_name)
    print_json({"final_pptx": str(repo_path(args.final)), "show_name": args.show_name, "intro_slide_numbers": intro_slide_numbers})


if __name__ == "__main__":
    main()
