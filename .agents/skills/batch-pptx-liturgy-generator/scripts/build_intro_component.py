from __future__ import annotations

import argparse

from _batch_common import load_json, print_json
from _builder_utils import build_intro_component


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the Intro component PPTX from Intro v1.pptx and intro manifest data.")
    parser.add_argument("--manifest", required=True, help="Path to the full manifest JSON or a JSON file containing an intro object")
    parser.add_argument("--output", help="Optional PPTX output path; defaults to components/00_intro.pptx")
    parser.add_argument("--template", help="Optional template path; defaults to Intro v1.pptx")
    parser.add_argument("--provenance", help="Optional JSON path for slide provenance metadata")
    args = parser.parse_args()

    data = load_json(args.manifest)
    intro = data.get("intro", data)
    output_path, provenance = build_intro_component(
        intro,
        template_path=args.template,
        output_path=args.output,
        provenance_path=args.provenance,
    )
    print_json({"output_pptx": str(output_path), "provenance": provenance})


if __name__ == "__main__":
    main()
