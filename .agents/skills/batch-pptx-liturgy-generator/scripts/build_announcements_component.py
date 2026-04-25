from __future__ import annotations

import argparse

from _batch_common import load_json, print_json, repo_path
from _builder_utils import build_announcements_component


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the Mededelingen component PPTX in one slide language with the translation in notes.")
    parser.add_argument("--input", required=True, help="Path to normalized announcements JSON or a full manifest JSON")
    parser.add_argument("--q1", required=True, choices=["id", "nl"], help="Announcement slide language")
    parser.add_argument("--output", help="Optional PPTX output path")
    parser.add_argument("--template", help="Optional template path; defaults to Mededelingen v1.pptx")
    parser.add_argument("--ovd", default="", help="Optional override for the OVD text on slide 1")
    parser.add_argument("--provenance", help="Optional JSON path for slide provenance metadata")
    args = parser.parse_args()

    input_path = repo_path(args.input)
    data = load_json(args.input)
    announcements_source = data
    if "manifest" in data and not data.get("topics") and not data.get("announcements"):
        manifest_path = input_path
        announcements_json = manifest_path.with_name("announcements.json") if manifest_path is not None else None
        if announcements_json is not None and announcements_json.exists():
            announcements_source = load_json(announcements_json)

    announcements = {"topics": announcements_source.get("topics", announcements_source.get("announcements", []))}
    if "embedded_images" in announcements_source:
        announcements["embedded_images"] = announcements_source["embedded_images"]

    if not args.ovd and "intro" in data:
        args.ovd = str(data["intro"].get("ouderling_van_dienst", ""))
    if not args.ovd:
        intro_json = input_path.with_name("intro.json") if input_path is not None else None
        if intro_json is not None and intro_json.exists():
            intro = load_json(intro_json)
            args.ovd = str(intro.get("ouderling_van_dienst", ""))
    if not args.ovd and "manifest" in data:
        manifest_dir = input_path
        intro_json = manifest_dir.with_name("intro.json") if manifest_dir is not None else None
        if intro_json is not None and intro_json.exists():
            intro = load_json(intro_json)
            args.ovd = str(intro.get("ouderling_van_dienst", ""))

    output_path, provenance = build_announcements_component(
        announcements,
        slide_lang=args.q1,
        template_path=args.template,
        output_path=args.output,
        ovd=args.ovd,
        provenance_path=args.provenance,
    )
    print_json({"output_pptx": str(output_path), "provenance": provenance})


if __name__ == "__main__":
    main()
