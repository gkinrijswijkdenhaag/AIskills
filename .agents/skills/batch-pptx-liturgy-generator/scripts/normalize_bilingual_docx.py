from __future__ import annotations

import argparse

from _batch_common import print_json, repo_path, write_json
from _docx_utils import extract_docx_media, normalize_announcements_docx, normalize_sermon_docx


def main() -> None:
    parser = argparse.ArgumentParser(description="Normalize a bilingual sermon or announcements DOCX into aligned language pairs.")
    parser.add_argument("docx_path", help="Path to the source DOCX")
    parser.add_argument("--kind", required=True, choices=["sermon", "announcements"], help="Document content kind")
    parser.add_argument("--output", help="Optional JSON output path")
    args = parser.parse_args()

    if args.kind == "announcements":
        result = normalize_announcements_docx(args.docx_path)
    else:
        result = normalize_sermon_docx(args.docx_path)

    if args.output:
        resolved_output = repo_path(args.output)
        if resolved_output is not None:
            media_dir = resolved_output.parent / "extracted_media"
            result["embedded_images"] = extract_docx_media(args.docx_path, output_dir=media_dir)
        write_json(result, args.output)
    print_json(result)


if __name__ == "__main__":
    main()
