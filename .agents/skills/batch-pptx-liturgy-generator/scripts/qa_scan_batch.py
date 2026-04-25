from __future__ import annotations

import argparse
from pathlib import Path
import re
from typing import Any

from pptx import Presentation

from _batch_common import component_order_from_manifest, load_json, print_json, repo_path, write_json
from _pptx_utils import get_notes_text, iter_text_shapes, read_custom_shows, smoke_test_component_merge_via_powerpoint


PLACEHOLDER_RE = re.compile(r"\{[A-Z0-9#_]+\}")
LIST_LITERAL_RE = re.compile(r"\[(?:\s*['\"][^\]\n]+['\"]\s*,?)+\s*\]")
REFERENCE_SLASH_END_RE = re.compile(r".+\s/\s*$")
REFERENCE_SLASH_BEFORE_CHAPTER_RE = re.compile(r".+\s/\s+\d+\s*:")


def _collect_slide_text(prs: Presentation) -> list[dict[str, Any]]:
    slides: list[dict[str, Any]] = []
    for index, slide in enumerate(prs.slides, start=1):
        texts: list[str] = []
        for shape in iter_text_shapes(slide):
            text = shape.text.strip()
            if text:
                texts.append(text)
        slides.append(
            {
                "slide_no": index,
                "text": "\n".join(texts),
                "notes": get_notes_text(slide),
                "hidden": slide._element.get("show") == "0",
            }
        )
    return slides


def _expected_components(manifest: dict[str, Any]) -> list[Path]:
    paths = [repo_path(path) for path in component_order_from_manifest(manifest)]
    return [path for path in paths if path is not None]


def _report_note_status(component_path: Path) -> dict[str, Any]:
    prs = Presentation(str(component_path))
    note_count = sum(1 for slide in prs.slides if get_notes_text(slide).strip())
    return {"component": str(component_path), "slides": len(prs.slides), "slides_with_notes": note_count}


def _content_findings(slide_info: list[dict[str, Any]]) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    for slide in slide_info:
        text = str(slide.get("text", ""))
        lines = [line.strip() for line in text.splitlines() if line.strip()]

        if LIST_LITERAL_RE.search(text):
            findings.append(
                {
                    "slide_no": slide["slide_no"],
                    "type": "raw_python_list_literal",
                    "message": "Rendered slide text contains a raw Python list literal instead of one person per line.",
                }
            )

        if lines == ["Ouderling van dienst", "Penatua kebaktian"]:
            findings.append(
                {
                    "slide_no": slide["slide_no"],
                    "type": "missing_ovd",
                    "message": "The OVD label slide is missing the actual ouderling van dienst name.",
                }
            )

        if lines == ["Prediking", "Khotbah"]:
            findings.append(
                {
                    "slide_no": slide["slide_no"],
                    "type": "missing_sermon_titles",
                    "message": "The sermon title slide is missing the Dutch and Indonesian sermon titles/themes.",
                }
            )

        if any(REFERENCE_SLASH_END_RE.fullmatch(line) or REFERENCE_SLASH_BEFORE_CHAPTER_RE.fullmatch(line) for line in lines):
            findings.append(
                {
                    "slide_no": slide["slide_no"],
                    "type": "dangling_scripture_separator",
                    "message": "A scripture header contains a dangling '/' separator instead of a collapsed single book name.",
                }
            )

    return findings


def main() -> None:
    parser = argparse.ArgumentParser(description="Run QA checks over batch component outputs and the final merged PPTX.")
    parser.add_argument("--manifest", required=True, help="Path to the batch manifest JSON")
    parser.add_argument("--component-dir", help="Optional component folder override")
    parser.add_argument("--final", help="Optional final PPTX override")
    parser.add_argument("--provenance", help="Optional merged-slide provenance JSON")
    parser.add_argument("--output", help="Optional JSON report output path")
    parser.add_argument("--skip-com-smoke-test", action="store_true", help="Skip the PowerPoint COM component-merge smoke-test")
    args = parser.parse_args()

    manifest = load_json(args.manifest)
    component_registry = manifest.get("components") or manifest.get("manifest", {}).get("components", {})
    expected_components = _expected_components(manifest)
    if args.component_dir:
        component_dir = repo_path(args.component_dir)
        expected_components = [component_dir / path.name for path in expected_components]

    final_pptx = repo_path(args.final or component_registry.get("final"))
    if final_pptx is None:
        raise SystemExit("The final PPTX path could not be resolved.")

    report: dict[str, Any] = {
        "components": [],
        "missing_components": [],
        "note_checks": [],
        "com_merge_smoke_test": {},
        "final_deck": {},
        "custom_show": {},
        "pass": True,
    }

    for component in expected_components:
        exists = component.exists()
        report["components"].append({"path": str(component), "exists": exists})
        if not exists:
            report["missing_components"].append(str(component))
            report["pass"] = False
        elif component.name.lower().startswith(("01_mededelingen",)) or "prediking" in component.name.lower():
            report["note_checks"].append(_report_note_status(component))

    if args.skip_com_smoke_test:
        report["com_merge_smoke_test"] = {
            "ran": False,
            "passed": None,
            "reason": "Skipped by --skip-com-smoke-test.",
        }
    else:
        smoke_test = smoke_test_component_merge_via_powerpoint(expected_components)
        report["com_merge_smoke_test"] = smoke_test
        if smoke_test.get("ran") and smoke_test.get("passed") is False:
            report["pass"] = False

    if not final_pptx.exists():
        report["pass"] = False
        report["final_deck"] = {"path": str(final_pptx), "exists": False}
    else:
        final_prs = Presentation(str(final_pptx))
        slide_info = _collect_slide_text(final_prs)
        unresolved = [
            {"slide_no": slide["slide_no"], "text": PLACEHOLDER_RE.findall(slide["text"])}
            for slide in slide_info
            if PLACEHOLDER_RE.search(slide["text"])
        ]
        hidden = [slide["slide_no"] for slide in slide_info if slide["hidden"]]
        report["final_deck"] = {
            "path": str(final_pptx),
            "exists": True,
            "slide_count": len(final_prs.slides),
            "hidden_slides": hidden,
            "unresolved_placeholders": unresolved,
            "content_findings": _content_findings(slide_info),
        }
        if unresolved or report["final_deck"]["content_findings"]:
            report["pass"] = False

    provenance = load_json(args.provenance) if args.provenance else None
    if final_pptx.exists():
        shows = read_custom_shows(final_pptx)
        intro_expected = []
        if provenance:
            intro_component = repo_path(component_registry.get("intro"))
            intro_expected = [
                int(entry["final_slide_no"])
                for entry in provenance.get("slides", [])
                if intro_component is not None and Path(entry["component"]).name == intro_component.name
            ]
        intro_actual = shows.get("Intro", [])
        report["custom_show"] = {
            "shows": shows,
            "intro_expected": intro_expected,
            "intro_actual": intro_actual,
            "matches": intro_expected == intro_actual if intro_expected else bool(intro_actual),
        }
        if not report["custom_show"]["matches"]:
            report["pass"] = False

    if args.output:
        write_json(report, args.output)
    print_json(report)


if __name__ == "__main__":
    main()