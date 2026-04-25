from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any


SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent


def _discover_repo_root() -> Path:
    for candidate in (SKILL_ROOT, *SKILL_ROOT.parents):
        if (candidate / ".git").exists():
            return candidate

    if SKILL_ROOT.parent.name == "skills" and SKILL_ROOT.parent.parent.name in {".agents", ".github", ".claude"}:
        return SKILL_ROOT.parent.parent.parent

    return SKILL_ROOT.parent


def _discover_template_dir(repo_root: Path) -> Path:
    candidates = [
        SKILL_ROOT / "assets" / "pptx_templates_HD",
        SKILL_ROOT / "assets" / "pptx_templates_halfHD",
    ]

    for candidate in candidates:
        if candidate.exists():
            return candidate

    return candidates[0]


REPO_ROOT = _discover_repo_root()
TEMPLATE_DIR = _discover_template_dir(REPO_ROOT)
DEFAULT_COMPONENT_DIR = REPO_ROOT / "components"
DEFAULT_OUTPUT_DIR = REPO_ROOT / "outputs"
MANIFEST_SCOPED_DIRS = {"components", "outputs"}
_LAST_JSON_DIR = REPO_ROOT


PLACEHOLDER_RE = re.compile(r"\{[A-Z0-9#_]+\}")


TEMPLATE_REGISTRY: dict[str, str] = {
    "intro": "Intro v1.pptx",
    "mededelingen": "Mededelingen v1.pptx",
    "intochtslied": "Intochtslied v1.pptx",
    "stil_gebed_opening": "StilGebed v1.pptx",
    "votum_en_groet": "VotumEnGroet v1.pptx",
    "aanvangstekst": "Aanvangstekst v1.pptx",
    "samenzang": "Samenzang v1.pptx",
    "zangbijdrage_1taal": "Zangbijdrage1Taal v1.pptx",
    "zangbijdrage_2talen": "Zangbijdrage2Talen v1.pptx",
    "kindernevendienst": "Kindernevendienst v1.pptx",
    "gebed_van_toenadering": "GebedvanToenadering v1.pptx",
    "genadeverkondiging": "Genadeverkondiging v1.pptx",
    "gods_woord_levensvernieuwing": "GodsWoordVoorLevensvernieuwing v1.pptx",
    "gebed_om_verlichting": "GebedomverlichtingmetdeHeiligeGeest v1.pptx",
    "schriftlezing_1taal": "Schriftlezing1Taal v1.pptx",
    "schriftlezing_2talen": "Schriftlezing2Talen v1.pptx",
    "kj473": "KJ473 v1.pptx",
    "prediking": "Prediking v1.pptx",
    "meditatief_moment": "MeditatiefMoment v1.pptx",
    "apostolische_geloofsbelijdenis": "ApostolischeGeloofbelijdenis v1.pptx",
    "voorbeden": "Voorbeden v1.pptx",
    "collecte": "Collecte1QR v1.pptx",
    "heilig_avondmaal": "HeiligAvondmaal v1.pptx",
    "slotlied": "Slotlied v1.pptx",
    "heenzending_stilgebed": "HeenzendingStilGebed v1.pptx",
}


def ensure_parent(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def repo_path(path_like: str | Path | None) -> Path | None:
    if path_like is None:
        return None
    path = Path(path_like)
    if path.is_absolute():
        return path
    if path.parts and path.parts[0] in MANIFEST_SCOPED_DIRS and _LAST_JSON_DIR != REPO_ROOT:
        return _LAST_JSON_DIR / path
    return REPO_ROOT / path


def resolve_template_path(template_key_or_path: str | Path | None, fallback_key: str | None = None) -> Path:
    if template_key_or_path is None:
        if fallback_key is None:
            raise ValueError("A template key or template path is required.")
        template_name = TEMPLATE_REGISTRY[fallback_key]
        return TEMPLATE_DIR / template_name

    path = Path(str(template_key_or_path))
    if path.suffix.lower() == ".pptx":
        return repo_path(path)  # type: ignore[return-value]

    if str(template_key_or_path) not in TEMPLATE_REGISTRY:
        raise KeyError(f"Unknown template key: {template_key_or_path}")
    return TEMPLATE_DIR / TEMPLATE_REGISTRY[str(template_key_or_path)]


def load_json(path: str | Path) -> Any:
    global _LAST_JSON_DIR
    resolved = repo_path(path)
    if resolved is None:
        raise ValueError("JSON path is required.")
    _LAST_JSON_DIR = resolved.parent
    return json.loads(resolved.read_text(encoding="utf-8-sig"))


def write_json(data: Any, path: str | Path) -> Path:
    resolved = repo_path(path)
    if resolved is None:
        raise ValueError("Output path is required.")
    ensure_parent(resolved)
    resolved.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    return resolved


def normalize_whitespace(text: str) -> str:
    text = text.replace("\r", "\n")
    text = re.sub(r"\n{3,}", "\n\n", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def slugify(text: str) -> str:
    text = normalize_whitespace(text).lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_") or "item"


def opposite_lang(lang: str) -> str:
    normalized = lang.lower().strip()
    if normalized not in {"nl", "id"}:
        raise ValueError(f"Unsupported language code: {lang}")
    return "id" if normalized == "nl" else "nl"


def join_lines(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return normalize_whitespace(value)
    if isinstance(value, (list, tuple)):
        pieces = [normalize_whitespace(str(item)) for item in value if str(item).strip()]
        return "\n".join(piece for piece in pieces if piece)
    return normalize_whitespace(str(value))


def choose_lang_value(record: dict[str, Any], stem: str, lang: str, default: str = "") -> str:
    for key in (f"{stem}_{lang}", f"{stem}{'_' + lang if stem else lang}"):
        value = record.get(key)
        if value:
            return join_lines(value)
    if stem in record and isinstance(record[stem], dict):
        nested = record[stem].get(lang)
        if nested:
            return join_lines(nested)
    return default


def clear_unresolved_placeholders(text: str) -> str:
    return PLACEHOLDER_RE.sub("", text).strip()


def derive_service_token(source_path: str | Path | None) -> str:
    if source_path is None:
        return "YYYYMMDD"
    path = Path(source_path)
    match = re.match(r"(\d{8})", path.stem)
    if match:
        return match.group(1)
    return "YYYYMMDD"


def build_final_output_name(service_token: str) -> str:
    return f"outputs/LITURGIE_{service_token}_BATCH.pptx"


def build_component_output(sequence_no: int, label: str) -> str:
    return f"components/{sequence_no:02d}_{slugify(label)}.pptx"


def find_item(manifest: dict[str, Any], item_id: str) -> dict[str, Any]:
    for item in manifest.get("items", []):
        if item.get("id") == item_id:
            return item
    raise KeyError(f"Could not find manifest item '{item_id}'.")


def find_matching_record(records: list[dict[str, Any]], item: dict[str, Any]) -> dict[str, Any] | None:
    item_id = item.get("id")
    item_type = item.get("type")
    template_key = item.get("template_key")
    for record in records:
        if item_id and record.get("item_id") == item_id:
            return record
        if item_id and record.get("id") == item_id:
            return record
        if template_key and record.get("template_key") == template_key and record.get("item_id") in {None, item_id}:
            return record
        if item_type and record.get("type") == item_type and record.get("item_id") in {None, item_id}:
            return record
    return None


def component_order_from_manifest(manifest: dict[str, Any]) -> list[str]:
    ordered: list[str] = []
    component_registry = manifest.get("components") or manifest.get("manifest", {}).get("components", {})
    intro_output = component_registry.get("intro")
    if intro_output:
        ordered.append(str(intro_output))

    previous_output: str | None = None
    for item in manifest.get("items", []):
        output = item.get("component_output")
        if not output:
            continue
        output = str(output)
        if item.get("component_mode") == "shared":
            previous_output = output
            continue
        if output != previous_output:
            ordered.append(output)
        previous_output = output
    return ordered


def print_json(data: Any) -> None:
    print(json.dumps(data, indent=2, ensure_ascii=False))
