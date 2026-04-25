"""
Analyze the inner structure / ordering of liturgy .docx files.

Strategy
--------
- A .docx is a ZIP with word/document.xml inside.
- We extract every non-empty paragraph's text.
- "Headings" / structural items are identified as paragraphs that:
    a) use a named Heading style (w:styleId containing "Heading" or "Kop"),
    b) OR contain at least one bold run with text that looks like a liturgy label
       (short, <80 chars, not purely a song title / scripture ref).
- We normalise the labels to a canonical form (lowercase, strip punctuation)
  so minor spelling variants collapse into one key.
- The ordered list of canonical labels per file is the file's "liturgy sequence".
- We count identical sequences and report the most common one, plus deviants.
"""

import zipfile
import xml.etree.ElementTree as ET
import re
from pathlib import Path
from collections import Counter

# ── folders ────────────────────────────────────────────────────────────────────
BASE = Path(r"D:\__REPO_PERSONAL__\GKIN_RWDH_PPTX_Batch")
FOLDERS = [
    BASE / "2025" / "Liturgie",
    BASE / "2026" / "Liturgie",
]

# XML namespace
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# ── known liturgy item labels to recognise ─────────────────────────────────────
# Extend this list with every label used in your congregation's liturgy docs.
KNOWN_LABELS = [
    # Dutch Reformed / GKIN-style
    "votum",
    "groet",
    "amen",
    "drempelgebed",
    "aanvangsgebed",
    "openingsgebed",
    "openingslied",
    "intredepsalm",
    "intredegebed",
    "kyrie",
    "gloria",
    "geloofsbelijdenis",
    "tien geboden",
    "wet",
    "gebed om verlichting",
    "gebed",
    "stil gebed",
    "schriftlezing",
    "bijbellezing",
    "lezing",
    "tekst",
    "preek",
    "verkondiging",
    "overdenking",
    "prediking",
    "meditatie",
    "afkondigingen",
    "mededelingen",
    "collecte",
    "dankgebed",
    "voorbede",
    "voorbeden",
    "dankzegging",
    "slotlied",
    "slotzang",
    "zegen",
    "zegenbede",
    "wegzending",
    "wegzending en zegen",
    "zending en zegen",
    "zending",
    "lied",
    "lied van de maand",
    "psalm",
    "gezang",
    "opwekking",
    "lofprijzing",
    "kinderlied",
    "kinderdienst",
    "kindermoment",
    "kindernevendienst",
    "kinderen gaan naar nevendienst",
    "kindersluiting",
    "heilig avondmaal",
    "avondmaal",
    "tafelgebed",
    "doopdienst",
    "doop",
    "openbare geloofsbelijdenis",
    "belijdenis",
    "inzameling",
    "offers",
    "tweede collecte",
    "presentatie",
    "votum en groet",
    "votum/groet",
    "bemoediging",
    "bemoediging en groet",
    "drempelgebed / kyrie",
    "kyrie / gloria",
    "introitus",
    "woordverkondiging",
    # Indonesian variants
    "salam pembuka",
    "doa pembuka",
    "pengakuan iman",
    "firman tuhan",
    "khotbah",
    "doa syafaat",
    "doa penutup",
    "berkat",
    "nyanyian",
    "pujian",
    "kolekte",
    "pengiriman dan berkat",
    "votum dan salam",
    # Songs & Bible-reading items
    "intochtslied",
    "samenzang",
    "zangbijdrage",
    "gemeente zingt",
    "aanvangstekst",
    "gebed van toenadering",
    "genadeverkondiging",
    "gods woord voor levensvernieuwing",
    "apostolische geloofsbelijdenis",
    "dankofferande",
    "kinderen gaan naar de kindernevendienst",
]

KNOWN_SET = {lbl.lower() for lbl in KNOWN_LABELS}


def _normalise(text: str) -> str:
    """Lower-case, collapse whitespace, strip leading punctuation/numbers/articles."""
    t = text.strip().lower()
    t = re.sub(r"^[\d\.\:\-\s]+", "", t)   # strip leading numbering
    t = re.sub(r"^(de|het|een)\s+", "", t)  # strip leading Dutch articles
    t = re.sub(r"\s+", " ", t)
    return t


def _is_bold(para_elem) -> bool:
    """Return True if the paragraph has at least one bold run."""
    for r in para_elem.iter(W + "r"):
        rpr = r.find(W + "rPr")
        if rpr is not None:
            b = rpr.find(W + "b")
            if b is not None:
                val = b.get(W + "val", "true")
                if val not in ("false", "0"):
                    return True
    return False


def _has_heading_style(para_elem) -> bool:
    ppr = para_elem.find(W + "pPr")
    if ppr is None:
        return False
    ps = ppr.find(W + "pStyle")
    if ps is None:
        return False
    style_id = ps.get(W + "val", "").lower()
    return "heading" in style_id or "kop" in style_id or "title" in style_id


def _para_text(para_elem) -> str:
    parts = []
    for t in para_elem.iter(W + "t"):
        parts.append(t.text or "")
    return "".join(parts)


def _match_known(text: str):
    """Return the most specific KNOWN_LABELS entry that the text starts with (or equals)."""
    n = _normalise(text)
    # exact match
    if n in KNOWN_SET:
        return n
    # text starts with a known label (e.g. "Preek: titel van de preek")
    best = None
    for lbl in KNOWN_LABELS:
        ll = lbl.lower()
        if n.startswith(ll) and (best is None or len(ll) > len(best)):
            best = ll
    return best


# Header metadata prefixes to strip out of extracted sequences
METADATA_PREFIXES = (
    "liturgie gkin",
    "liturgie rwdh",
    "voorganger",
    "ouderling van dienst",
    "muzikale begeleiding",
    "voorzangers",
    "voorzanger",
    "organist",
    "pianist",
    "koor",
    "thema",
    "datum",
    "locatie",
)

# Item texts that look bold but are NOT liturgy items (e.g. sermon titles).
# They won't match KNOWN_LABELS, so for heading-style paragraphs we accept any;
# for bold non-heading paragraphs we only accept exact KNOWN_LABELS matches.
# Heading-style header metadata is filtered by METADATA_PREFIXES above.


def _is_metadata(text: str) -> bool:
    n = _normalise(text)
    return any(n.startswith(p) for p in METADATA_PREFIXES)


def extract_sequence(docx_path: Path) -> tuple[list[str], list[str]]:
    """
    Returns
    -------
    liturgy_items : list[str]   – only the recognised liturgical items in order
    raw_all       : list[str]   – everything extracted (for debugging)
    """
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                return ["<no document.xml>"], []
            with zf.open("word/document.xml") as fh:
                tree = ET.parse(fh)
    except Exception as exc:
        return [f"<error: {exc}>"], []

    root = tree.getroot()
    body = root.find(f".//{W}body")
    if body is None:
        return ["<no body>"], []

    raw_all = []
    liturgy_items = []

    for para in body.findall(W + "p"):
        text = _para_text(para).strip()
        if not text:
            continue

        # Criterion 1: heading style
        if _has_heading_style(para):
            norm = _normalise(text)
            raw_all.append(norm[:80])
            if _is_metadata(text):
                continue
            m = _match_known(text)
            if m:
                liturgy_items.append(m)
            else:
                # keep as-is for visibility of non-standard items
                liturgy_items.append("[?] " + norm[:60])
            continue

        # Criterion 2: bold + matches a known label.
        # No length guard — _match_known already restricts to known labels only,
        # so long padded items like "02. Stil gebed          (staande)" are fine.
        if _is_bold(para):
            norm = _normalise(text)
            raw_all.append(norm[:80])
            if _is_metadata(text):
                continue
            m = _match_known(text)
            if m:
                liturgy_items.append(m)

    # deduplicate consecutive identical items
    deduped = []
    for item in liturgy_items:
        if not deduped or item != deduped[-1]:
            deduped.append(item)
    return deduped, raw_all


# ── main ───────────────────────────────────────────────────────────────────────
def main():
    results = {}   # filename → liturgy_items list

    for folder in FOLDERS:
        for docx in sorted(folder.glob("*.docx")):
            seq, _raw = extract_sequence(docx)
            results[docx.name] = seq

    # ── print every file's clean liturgy sequence ─────────────────────
    print("\n" + "=" * 70)
    print("INDIVIDUAL LITURGY SEQUENCES  (clean)")
    print("=" * 70)
    for name, seq in results.items():
        print(f"\n[{name}]")
        if not seq:
            print("  (empty — no recognisable items found)")
        for i, item in enumerate(seq, 1):
            print(f"  {i:2}. {item}")

    # ── frequency analysis ─────────────────────────────────────────────
    seq_counter = Counter(tuple(s) for s in results.values())

    print("\n" + "=" * 70)
    print("FREQUENCY OF COMPLETE SEQUENCES  (sorted by count)")
    print("=" * 70)
    for seq_tuple, count in seq_counter.most_common():
        names = [n for n, s in results.items() if tuple(s) == seq_tuple]
        print(f"\nCount: {count}  →  {list(seq_tuple)}")
        for n in names:
            print(f"     {n}")

    # ── most common ────────────────────────────────────────────────────
    # Skip empty sequences when choosing "most common"
    non_empty = [(s, c) for s, c in seq_counter.most_common() if s]
    if not non_empty:
        print("No non-empty sequences found.")
        return
    most_common_seq, mc_count = non_empty[0]
    mc_files = [n for n, s in results.items() if tuple(s) == most_common_seq]

    print("\n" + "=" * 70)
    print(f"MOST COMMON PATTERN  (appears {mc_count}×, in {len(mc_files)} file(s))")
    print("=" * 70)
    for i, item in enumerate(most_common_seq, 1):
        print(f"  {i:2}. {item}")
    print("\n  → Files:")
    for f in mc_files:
        print(f"     {f}")

    # ── irregular ─────────────────────────────────────────────────────
    print("\n" + "=" * 70)
    print("IRREGULAR / DEVIANT LITURGIES  (differ from most-common pattern)")
    print("=" * 70)
    for name, seq in results.items():
        if tuple(seq) != most_common_seq:
            missing = sorted(set(most_common_seq) - set(seq))
            extra   = sorted(set(seq) - set(most_common_seq))
            print(f"\n  {name}")
            print(f"    sequence : {seq}")
            if missing:
                print(f"    MISSING  : {missing}")
            if extra:
                print(f"    EXTRA    : {extra}")
            if not missing and not extra:
                # same items, different order
                print("    NOTE: same items, different order")


if __name__ == "__main__":
    main()
