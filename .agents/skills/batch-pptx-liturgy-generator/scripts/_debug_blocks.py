"""Temporary debug helper to inspect DOCX block structure."""
import sys
from _docx_utils import extract_docx_blocks, looks_like_title, detect_language

path = sys.argv[1]
blocks = extract_docx_blocks(path)
for b in blocks:
    if b["type"] == "paragraph":
        t = b["text"][:80].replace("\n", " ")
        print(f'bold={b["bold"]} style={b["style_id"]!r:18} title={looks_like_title(b)} lang={detect_language(b["text"])} | {t!r}')
