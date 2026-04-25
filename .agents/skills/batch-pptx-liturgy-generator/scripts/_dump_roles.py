"""One-shot helper: dump all blocks (paragraphs + tables) from a DOCX."""
import sys
from _docx_utils import extract_docx_blocks

path = sys.argv[1]
blocks = extract_docx_blocks(path)
for i, b in enumerate(blocks, 1):
    if b["type"] == "table":
        print(f"TABLE {i}:")
        for ri, row in enumerate(b["rows"], 1):
            print(f"  R{ri:02d}: {row}")
    else:
        label = "T" if b.get("bold") else "P"
        print(f"{label}{i:03d}: {b['text']}")
