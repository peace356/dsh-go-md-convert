#!/usr/bin/env python3
"""Preview helpers for the md 转档 plugin.

  preview.py pdf  <in.pdf>  <out.png> [page]
      Render one page to a PNG under 1 MiB (the dsh-go asset limit).
  preview.py docx <in.docx>
      Print the document text as JSON (capped), for the Word preview panel.
"""
import json
import os
import sys

MAX_ASSET_BYTES = 1_000_000


def pdf(argv):
    import pymupdf

    src, out = argv[0], argv[1]
    wanted = int(argv[2]) if len(argv) > 2 else 1
    doc = pymupdf.open(src)
    total = doc.page_count
    if total == 0:
        raise SystemExit("empty pdf")
    index = max(0, min(wanted - 1, total - 1))
    dpi = 110
    while True:
        pix = doc[index].get_pixmap(dpi=dpi)
        pix.save(out)
        if os.path.getsize(out) <= MAX_ASSET_BYTES or dpi <= 60:
            break
        dpi -= 15
    print(json.dumps({"page": index + 1, "total": total, "dpi": dpi}))


def docx(argv):
    from docx import Document

    doc = Document(argv[0])
    parts = []
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text:
            parts.append(text)
    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            line = " | ".join(cell for cell in cells if cell != "")
            if line:
                parts.append(line)
    text = "\n".join(parts)
    print(json.dumps({"text": text[:3000], "truncated": len(text) > 3000}))


def main():
    if len(sys.argv) < 3:
        raise SystemExit("usage: preview.py pdf|docx <file> [out.png] [page]")
    kind, rest = sys.argv[1], sys.argv[2:]
    if kind == "pdf":
        pdf(rest)
    elif kind == "docx":
        docx(rest)
    else:
        raise SystemExit("unknown kind")


if __name__ == "__main__":
    main()
