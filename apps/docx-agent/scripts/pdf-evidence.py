"""Extract physical page coordinates from a rendered PDF with PyMuPDF."""
import json
import sys

import fitz


with fitz.open(sys.argv[1], filetype="pdf") as pdf:
    pages = []
    lines = []
    for number, page in enumerate(pdf, 1):
        rect = page.rect
        pages.append(dict(page=number, widthPt=rect.width, heightPt=rect.height))
        for block in page.get_text("dict", flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES, sort=True)["blocks"]:
            for line in block.get("lines", []):
                text = "".join(span["text"] for span in line["spans"]).strip()
                if text:
                    x, y, right, bottom = line["bbox"]
                    lines.append(dict(page=number, text=text, leftPt=x, topPt=y, rightPt=right, bottomPt=bottom))
    print(json.dumps(dict(pages=pages, lines=lines, outline=pdf.get_toc()), ensure_ascii=True))
