#!/usr/bin/env python3
"""
Inventory a sermon notes PDF: what is on screen, what is notes.

    python scripts/inspect_source.py "Donkey & Sheep.pdf" --images art/

Print a page-by-page inventory. Warm accent-coloured spans are marked
[SCREEN] (that is the author's own "this goes on the screen" mark); everything
else is [NOTES]. Use the inventory to write deck.yaml; do not paste the source
into the deck wholesale.

PyMuPDF reads the real colour of every text span, so this works on the
exported PDF itself rather than on a screenshot.
"""

import argparse
import os
import re
import sys

try:
    import fitz  # PyMuPDF
except ImportError:
    sys.exit("pymupdf is required: pip install -r scripts/requirements.txt")


def hexcolor(n):
    return "%06X" % n


def is_accent(hexstr, accent=None):
    """Warm, saturated colour = the author's screen mark."""
    if accent:
        return hexstr.upper().lstrip("#") == accent.upper().lstrip("#")
    r, g, b = (int(hexstr[i:i + 2], 16) for i in (0, 2, 4))
    return r > 170 and g > 110 and b < 120 and (r - b) > 60


def is_white(hexstr):
    r, g, b = (int(hexstr[i:i + 2], 16) for i in (0, 2, 4))
    return r > 235 and g > 235 and b > 235


def clean(text):
    return re.sub(r"\s+", " ", text).strip()


def inventory(path, images_dir=None, accent=None, min_image=700):
    doc = fitz.open(path)
    print(f"# {os.path.basename(path)} — {doc.page_count} pages\n")

    for pno, page in enumerate(doc, 1):
        data = page.get_text("dict")
        lines = []
        for block in data["blocks"]:
            for line in block.get("lines", []):
                spans = [s for s in line["spans"] if s["text"].strip()]
                if not spans:
                    continue
                text = clean("".join(s["text"] for s in spans))
                sizes = [round(s["size"]) for s in spans]
                colors = [hexcolor(s["color"]) for s in spans]
                accent_ct = sum(len(s["text"]) for s in spans
                                if is_accent(hexcolor(s["color"]), accent))
                body_ct = sum(len(s["text"]) for s in spans)
                mark = "SCREEN" if accent_ct > body_ct * 0.5 else "NOTES "
                lines.append(f"  [{mark}] {max(sizes):>3}pt  {colors[0]}  {text}")

        print(f"--- page {pno} ---")
        print("\n".join(lines) if lines else "  (image only)")
        print()

        if images_dir:
            os.makedirs(images_dir, exist_ok=True)
            for i, info in enumerate(page.get_images(full=True), 1):
                xref = info[0]
                pix = fitz.Pixmap(doc, xref)
                if pix.width < min_image:
                    continue
                if pix.colorspace and pix.colorspace.n > 3:
                    pix = fitz.Pixmap(fitz.csRGB, pix)
                out = os.path.join(images_dir, f"page-{pno:02d}-{i}.png")
                pix.save(out)
                print(f"  image -> {out} ({pix.width}x{pix.height})")

    print("\nReminder: [SCREEN] spans become slides. [NOTES] spans become speaker notes.")
    print("Pages that are artwork or title slides count as-screen even with no accent text.")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("--images", help="directory to extract images into")
    ap.add_argument("--accent", help="exact accent colour, e.g. FDCB56")
    args = ap.parse_args()
    inventory(args.pdf, args.images, args.accent)
