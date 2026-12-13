#!/usr/bin/env python3
"""
Normalise an edited deck back to the agreed FOH type scale.

Keeps every word the editor wrote; corrects only sizing, colour and the
subject-slide pattern. Reports what it changed.

    python scripts/normalize.py "input.pptx" "output.pptx"

Agreed scale (Verdana):
    scripture body   42 / 40 / 38   (largest that fits, max 7 lines)
    reference/label  28, gold, caps
    subject name     40, gold, above the rule
    statement        54, cream, bold
    list items       54
"""

import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from PIL import ImageFont, ImageDraw, Image

GOLD = RGBColor.from_string("E3B45C")
CREAM = RGBColor.from_string("F6F0E2")
FONT = "Verdana"
FONT_FILE = "/System/Library/Fonts/Supplemental/Verdana Bold.ttf"
ALLOWED = [42, 40, 38]
STATEMENT = 54
NAME = 40
LABEL = 28

_draw = ImageDraw.Draw(Image.new("RGB", (8, 8)))


def wrap(text, font, width_pt):
    words, lines, cur = text.split(), [], ""
    for w in words:
        trial = (cur + " " + w).strip()
        if _draw.textlength(trial, font=font) <= width_pt or not cur:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def fits(text, size, width_in=11.23, height_in=5.36, max_lines=7):
    font = ImageFont.truetype(FONT_FILE, int(size))
    lines = wrap(text, font, width_in * 72 * 0.985)
    return len(lines) <= max_lines and len(lines) * size * 1.30 <= height_in * 72


def pick_size(text, current):
    """Keep the editor's size when it is already on the scale and fits."""
    if current in ALLOWED and fits(text, current):
        return current
    for size in ALLOWED:
        if fits(text, size):
            return size
    return ALLOWED[-1]


def style_runs(shape, size, color, bold=True, spc=None, align=None):
    from pptx.enum.text import PP_ALIGN
    for para in shape.text_frame.paragraphs:
        if align is not None:
            para.alignment = align
        for run in para.runs:
            run.font.name = FONT
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.italic = False
            run.font.color.rgb = color
            if spc is not None:
                run.font._rPr.set("spc", str(spc))


def clean(text):
    return " ".join(text.split())


def size_of(shape):
    return max((r.font.size.pt for p in shape.text_frame.paragraphs
                for r in p.runs if r.font.size), default=0)


def main(src, dst):
    prs = Presentation(src)
    changes = []

    for idx, slide in enumerate(prs.slides, 1):
        texts = [s for s in slide.shapes
                 if s.has_text_frame and s.text_frame.text.strip()]
        if not texts:
            continue

        title = next((s for s in texts if size_of(s) >= 70), None)
        label = next((s for s in texts if size_of(s) == LABEL and s.text_frame.text.strip().isupper()), None)
        statement = next((s for s in texts if 50 <= size_of(s) < 70), None)
        body = next((s for s in texts if 34 <= size_of(s) < 50 and s is not title), None)

        # --- subject: kicker + big title + subtitle
        if title is not None:
            if label is not None and clean(label.text_frame.text) in ("FIRST", "SECOND"):
                label._element.getparent().remove(label._element)
                changes.append(f"slide {idx}: removed {clean(label.text_frame.text)!r} kicker")
                label = None

            title.left, title.top = Inches(1.05), Inches(1.98)
            title.width, title.height = Inches(11.2), Inches(0.75)
            style_runs(title, NAME, GOLD)
            changes.append(f"slide {idx}: {clean(title.text_frame.text)!r} -> {NAME}pt gold")

            for sh in slide.shapes:
                if sh.shape_type == 1:
                    sh.top = Inches(2.96)

            sub = statement or body
            if sub is not None:
                sub.left, sub.top = Inches(1.05), Inches(3.22)
                sub.width, sub.height = Inches(11.2), Inches(2.3)
                style_runs(sub, STATEMENT, CREAM)
                changes.append(f"slide {idx}: {clean(sub.text_frame.text)[:40]!r} -> {STATEMENT}pt")

        # --- list slide: gold label + items (e.g. Biblical Truths)
        elif statement is not None and label is not None:
            label_text = clean(label.text_frame.text)
            if label.text_frame.text != label_text:
                label.text_frame.text = label_text
                changes.append(f"slide {idx}: label spacing -> {label_text!r}")
            style_runs(label, LABEL, GOLD, spc=200, align=PP_ALIGN.LEFT)
            style_runs(statement, STATEMENT, CREAM, align=PP_ALIGN.LEFT)
            changes.append(f"slide {idx}: list items -> {STATEMENT}pt, left aligned")

        # --- scripture: reference + body
        elif body is not None and label is not None:
            ref_text = clean(label.text_frame.text)
            if label.text_frame.text != ref_text:
                label.text_frame.text = ref_text
                changes.append(f"slide {idx}: reference spacing -> {ref_text!r}")
            style_runs(label, LABEL, GOLD, spc=200, align=PP_ALIGN.LEFT)

            current = size_of(body)
            size = pick_size(clean(body.text_frame.text), current)
            style_runs(body, size, CREAM)
            if size != current:
                changes.append(f"slide {idx}: body {current:g}pt -> {size}pt")

    prs.save(dst)
    print(f"saved {dst}")
    for c in changes:
        print("  " + c)
    if not changes:
        print("  nothing to change")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
