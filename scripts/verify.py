#!/usr/bin/env python3
"""
Verify a deck: render preview PNGs, then audit it.

    python scripts/verify.py examples/donkey-and-sheep/deck.yaml

Checks, per slide:
  - an explicit <p:bg> fill exists (the ProPresenter white-background trap)
  - text fits its box with PowerPoint's line metrics
  - body text is at or above the theme's minimum size
  - every text colour clears 4.5:1 against the background
  - every picture has alt text

Writes preview/slide-NN.png and contact-N.png next to the deck.
Exits non-zero if anything fails, so it can gate a build.
"""

import io
import os
import sys

import yaml
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.util import Emu

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from build import load_theme, resolve_font  # noqa: E402

DPI = 120
EMU_IN = 914400
MIN_CONTRAST = 4.5


def px(emu):
    return emu / EMU_IN * DPI


def lum(hexstr):
    h = hexstr.lstrip("#")
    c = [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    c = [x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4 for x in c]
    return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]


def contrast(a, b):
    la, lb = lum(a), lum(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def wrap(draw, text, font, width):
    words, lines, cur = text.split(), [], ""
    for w in words:
        trial = (cur + " " + w).strip()
        if draw.textlength(trial, font=font) <= width or not cur:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def render(prs, outdir):
    os.makedirs(outdir, exist_ok=True)
    W, H = int(px(prs.slide_width)), int(px(prs.slide_height))
    for idx, slide in enumerate(prs.slides, 1):
        img = Image.new("RGB", (W, H), (12, 12, 13))
        draw = ImageDraw.Draw(img)
        for shape in slide.shapes:
            x, y, w, h = px(shape.left), px(shape.top), px(shape.width), px(shape.height)
            if shape.shape_type == 13:
                pic = Image.open(io.BytesIO(shape.image.blob)).convert("RGBA")
                pic = pic.resize((max(1, int(w)), max(1, int(h))), Image.LANCZOS)
                img.paste(pic, (int(x), int(y)), pic)
                draw = ImageDraw.Draw(img)
                continue
            if shape.has_text_frame and shape.text_frame.text.strip():
                blocks, total = [], 0
                for p in shape.text_frame.paragraphs:
                    if not p.runs:
                        continue
                    r = p.runs[0]
                    size = r.font.size.pt if r.font.size else 18
                    bold, italic = bool(r.font.bold), bool(r.font.italic)
                    fam = r.font.name or "Georgia"
                    color = "#%s" % str(r.font.color.rgb)
                    spc = r.font._rPr.get("spc")
                    tracking = int(spc) / 100 * DPI / 72 if spc else 0
                    ls = p.line_spacing or 1.0
                    font = ImageFont.truetype(resolve_font(fam, bold, italic), int(round(size * DPI / 72)))
                    text = "".join(run.text for run in p.runs)
                    lines = wrap(draw, text, font, w)
                    lh = size * DPI / 72 * 1.2 * ls
                    blocks.append((lines, font, color, tracking, lh, p.alignment))
                    total += lh * len(lines)
                anchor = str(shape.text_frame.vertical_anchor)
                ty = y + ((h - total) / 2 if "MIDDLE" in anchor else 0)
                if "BOTTOM" in anchor:
                    ty = y + h - total
                for (lines, font, color, tracking, lh, align) in blocks:
                    for ln in lines:
                        tw = draw.textlength(ln, font=font) + tracking * max(0, len(ln) - 1)
                        tx = x
                        if align is not None and "CENTER" in str(align):
                            tx = x + (w - tw) / 2
                        elif align is not None and "RIGHT" in str(align):
                            tx = x + w - tw
                        if tracking:
                            cx = tx
                            for ch in ln:
                                draw.text((cx, ty), ch, font=font, fill=color)
                                cx += draw.textlength(ch, font=font) + tracking
                        else:
                            draw.text((tx, ty), ln, font=font, fill=color)
                        ty += lh
            else:
                try:
                    if shape.fill.type == 1:
                        draw.rectangle([x, y, x + w, y + max(1, h)],
                                       fill="#%s" % str(shape.fill.fore_color.rgb))
                except Exception:
                    pass
        img.save(os.path.join(outdir, f"slide-{idx:02d}.png"))

    files = sorted(f for f in os.listdir(outdir) if f.startswith("slide-"))
    tw, th, cols = 640, 360, 3
    for page in range(0, len(files), 9):
        rows = (len(files[page:page + 9]) + cols - 1) // cols
        sheet = Image.new("RGB", (cols * tw + 40, rows * th + 40), (30, 30, 30))
        for i, fn in enumerate(files[page:page + 9]):
            im = Image.open(os.path.join(outdir, fn)).resize((tw, th), Image.LANCZOS)
            r, c = divmod(i, cols)
            sheet.paste(im, (10 + c * (tw + 10), 10 + r * (th + 10)))
        sheet.save(os.path.join(outdir, f"contact-{page // 9 + 1}.png"))


def audit(prs, theme):
    problems = []
    smallest = 99
    body_smallest = 99
    for idx, slide in enumerate(prs.slides, 1):
        xml = slide._element.xml
        if "<p:bg>" not in xml:
            problems.append(f"slide {idx}: no explicit slide background (will import white)")
        for shape in slide.shapes:
            if shape.shape_type == 13:
                descr = shape._element.nvPicPr.cNvPr.get("descr")
                if not descr:
                    problems.append(f"slide {idx}: picture without alt text")
                continue
            if not (shape.has_text_frame and shape.text_frame.text.strip()):
                continue
            w = shape.width / EMU_IN * 72
            h = shape.height / EMU_IN * 72
            total = 0
            for p in shape.text_frame.paragraphs:
                if not p.runs:
                    continue
                r = p.runs[0]
                size = r.font.size.pt if r.font.size else 18
                smallest = min(smallest, size)
                body = "".join(run.text for run in p.runs)
                if (r.font.name == theme.serif and r.font.bold
                        and not r.font.italic and len(body) > 60):
                    body_smallest = min(body_smallest, size)
                font = ImageFont.truetype(
                    resolve_font(r.font.name or "Georgia", bool(r.font.bold), bool(r.font.italic)),
                    int(size))
                lines = wrap(ImageDraw.Draw(Image.new("RGB", (8, 8))), body, font, w * 0.99)
                total += len(lines) * size * 1.136 * (p.line_spacing or 1.0)
                color = "#%s" % str(r.font.color.rgb)
                ratio = contrast(color, theme.bg_top)
                if ratio < MIN_CONTRAST:
                    problems.append(
                        f"slide {idx}: text {color} is {ratio:.1f}:1 on the background")
            if total > h + 2:
                problems.append(
                    f"slide {idx}: text overflows its box ({total / 72:.2f}in in {h / 72:.2f}in)")
    if body_smallest < theme.min_size:
        problems.append(
            f"scripture body drops to {body_smallest}pt, theme minimum is {theme.min_size}pt")
    return problems, body_smallest


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("manifest")
    args = ap.parse_args()

    base = os.path.dirname(os.path.abspath(args.manifest))
    with open(args.manifest) as f:
        spec = yaml.safe_load(f)

    theme_path = spec.get("theme", "sanctuary.json")
    if not os.path.isabs(theme_path):
        theme_path = os.path.normpath(os.path.join(base, theme_path))
    if not os.path.exists(theme_path):
        theme_path = os.path.join(os.path.dirname(HERE), "themes", "sanctuary.json")
    theme = load_theme(theme_path)

    out = spec.get("output") or "deck.pptx"
    out = out if os.path.isabs(out) else os.path.normpath(os.path.join(base, out))
    prs = Presentation(out)

    preview_dir = os.path.join(os.path.dirname(out), "preview")
    render(prs, preview_dir)

    problems, smallest = audit(prs, theme)
    print(f"{len(prs.slides)} slides · {theme.name} · smallest text {smallest}pt")
    print(f"previews: {preview_dir}")
    if problems:
        print("\nISSUES")
        for p in problems:
            print("  -", p)
        sys.exit(1)
    print("all checks passed")


if __name__ == "__main__":
    main()
