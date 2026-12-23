#!/usr/bin/env python3
"""
Verify a deck: render preview PNGs, then audit it.

    python scripts/verify.py examples/donkey-and-sheep/deck.yaml

Checks, per slide:
  - an explicit slide background declaration exists (solid for baked themes,
    explicit noFill for transparent ProPresenter themes)
  - text fits its box with PowerPoint's line metrics
  - body text is at or above the theme's minimum size
  - every text colour clears 4.5:1 against the background
  - every picture has alt text
  - when a manifest is available: pattern rules (song size/line count/no
    punctuation/lower third, statement label/body alignment and scale)

Writes preview/slide-NN.png and contact-N.png next to the deck.  The service
verifier imports render()/audit() and adds per-deck backgrounds and contact
sheets.  Exits non-zero if anything fails, so it can gate a build.
"""

import argparse
import html
import io
import math
import os
import re
import sys

import yaml
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from build import (SLIDE_H, SLIDE_W, apply_slide_defaults, grouped_ranges,  # noqa: E402
                   load_theme, read_powerpoint_sections, resolve_font, resolve_theme)

DPI = 144
EMU_IN = 914400
MIN_CONTRAST = 4.5
SONG_PUNCT = re.compile(r"[.,;:!?\"'“”‘’]")
TOL = 0.035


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
    return lines or [""]


def _line_height_pt(p, size):
    """PowerPoint line height used by the layout audit.

    Exact spacing (Length from spcPts) is used as-is.  Multiplier spacing uses
    the conservative 1.136 factor the original sermon audit was tuned to.
    """
    ls = p.line_spacing
    if ls is None:
        return size * 1.2
    if hasattr(ls, "pt"):
        return float(ls.pt)
    return size * 1.136 * float(ls)


def render(prs, outdir, background_path=None):
    """Render each slide to outdir/slide-NN.png.

    background_path is the still frame of a ProPresenter motion background,
    used to composite transparent decks.  Baked decks carry their own picture.
    """
    os.makedirs(outdir, exist_ok=True)
    for old in os.listdir(outdir):
        if re.match(r"slide-\d+\.png$", old) or re.match(r"contact-\d+\.png$", old):
            os.remove(os.path.join(outdir, old))
    W, H = int(px(prs.slide_width)), int(px(prs.slide_height))
    base_bg = None
    if background_path:
        base_bg = Image.open(background_path).convert("RGB").resize((W, H), Image.LANCZOS)
    draw0 = ImageDraw.Draw(Image.new("RGB", (8, 8)))
    for idx, slide in enumerate(prs.slides, 1):
        if base_bg is not None:
            img = base_bg.copy()
        elif slide._element.xml.find("<p:bg>") >= 0 and "<a:noFill" in slide._element.xml.split("</p:bg>")[0]:
            img = Image.new("RGB", (W, H), (10, 12, 18))
        else:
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
                    font = ImageFont.truetype(
                        resolve_font(fam, bold, italic),
                        int(round(size * DPI / 72)))
                    text = "".join(run.text for run in p.runs)
                    if tracking:
                        # wrap approximately using a slightly wider measure
                        plain_font = font
                        lines = wrap(draw, text, plain_font, max(1, w + tracking * max(0, len(text) - 1)))
                    else:
                        lines = wrap(draw, text, font, w)
                    lh = _line_height_pt(p, size) * DPI / 72
                    blocks.append((lines, font, color, tracking, lh, p.alignment))
                    total += lh * len(lines)
                anchor = str(shape.text_frame.vertical_anchor)
                ty = y + ((h - total) / 2 if "MIDDLE" in anchor else 0)
                if "BOTTOM" in anchor:
                    ty = y + h - total
                for (lines, font, color, tracking, lh, align) in blocks:
                    for ln in lines:
                        tw = (draw.textlength(ln, font=font) + tracking * max(0, len(ln) - 1)) if tracking \
                            else draw.textlength(ln, font=font)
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


def _title_font(px_size):
    for fam, bold in (("CMG Sans", True), ("Verdana", True), ("Arial", True)):
        try:
            return ImageFont.truetype(resolve_font(fam, bold, False), px_size)
        except SystemExit:
            continue
    return ImageFont.load_default()


def make_contact_sheet(files, outpath, title=None, cols=4, width=2000):
    """One image per deck, styled like the existing 04 Previews sheets."""
    if not files:
        return
    margin, gap, title_h = 20, 20, 44
    cell_w = (width - 2 * margin - (cols - 1) * gap) // cols
    cell_h = round(cell_w * SLIDE_H / SLIDE_W)
    label_h = 26
    rows = math.ceil(len(files) / cols)
    height = margin + title_h + rows * (cell_h + label_h + 8) + 6
    sheet = Image.new("RGB", (width, height), (28, 28, 28))
    draw = ImageDraw.Draw(sheet)
    if title:
        tf = _title_font(27)
        draw.text((margin, margin - 4), title.upper(), font=tf, fill=(248, 243, 232))
    num_font = _title_font(15)
    for i, fn in enumerate(files):
        r, c = divmod(i, cols)
        x = margin + c * (cell_w + gap)
        y = margin + title_h + r * (cell_h + label_h + 8)
        im = Image.open(fn).convert("RGB").resize((cell_w, cell_h), Image.LANCZOS)
        sheet.paste(im, (x, y))
        draw.text((x + 2, y + cell_h + 4), str(i + 1), font=num_font, fill=(190, 184, 174))
    sheet.save(outpath)


def make_contact_pages(files, outdir, cols=3, rows=3, tw=640, th=360):
    """Legacy sermon contact-1.png ... pages (9 slides per page)."""
    for old in os.listdir(outdir):
        if re.match(r"contact-\d+\.png$", old):
            os.remove(os.path.join(outdir, old))
    per = cols * rows
    for page in range(0, len(files), per):
        chunk = files[page:page + per]
        nrows = (len(chunk) + cols - 1) // cols
        sheet = Image.new("RGB", (cols * tw + 40, nrows * th + 40), (30, 30, 30))
        for i, fn in enumerate(chunk):
            im = Image.open(os.path.join(outdir, fn)).resize((tw, th), Image.LANCZOS)
            r, c = divmod(i, cols)
            sheet.paste(im, (10 + c * (tw + 10), 10 + r * (th + 10)))
        sheet.save(os.path.join(outdir, f"contact-{page // per + 1}.png"))


def section_problems(prs, slides_spec):
    """Check slide `group` labels and PowerPoint sections agree."""
    if not slides_spec:
        return []
    if not any(s.get("group") for s in slides_spec):
        return []
    problems = []
    try:
        expected = grouped_ranges(slides_spec)
    except ValueError as exc:
        return [f"groups: {exc}"]
    actual = read_powerpoint_sections(prs)
    exp_simple = [(name, list(range(a + 1, b + 2))) for name, a, b in expected]
    if not actual:
        return ["no PowerPoint sections found for grouped slides (rebuild the deck)"]
    if actual != exp_simple:
        problems.append(
            f"PowerPoint sections do not match manifest groups: "
            f"found {[(n, len(i)) for n, i in actual]}, expected {[(n, len(i)) for n, i in exp_simple]}")
    return problems


def _text_shapes(slide):
    return [s for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip()]


def _shape_text(shape):
    return "\n".join(p.text for p in shape.text_frame.paragraphs)


def _run_sizes(shape):
    return [r.font.size.pt for p in shape.text_frame.paragraphs for r in p.runs if r.font.size]


def _norm(text):
    return " ".join(str(text).split())


def _box_close(shape, box, tol=TOL):
    x, y, w, h = box
    return (abs(shape.left / EMU_IN - x) <= tol and abs(shape.top / EMU_IN - y) <= tol
            and abs(shape.width / EMU_IN - w) <= tol and abs(shape.height / EMU_IN - h) <= tol)


def _spec_lines(spec, theme):
    if spec.get("lines"):
        lines = [str(x) for x in spec["lines"]]
    else:
        text = str(spec.get("text", ""))
        lines = [x.strip() for x in text.splitlines() if x.strip()]
    return [x.upper() if theme.uppercase else x for x in lines]


def audit(prs, theme, slides_spec=None):
    """Return (problems, stats). slides_spec enables pattern-level checks."""
    problems = []
    stats = {"smallest": 99, "body_smallest": 99, "songs": 0, "statements": 0}
    bg_ref = theme.contrast_bg if theme.transparent else theme.bg_top
    min_statement = int(theme.data.get("sizes", {}).get("statement_min", 44))
    label_size = int(theme.data.get("sizes", {}).get("label", 28))
    song_size = theme.song_size
    layout_song = theme.box("song", (0.55, 4.78, 12.23, 2.36))
    layout_label = theme.box("label", (0.80, 0.38, 11.73, 0.55))
    layout_statement = theme.box("statement", (0.80, 1.24, 11.73, 5.62))
    layout_statement_sub = theme.box("statement_subline", layout_statement)
    layout_subline = theme.box("subline", (0.80, 6.02, 11.73, 0.50))
    subline_size = int(theme.data.get("sizes", {}).get("subline", 28))
    align_word = "CENTER" if theme.align == "center" else "LEFT"

    for idx, slide in enumerate(prs.slides, 1):
        xml = slide._element.xml
        if "<p:bg>" not in xml:
            problems.append(f"slide {idx}: no explicit slide background declaration")
        elif theme.transparent and "<a:noFill" not in xml.split("</p:bg>")[0]:
            problems.append(f"slide {idx}: transparent theme slide is not an explicit noFill background")
        texts = _text_shapes(slide)
        spec = slides_spec[idx - 1] if slides_spec and idx - 1 < len(slides_spec) else None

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
                stats["smallest"] = min(stats["smallest"], size)
                body = "".join(run.text for run in p.runs)
                if not theme.transparent and (r.font.name == theme.serif and r.font.bold
                                              and not r.font.italic and len(body) > 60):
                    stats["body_smallest"] = min(stats["body_smallest"], size)
                if r.font.italic:
                    problems.append(f"slide {idx}: italic text ({body[:30]!r})")
                fam = r.font.name or "Georgia"
                if fam not in (theme.serif, theme.sans):
                    problems.append(f"slide {idx}: unexpected font {fam!r}")
                try:
                    font = ImageFont.truetype(
                        resolve_font(fam, bool(r.font.bold), bool(r.font.italic)), int(round(size)))
                    lines = wrap(ImageDraw.Draw(Image.new("RGB", (8, 8))), body, font, w * 0.99)
                except SystemExit as e:
                    problems.append(f"slide {idx}: {e}")
                    continue
                total += len(lines) * _line_height_pt(p, size)
                color = "#%s" % str(r.font.color.rgb)
                ratio = contrast(color, bg_ref)
                if ratio < MIN_CONTRAST:
                    problems.append(
                        f"slide {idx}: text {color} is {ratio:.1f}:1 on the background")
            if total > h + 2:
                problems.append(
                    f"slide {idx}: text overflows its box ({total / 72:.2f}in in {h / 72:.2f}in)")

        if not spec:
            continue
        stype = spec.get("type")
        # universal caps rule for themes that ask for ALL CAPS text
        if theme.uppercase:
            for sh in texts:
                if sh.text_frame.text != sh.text_frame.text.upper():
                    problems.append(f"slide {idx}: text is not all caps: {sh.text_frame.text[:40]!r}")

        if stype == "song":
            stats["songs"] += 1
            if len(texts) != 1:
                problems.append(f"slide {idx}: song slide must have exactly one text box (found {len(texts)})")
                continue
            tb = texts[0]
            ps = [p for p in tb.text_frame.paragraphs if p.text.strip()]
            expected = _spec_lines(spec, theme)
            if len(ps) > theme.song_max_lines:
                problems.append(f"slide {idx}: song has {len(ps)} lines (max {theme.song_max_lines})")
            actual = [_norm(p.text) for p in ps]
            if actual != [_norm(x) for x in expected]:
                problems.append(f"slide {idx}: lyric text does not match manifest")
            for p in ps:
                if p.alignment is None or align_word not in str(p.alignment):
                    problems.append(f"slide {idx}: song line is not {align_word.lower()} aligned")
                for r in p.runs:
                    if r.font.size and abs(r.font.size.pt - song_size) > 0.01:
                        problems.append(
                            f"slide {idx}: song text is {r.font.size.pt:g}pt, must be constant {song_size}pt")
                    if not r.font.bold:
                        problems.append(f"slide {idx}: song text is not bold")
                    if str(r.font.color.rgb) != theme.primary.lstrip("#").upper():
                        problems.append(f"slide {idx}: song text colour is not primary")
            joined = " ".join(actual)
            if SONG_PUNCT.search(joined):
                problems.append(f"slide {idx}: song lyrics contain punctuation: {joined!r}")
            if not _box_close(tb, layout_song):
                problems.append(f"slide {idx}: song text box is not in the lower-third box")

        elif stype == "statement":
            stats["statements"] += 1
            label = str(spec.get("label") or spec.get("reference") or "")
            lines = _spec_lines(spec, theme)
            subline = str(spec.get("subline") or "")
            if theme.uppercase:
                label = label.upper()
                subline = subline.upper()
            exp_count = (2 if label else 1) + (1 if subline else 0)
            if len(texts) != exp_count:
                problems.append(
                    f"slide {idx}: statement needs {exp_count} text boxes, found {len(texts)}")
                continue
            li = 0
            if label:
                lb = texts[0]
                if _norm(lb.text_frame.text) != _norm(label):
                    problems.append(f"slide {idx}: label {lb.text_frame.text!r} != manifest {label!r}")
                for p in lb.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size and abs(r.font.size.pt - label_size) > 0.01:
                            problems.append(f"slide {idx}: label is {r.font.size.pt:g}pt, expected {label_size}pt")
                        if str(r.font.color.rgb) != theme.accent.lstrip("#").upper():
                            problems.append(f"slide {idx}: label is not the accent colour")
                    if p.alignment is None or align_word not in str(p.alignment):
                        problems.append(f"slide {idx}: label is not {align_word.lower()} aligned")
                if not _box_close(lb, layout_label):
                    problems.append(f"slide {idx}: label is not in the label box")
                li = 1
            bb = texts[li]
            bps = [p for p in bb.text_frame.paragraphs if p.text.strip()]
            actual = [_norm(p.text) for p in bps]
            if actual != [_norm(x) for x in lines]:
                problems.append(f"slide {idx}: body text does not match manifest")
            if len(actual) > theme.max_lines:
                problems.append(f"slide {idx}: statement has {len(actual)} lines (max {theme.max_lines})")
            sizes = _run_sizes(bb)
            if sizes:
                if min(sizes) < min_statement:
                    problems.append(
                        f"slide {idx}: statement text drops to {min(sizes):g}pt, "
                        f"theme minimum is {min_statement}pt")
                if len(set(round(s, 2) for s in sizes)) > 1:
                    problems.append(f"slide {idx}: statement mixes font sizes {sorted(set(sizes))}")
                if max(sizes) > int(theme.data.get("sizes", {}).get("statement_max", 140)):
                    problems.append(f"slide {idx}: statement exceeds maximum size")
                pinned = spec.get("size")
                if pinned and any(abs(s - float(pinned)) > 0.01 for s in sizes):
                    problems.append(
                        f"slide {idx}: statement is {min(sizes):g}pt, pinned to {pinned}pt")
            for p in bps:
                if p.alignment is None or align_word not in str(p.alignment):
                    problems.append(f"slide {idx}: statement is not {align_word.lower()} aligned")
            body_box = layout_statement_sub if subline else layout_statement
            if not _box_close(bb, body_box):
                problems.append(f"slide {idx}: statement body is not in the statement box")
            if subline:
                sb = texts[li + 1]
                if _norm(sb.text_frame.text) != _norm(subline):
                    problems.append(f"slide {idx}: subline {sb.text_frame.text!r} != manifest {subline!r}")
                for p in sb.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size and abs(r.font.size.pt - subline_size) > 0.01:
                            problems.append(
                                f"slide {idx}: subline is {r.font.size.pt:g}pt, expected {subline_size}pt")
                        if str(r.font.color.rgb) != theme.secondary.lstrip("#").upper():
                            problems.append(f"slide {idx}: subline is not the secondary colour")
                    if p.alignment is None or align_word not in str(p.alignment):
                        problems.append(f"slide {idx}: subline is not {align_word.lower()} aligned")
                if not _box_close(sb, layout_subline):
                    problems.append(f"slide {idx}: subline is not in the subline box")

        elif stype == "blank":
            if texts:
                problems.append(f"slide {idx}: blank/media slide should have no text")

    if slides_spec is None and stats["body_smallest"] < theme.min_size:
        problems.append(
            f"scripture body drops to {stats['body_smallest']}pt, theme minimum is {theme.min_size}pt")
    return problems, stats


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("manifest")
    args = ap.parse_args()

    base = os.path.dirname(os.path.abspath(args.manifest))
    with open(args.manifest, encoding="utf-8") as f:
        spec = yaml.safe_load(f)

    theme = resolve_theme(spec.get("theme") or "sanctuary.json", base)
    out = spec.get("output") or "deck.pptx"
    out = out if os.path.isabs(out) else os.path.normpath(os.path.join(base, out))
    prs = Presentation(out)

    preview_dir = os.path.join(os.path.dirname(out), "preview")
    render(prs, preview_dir)
    files = sorted(f for f in os.listdir(preview_dir) if f.startswith("slide-"))
    make_contact_pages(files, preview_dir)

    slides_eff = apply_slide_defaults(spec)
    problems, stats = audit(prs, theme, slides_eff)
    problems.extend(section_problems(prs, slides_eff))
    expected_n = len(spec.get("slides") or [])
    if expected_n and len(prs.slides) != expected_n:
        problems.append(
            f"built deck has {len(prs.slides)} slides, manifest lists {expected_n}; rebuild before verifying")
    print(f"{len(prs.slides)} slides · {theme.name} · smallest text {stats['smallest']}pt")
    print(f"previews: {preview_dir}")
    if problems:
        print("\nISSUES")
        for p in problems:
            print("  -", p)
        sys.exit(1)
    print("all checks passed")


if __name__ == "__main__":
    main()
