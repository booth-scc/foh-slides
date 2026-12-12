#!/usr/bin/env python3
"""
Build a Front of House slide deck from a YAML manifest.

    python scripts/build.py examples/donkey-and-sheep/deck.yaml

The manifest names a theme and a list of slides. Every slide gets:
  - an explicit dark background fill (so ProPresenter / Keynote / PowerPoint
    never fall back to the master's white),
  - the generated background artwork,
  - type sized to fit, never below the theme's minimum,
  - speaker notes.

See ../SKILL.md for the process and ../STANDARD.md for the design rules.
"""

import argparse
import hashlib
import json
import os
import sys

import numpy as np
import yaml
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

SLIDE_W, SLIDE_H = 13.333, 7.5
SCRIPTURE_LINE_MULT = 1.30      # used by the fitter (PowerPoint renders ~1.24)
SCRIPTURE_LINE_SPACING = 1.08   # stored in the pptx


# --------------------------------------------------------------------- theme
class Theme:
    def __init__(self, data, path=""):
        self.data = data
        self.path = path

    @property
    def name(self):
        return self.data.get("name", "Untitled")

    @property
    def bg_top(self):
        return self.data["background"]["top"]

    @property
    def bg_bottom(self):
        return self.data["background"]["bottom"]

    @property
    def glow(self):
        return self.data["background"].get("glow", "#78522C")

    @property
    def glow_strength(self):
        return float(self.data["background"].get("glow_strength", 0.30))

    @property
    def primary(self):
        return self.data["ink"]["primary"]

    @property
    def secondary(self):
        return self.data["ink"]["secondary"]

    @property
    def muted(self):
        return self.data["ink"]["muted"]

    @property
    def accent(self):
        return self.data["ink"]["accent"]

    @property
    def rule(self):
        return self.data["ink"]["rule"]

    @property
    def serif(self):
        f = self.data["fonts"]
        return f.get("body") or f["serif"]

    @property
    def sans(self):
        f = self.data["fonts"]
        return f.get("label") or f.get("sans") or self.serif

    @property
    def margin(self):
        return float(self.data["layout"].get("margin", 1.05))

    @property
    def scripture_sizes(self):
        return self.data["sizes"].get(
            "scripture", [46, 44, 42, 40, 38])

    @property
    def min_size(self):
        return min(self.scripture_sizes)

    @property
    def body_bold(self):
        return self.data.get("type", {}).get("body_weight", "bold") == "bold"

    @property
    def scripture_line(self):
        return float(self.data.get("type", {}).get("scripture_line", 1.12))

    @property
    def max_lines(self):
        return int(self.data.get("type", {}).get("max_lines", 7))

    def size(self, key, default):
        return self.data["sizes"].get(key, default)

    def key(self):
        blob = json.dumps(self.data, sort_keys=True).encode()
        return hashlib.sha1(blob).hexdigest()[:10]


def load_theme(path):
    with open(path) as f:
        return Theme(json.load(f), path)


# --------------------------------------------------------------------- fonts
FONT_FILES = {
    ("Georgia", False, False): ["Georgia.ttf"],
    ("Georgia", True, False): ["Georgia Bold.ttf"],
    ("Georgia", False, True): ["Georgia Italic.ttf"],
    ("Georgia", True, True): ["Georgia Bold Italic.ttf"],
    ("Arial", False, False): ["Arial.ttf"],
    ("Arial", True, False): ["Arial Bold.ttf"],
    ("Arial", False, True): ["Arial Italic.ttf"],
    ("Arial", True, True): ["Arial Bold Italic.ttf"],
    ("Verdana", False, False): ["Verdana.ttf"],
    ("Verdana", True, False): ["Verdana Bold.ttf"],
    ("Verdana", False, True): ["Verdana Italic.ttf"],
    ("Verdana", True, True): ["Verdana Bold Italic.ttf"],
}
FALLBACKS = {
    "Georgia": ["DejaVuSerif.ttf", "LiberationSerif-Regular.ttf", "Times New Roman.ttf"],
    "Arial": ["DejaVuSans.ttf", "LiberationSans-Regular.ttf"],
    "Verdana": ["DejaVuSans.ttf", "LiberationSans-Regular.ttf"],
}
FONT_DIRS = [
    "/System/Library/Fonts/Supplemental",
    "/System/Library/Fonts",
    "/Library/Fonts",
    os.path.expanduser("~/Library/Fonts"),
    "C:/Windows/Fonts",
    "/usr/share/fonts/truetype",
    "/usr/share/fonts",
    "/usr/local/share/fonts",
]

_cache = {}


def resolve_font(family, bold=False, italic=False):
    """Return a TTF path for measuring text. Raises with a useful message."""
    key = (family, bold, italic)
    if key in _cache:
        return _cache[key]
    names = FONT_FILES.get(key, [])
    for name in names:
        for d in FONT_DIRS:
            p = os.path.join(d, name)
            if os.path.exists(p):
                _cache[key] = p
                return p
    for name in FALLBACKS.get(family, []):
        for d in FONT_DIRS:
            p = os.path.join(d, name)
            if os.path.exists(p):
                _cache[key] = p
                return p
    raise SystemExit(
        f"Font not found: {family} {'Bold ' if bold else ''}{'Italic' if italic else ''}"
        f" (looked for {', '.join(names)}).\n"
        "Install Georgia/Arial, or change fonts in the theme JSON.")


# --------------------------------------------------------------------- helpers
def rgb(hexstr):
    return RGBColor.from_string(hexstr.replace("#", "").upper())


def set_slide_bg(slide, theme):
    """Explicit fill. This is what keeps ProPresenter from importing white."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(theme.bg_top)


def set_spc(run, hundredths):
    run.font._rPr.set("spc", str(int(hundredths)))


def textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    tf.auto_size = None
    return tb, tf


def para(tf, text, first=False, line_spacing=1.0, space_before=0,
         align=PP_ALIGN.LEFT):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.line_spacing = line_spacing
    r = p.add_run()
    r.text = text
    return p, r


def style(run, size, color, font, bold=False, italic=False, spc=None, caps=False):
    f = run.font
    f.name = font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = rgb(color)
    if caps:
        f._rPr.set("cap", "all")
    if spc is not None:
        set_spc(run, spc)


def hline(slide, x, y, w, color, weight=0.75):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Pt(weight))
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(color)
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def wrap_lines(text, font, width_pt):
    words = text.split()
    lines, cur = [], ""
    for w in words:
        trial = (cur + " " + w).strip()
        if font.getlength(trial) <= width_pt or not cur:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def fit_size(theme, text, width_in, height_in, sizes, bold=False, italic=False,
             max_lines=9):
    """Largest size from `sizes` whose wrapped text fits the box."""
    path = resolve_font(theme.serif, bold, italic)
    width_pt, height_pt = width_in * 72 * 0.985, height_in * 72
    for size in sizes:
        font = ImageFont.truetype(path, int(size))
        lines = wrap_lines(text, font, width_pt)
        if len(lines) * size * SCRIPTURE_LINE_MULT <= height_pt and len(lines) <= max_lines:
            return size, len(lines)
    size = sizes[-1]
    font = ImageFont.truetype(path, int(size))
    return size, len(wrap_lines(text, font, width_pt))


# --------------------------------------------------------------------- background
def make_backgrounds(theme, outdir):
    """Generate the gradient + left scrim once per theme."""
    os.makedirs(outdir, exist_ok=True)
    bg_path = os.path.join(outdir, f"bg-{theme.key()}.png")
    scrim_path = os.path.join(outdir, f"scrim-{theme.key()}.png")
    if os.path.exists(bg_path) and os.path.exists(scrim_path):
        return bg_path, scrim_path

    W, H = 2560, 1440
    yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
    nx, ny = xx / (W - 1), yy / (H - 1)

    def hexrgb(h):
        h = h.lstrip("#")
        return np.array([int(h[i:i + 2], 16) for i in (0, 2, 4)], np.float32)

    top, bot = hexrgb(theme.bg_top), hexrgb(theme.bg_bottom)
    base = top * (1 - (ny ** 1.2)[..., None]) + bot * (ny ** 1.2)[..., None]

    gx, gy = 0.5, 1.12
    r = np.sqrt((nx - gx) ** 2 + ((ny - gy) * 1.55) ** 2)
    glow = np.clip(1 - r / 0.85, 0, 1) ** 2.2
    warm = hexrgb(theme.glow)
    img = base + (warm - base) * (glow * theme.glow_strength)[..., None]

    vr = np.sqrt(((nx - 0.5) * 2) ** 2 + ((ny - 0.5) * 2) ** 2) / 1.42
    img = img * (1 - (np.clip(vr, 0, 1) ** 2.4)[..., None] * 0.55)

    rng = np.random.default_rng(11)
    img = np.clip(img + rng.normal(0, 0.9, (H, W, 1)), 0, 255).astype(np.uint8)
    Image.fromarray(img).save(bg_path)

    a = np.clip(1 - ((nx - 0.40) / 0.28), 0, 1) ** 1.6 * 250
    a = np.where(nx < 0.40, 250.0, a)
    scrim = np.zeros((H, W, 4), np.uint8)
    scrim[..., 0], scrim[..., 1], scrim[..., 2] = 7, 7, 8
    scrim[..., 3] = a.astype(np.uint8)
    Image.fromarray(scrim, "RGBA").save(scrim_path)
    return bg_path, scrim_path


# --------------------------------------------------------------------- patterns
class Deck:
    def __init__(self, theme, workdir):
        self.theme = theme
        self.workdir = workdir
        self.prs = Presentation()
        self.prs.slide_width = Inches(SLIDE_W)
        self.prs.slide_height = Inches(SLIDE_H)
        mfill = self.prs.slide_masters[0].background.fill
        mfill.solid()
        mfill.fore_color.rgb = rgb(theme.bg_top)
        self.bg_path, self.scrim_path = make_backgrounds(
            theme, os.path.join(workdir, ".foh-cache"))
        self.margin = theme.margin
        self.width = SLIDE_W - 2 * self.margin

    # -- primitives ------------------------------------------------------
    def _new(self):
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        set_slide_bg(slide, self.theme)
        return slide

    def _bg(self, slide):
        pic = slide.shapes.add_picture(
            self.bg_path, 0, 0, width=Inches(SLIDE_W), height=Inches(SLIDE_H))
        pic._element.nvPicPr.cNvPr.set("descr", "Decorative dark background")

    def _kicker(self, slide, text, y=0.42, size=None, x=None, w=None):
        x = self.margin if x is None else x
        w = self.width if w is None else w
        tb, tf = textbox(slide, x, y, w, 0.50)
        _, r = para(tf, text, first=True)
        style(r, size or self.theme.size("label", 28), self.theme.accent,
              self.theme.sans, bold=True, spc=200, caps=True)
        return tb

    def _image(self, slide, path, alt):
        pic = slide.shapes.add_picture(
            path, 0, 0, width=Inches(SLIDE_W), height=Inches(SLIDE_H))
        pic._element.nvPicPr.cNvPr.set("descr", alt or "Photograph")
        return pic

    def _notes(self, slide, text):
        if text:
            slide.notes_slide.notes_text_frame.text = text.strip()

    # -- patterns --------------------------------------------------------
    def opener(self, spec):
        slide = self._new()
        self._image(slide, spec["image"], spec.get("alt"))
        self._notes(slide, spec.get("notes"))
        return slide

    def title(self, spec):
        slide = self._new()
        self._bg(slide)
        self._kicker(slide, spec.get("kicker", ""), y=1.70)
        hline(slide, self.margin, 2.22, 1.25, self.theme.accent, 1.0)
        tb, tf = textbox(slide, self.margin - 0.03, 2.44, 11.0, 2.40)
        for i, line in enumerate(spec["title"]):
            _, r = para(tf, line, first=(i == 0), line_spacing=0.98)
            style(r, self.theme.size("title", 68), self.theme.primary,
                  self.theme.serif, bold=True, spc=90)
        tb2, tf2 = textbox(slide, self.margin, 5.04, 10.2, 0.6)
        _, r2 = para(tf2, spec.get("subtitle", ""), first=True)
        style(r2, 28, self.theme.secondary, self.theme.serif)
        if spec.get("credit"):
            tb3, tf3 = textbox(slide, self.margin, 6.38, 10.0, 0.4)
            _, r3 = para(tf3, spec["credit"], first=True)
            style(r3, 14, self.theme.muted, self.theme.sans, spc=200, caps=True)
        self._notes(slide, spec.get("notes"))
        return slide

    def section(self, spec):
        slide = self._new()
        self._bg(slide)
        self._kicker(slide, spec.get("kicker", ""), y=2.02)
        hline(slide, self.margin, 2.58, 1.25, self.theme.accent, 1.0)
        tb, tf = textbox(slide, self.margin, 2.84, 11.0, 2.0)
        for i, line in enumerate(spec["title"]):
            _, r = para(tf, line, first=(i == 0), line_spacing=1.02)
            style(r, self.theme.size("section", 54), self.theme.primary,
                  self.theme.serif, bold=True)
        tb2, tf2 = textbox(slide, self.margin, 5.12, 10.6, 1.5)
        sub = spec.get("subtitle", "")
        for i, line in enumerate(sub if isinstance(sub, list) else [sub]):
            _, r2 = para(tf2, line, first=(i == 0), line_spacing=1.18)
            style(r2, self.theme.size("subtitle", 30), self.theme.secondary, self.theme.serif)
        self._notes(slide, spec.get("notes"))
        return slide

    def subject(self, spec):
        slide = self._new()
        self._bg(slide)
        self._kicker(slide, spec.get("kicker", ""), y=2.16)
        hline(slide, self.margin, 2.72, 1.25, self.theme.accent, 1.0)
        tb, tf = textbox(slide, self.margin, 2.96, 11.0, 1.5)
        _, r = para(tf, spec["title"], first=True)
        style(r, self.theme.size("subject", 78), self.theme.primary,
              self.theme.serif, bold=True)
        tb2, tf2 = textbox(slide, self.margin, 4.84, 10.6, 1.0)
        _, r2 = para(tf2, spec.get("subtitle", ""), first=True, line_spacing=1.18)
        style(r2, self.theme.size("subtitle", 30), self.theme.secondary, self.theme.serif)
        self._notes(slide, spec.get("notes"))
        return slide

    def scripture(self, spec):
        slide = self._new()
        self._bg(slide)
        text = spec["text"]
        box_y, box_h = 1.08, 5.36
        sizes = spec.get("size") and [spec["size"]] or self.theme.scripture_sizes
        size, _ = fit_size(self.theme, text, self.width, box_h, sizes,
                           bold=self.theme.body_bold,
                           max_lines=self.theme.max_lines)

        self._kicker(slide, spec["reference"], y=0.42)
        hline(slide, self.margin, 0.98, self.width, self.theme.rule, 0.75)

        tb, tf = textbox(slide, self.margin, box_y, self.width, box_h,
                         anchor=MSO_ANCHOR.MIDDLE)
        _, r = para(tf, text, first=True, line_spacing=self.theme.scripture_line)
        style(r, size, self.theme.primary, self.theme.serif,
              bold=self.theme.body_bold)
        self._notes(slide, spec.get("notes"))
        return slide

    def image(self, spec):
        slide = self._new()
        self._image(slide, spec["image"], spec.get("alt"))
        self._notes(slide, spec.get("notes"))
        return slide

    def closing(self, spec):
        slide = self._new()
        self._image(slide, spec["image"], spec.get("alt"))
        if spec.get("scrim", True):
            scrim = slide.shapes.add_picture(
                self.scrim_path, 0, 0, width=Inches(SLIDE_W), height=Inches(SLIDE_H))
            scrim._element.nvPicPr.cNvPr.set("descr", "Decorative gradient")

        self._kicker(slide, spec.get("kicker", "Take Home"), y=1.02)
        hline(slide, self.margin, 1.54, 1.25, self.theme.accent, 1.0)
        tb, tf = textbox(slide, self.margin, 1.78, 11.2, 1.9)
        for i, line in enumerate(spec["title"]):
            _, r = para(tf, line, first=(i == 0), line_spacing=1.0)
            style(r, self.theme.size("closing", 50), self.theme.primary,
                  self.theme.serif, bold=True)

        y = 4.18
        for label, line in spec.get("points", []):
            t0, f0 = textbox(slide, self.margin, y, 6.0, 0.32)
            _, r0 = para(f0, label, first=True)
            style(r0, 16, self.theme.accent, self.theme.sans, bold=True,
                  spc=160, caps=True)
            t1, f1 = textbox(slide, self.margin, y + 0.36, 11.2, 0.7)
            _, r1 = para(f1, line, first=True)
            style(r1, 38, self.theme.primary, self.theme.serif, bold=True)
            y += 1.34
        self._notes(slide, spec.get("notes"))
        return slide

    def blank(self, spec):
        slide = self._new()
        self._bg(slide)
        self._notes(slide, spec.get("notes"))
        return slide

    def build(self, spec):
        for s in spec["slides"]:
            kind = s.get("type")
            fn = getattr(self, kind, None)
            if not fn or kind.startswith("_"):
                raise SystemExit(f"Unknown slide type: {kind!r}")
            fn(s)


# --------------------------------------------------------------------- manifest
def resolve(base, path):
    if not path:
        return path
    return path if os.path.isabs(path) else os.path.normpath(os.path.join(base, path))


def build(manifest_path):
    base = os.path.dirname(os.path.abspath(manifest_path))
    with open(manifest_path) as f:
        spec = yaml.safe_load(f)

    theme_rel = spec.get("theme", "sanctuary")
    theme_path = theme_rel if os.path.isabs(theme_rel) else os.path.join(base, theme_rel)
    if not os.path.exists(theme_path):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        theme_path = os.path.join(root, "themes", theme_rel.split("/")[-1])
        if not theme_path.endswith(".json"):
            theme_path += ".json"
    theme = load_theme(theme_path)

    for s in spec["slides"]:
        for key in ("image", "scrim"):
            if s.get(key):
                s[key] = resolve(base, s[key])

    deck = Deck(theme, base)
    deck.build(spec)

    out = resolve(base, spec.get("output") or "deck.pptx")
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)

    props = deck.prs.core_properties
    props.title = spec.get("title", "")
    props.author = (spec.get("meta") or {}).get("author", "")
    props.subject = (spec.get("meta") or {}).get("subject", "")
    props.comments = "Front of House deck built with the foh-slides skill."

    deck.prs.save(out)
    print(f"built {out}  ({len(deck.prs.slides)} slides, theme \"{theme.name}\")")
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("manifest")
    args = ap.parse_args()
    build(args.manifest)
