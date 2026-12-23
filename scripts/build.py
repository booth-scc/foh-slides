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
import uuid

import numpy as np
import yaml
from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"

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
    def mode(self):
        """'baked' (generated dark background) or 'transparent' (ProPresenter motion bg)."""
        return self.data.get("mode", "baked")

    @property
    def transparent(self):
        return self.mode == "transparent"

    @property
    def bg_top(self):
        bg = self.data.get("background") or {}
        return bg.get("top") or self.data.get("contrast_bg") or "#0B0B0C"

    @property
    def bg_bottom(self):
        bg = self.data.get("background") or {}
        return bg.get("bottom") or self.bg_top

    @property
    def glow(self):
        return (self.data.get("background") or {}).get("glow", "#78522C")

    @property
    def glow_strength(self):
        return float((self.data.get("background") or {}).get("glow_strength", 0.30))

    @property
    def contrast_bg(self):
        """Reference background colour for contrast audits of transparent decks."""
        return self.data.get("contrast_bg") or self.bg_top

    @property
    def primary(self):
        return self.data["ink"]["primary"]

    @property
    def title(self):
        """Optional title-slide colour; falls back to the primary ink."""
        return self.data["ink"].get("title") or self.primary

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
        sizes = self.data["sizes"]
        if "scripture" in sizes:
            return sizes["scripture"]
        lo = int(sizes.get("statement_min", 44))
        hi = int(sizes.get("statement_max", lo))
        return list(range(hi, lo - 1, -1))

    @property
    def min_size(self):
        sizes = self.data["sizes"]
        if "scripture" in sizes:
            return min(sizes["scripture"])
        return int(sizes.get("statement_min", 44))

    @property
    def body_bold(self):
        return self.data.get("type", {}).get("body_weight", "bold") == "bold"

    @property
    def scripture_line(self):
        return float(self.data.get("type", {}).get("scripture_line", 1.12))

    @property
    def max_lines(self):
        return int(self.data.get("type", {}).get("max_lines", 7))

    @property
    def uppercase(self):
        return bool(self.data.get("type", {}).get("uppercase", False))

    @property
    def align(self):
        return self.data.get("align") or self.data.get("type", {}).get("align", "left")

    @property
    def song_size(self):
        return int(self.data["sizes"].get("song", 48))

    @property
    def song_max_lines(self):
        return int(self.data.get("type", {}).get("song_max_lines", 2))

    def box(self, key, default):
        box = (self.data.get("layout") or {}).get(key)
        if isinstance(box, dict):
            return (float(box["x"]), float(box["y"]), float(box["w"]), float(box["h"]))
        return default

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
    ("CMG Sans", False, False): ["CMGSans-Regular.ttf"],
    ("CMG Sans", True, False): ["CMGSans-Bold.ttf"],
    ("CMG Sans", False, True): ["CMGSans-Italic.ttf"],
    ("CMG Sans", True, True): ["CMGSans-BoldItalic.ttf"],
}
FALLBACKS = {
    "Georgia": ["DejaVuSerif.ttf", "LiberationSerif-Regular.ttf", "Times New Roman.ttf"],
    "Arial": ["DejaVuSans.ttf", "LiberationSans-Regular.ttf"],
    "Verdana": ["DejaVuSans.ttf", "LiberationSans-Regular.ttf"],
    "CMG Sans": ["Verdana Bold.ttf", "verdanab.ttf", "DejaVuSans-Bold.ttf", "LiberationSans-Bold.ttf"],
}
FONT_DIRS = [
    "/System/Library/Fonts/Supplemental",
    "/System/Library/Fonts",
    "/Library/Fonts",
    os.path.expanduser("~/Library/Fonts"),
    os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Windows\Fonts"),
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


def set_master_bg(prs, theme):
    fill = prs.slide_masters[0].background.fill
    if theme.transparent:
        fill.background()
    else:
        fill.solid()
        fill.fore_color.rgb = rgb(theme.bg_top)


def set_slide_bg(slide, theme):
    """Explicit background declaration on every slide.

    Baked themes get a solid fill so importers never show the master's white.
    Transparent themes get an explicit <a:noFill/>; the motion background is a
    ProPresenter action, not part of the .pptx.
    """
    fill = slide.background.fill
    if theme.transparent:
        fill.background()
    else:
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


def vline(slide, x, y, w, h, color):
    """Vertical accent bar (width and height in inches)."""
    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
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


# --------------------------------------------------------------------- sections / groups
def grouped_ranges(slides_spec):
    """Return [(group_name, start_idx, end_idx)] from slide `group` labels.

    Group labels (e.g. Verse 1, Chorus) become PowerPoint sections in the
    .pptx and are the labels the operator assigns to ProPresenter groups.
    They must cover every slide in a grouped deck, be contiguous and unique:
    each distinct verse/chorus/bridge is authored once, and repeated uses are
    reused in the ProPresenter arrangement rather than duplicated in the deck.
    """
    slides_spec = slides_spec or []
    any_group = any(s.get("group") for s in slides_spec)
    if not any_group:
        return []
    missing = [i + 1 for i, s in enumerate(slides_spec) if not s.get("group")]
    if missing:
        raise ValueError(f"slide(s) {missing} are missing a `group` label")
    groups = []
    seen = set()
    for i, s in enumerate(slides_spec):
        g = str(s["group"])
        if groups and groups[-1][0] == g:
            groups[-1][2] = i
        else:
            if g in seen:
                raise ValueError(
                    f"group {g!r} is split or repeated; author each unique "
                    "verse/chorus/bridge once as one contiguous group and reuse it "
                    "in the ProPresenter arrangement instead of duplicating slides")
            seen.add(g)
            groups.append([g, i, i])
    return [tuple(g) for g in groups]


def add_powerpoint_sections(prs, groups, deck_title=""):
    """Write PowerPoint sections (p14:sectionLst) for grouped slides."""
    if not groups:
        return
    sld_ids = [sldId.get("id") for sldId in prs.slides._sldIdLst]
    pres = prs.part._element
    ext_lst = pres.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(pres, qn("p:extLst"))
    for old in list(ext_lst):
        if old.get("uri") == SECTION_EXT_URI:
            ext_lst.remove(old)
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", SECTION_EXT_URI)
    section_lst = etree.SubElement(
        ext, f"{{{P14_NS}}}sectionLst", nsmap={"p14": P14_NS})
    for name, start, end in groups:
        sec = etree.SubElement(section_lst, f"{{{P14_NS}}}section")
        sec.set("name", name)
        guid = uuid.uuid5(uuid.NAMESPACE_URL, f"foh-slides:{deck_title}:{name}")
        sec.set("id", "{" + str(guid).upper() + "}")
        id_lst = etree.SubElement(sec, f"{{{P14_NS}}}sldIdLst")
        for idx in range(start, end + 1):
            sid = etree.SubElement(id_lst, f"{{{P14_NS}}}sldId")
            sid.set("id", str(sld_ids[idx]))


def read_powerpoint_sections(prs):
    """Return [(section_name, [slide_index_1based, ...])] from a .pptx."""
    sld_ids = [sldId.get("id") for sldId in prs.slides._sldIdLst]
    pres = prs.part._element
    ext_lst = pres.find(qn("p:extLst"))
    if ext_lst is None:
        return []
    out = []
    for ext in ext_lst.findall(qn("p:ext")):
        if ext.get("uri") != SECTION_EXT_URI:
            continue
        for sec in ext.findall(f"{{{P14_NS}}}sectionLst/{{{P14_NS}}}section"):
            ids = [el.get("id") for el in sec.findall(f"{{{P14_NS}}}sldIdLst/{{{P14_NS}}}sldId")]
            idxs = [sld_ids.index(sid) + 1 for sid in ids if sid in sld_ids]
            out.append((sec.get("name", ""), idxs))
    return out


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
        set_master_bg(self.prs, theme)
        if theme.transparent:
            self.bg_path = self.scrim_path = None
        else:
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
        if self.theme.transparent:
            return
        pic = slide.shapes.add_picture(
            self.bg_path, 0, 0, width=Inches(SLIDE_W), height=Inches(SLIDE_H))
        pic._element.nvPicPr.cNvPr.set("descr", "Decorative dark background")

    def _align(self):
        return PP_ALIGN.CENTER if self.theme.align == "center" else PP_ALIGN.LEFT

    def _fit_case(self, text):
        return text.upper() if self.theme.uppercase else text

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
            style(r, self.theme.size("title", 68), self.theme.title,
                  self.theme.serif, bold=True, spc=90)
        tb2, tf2 = textbox(slide, self.margin, 5.04, 10.2, 0.6)
        _, r2 = para(tf2, spec.get("subtitle", ""), first=True)
        style(r2, 28, self.theme.secondary, self.theme.serif)
        self._notes(slide, spec.get("notes"))
        return slide

    def _statement(self, spec):
        """A name at scripture size, then the sentence people should remember."""
        slide = self._new()
        self._bg(slide)
        name = spec.get("name")
        if not name:
            t = spec.get("title")
            name = " & ".join(t) if isinstance(t, list) else (t or "")
        statement = spec.get("statement") or spec.get("subtitle", "")

        tb, tf = textbox(slide, self.margin, 1.98, 11.2, 0.75)
        _, r = para(tf, name, first=True)
        style(r, self.theme.size("name", 40), self.theme.accent,
              self.theme.serif, bold=True)
        hline(slide, self.margin, 2.96, 1.25, self.theme.accent, 1.0)

        sizes = [56, 54, 52, 50, 48, 46, 44]
        size, _ = fit_size(self.theme, statement, 11.2, 2.2, sizes,
                           bold=True, max_lines=2)
        tb2, tf2 = textbox(slide, self.margin, 3.22, 11.2, 2.3)
        _, r2 = para(tf2, statement, first=True, line_spacing=1.06)
        style(r2, size, self.theme.primary, self.theme.serif, bold=True)
        self._notes(slide, spec.get("notes"))
        return slide

    def section(self, spec):
        return self._statement(spec)

    def subject(self, spec):
        return self._statement(spec)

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
            style(r, self.theme.size("closing", 54), self.theme.primary,
                  self.theme.serif, bold=True)

        y = 4.16
        for line in spec.get("points", []):
            t1, f1 = textbox(slide, self.margin, y, 11.3, 0.95)
            _, r1 = para(f1, line, first=True)
            style(r1, self.theme.size("closing_line", 44), self.theme.primary,
                  self.theme.serif, bold=True)
            y += 1.24
        self._notes(slide, spec.get("notes"))
        return slide

    # -- service patterns ------------------------------------------------
    def _spec_lines(self, spec):
        if spec.get("lines"):
            return [self._fit_case(str(line)) for line in spec["lines"]]
        text = spec.get("text", "")
        raw = str(text).splitlines() or [str(text)]
        return [self._fit_case(line.strip()) for line in raw if line.strip()]

    def _fits_one_line(self, lines, size, width_in, bold):
        path = resolve_font(self.theme.serif, bold, False)
        font = ImageFont.truetype(path, int(size))
        limit = width_in * 72 * 0.985
        return all(font.getlength(line) <= limit for line in lines)

    def statement(self, spec):
        """Full-screen service text: gold label at top, centred statement below.

        Every paragraph in `lines` is one rendered line. The body takes the
        largest size from statement_max down to statement_min that keeps each
        line on one display line and the whole block inside its box.
        """
        slide = self._new()
        self._bg(slide)
        label = self._fit_case(spec.get("label") or spec.get("reference") or "")
        subline = self._fit_case(spec.get("subline") or "")
        lines = self._spec_lines(spec)
        if not lines:
            raise SystemExit("statement slide needs `lines` or `text`")

        lx, ly, lw, lh = self.theme.box("label", (0.80, 0.38, 11.73, 0.55))
        box_key = "statement_subline" if subline else "statement"
        sx, sy, sw, sh = self.theme.box(box_key, (0.80, 1.24, 11.73, 5.62))
        align = self._align()
        bold = self.theme.body_bold
        label_size = int(self.theme.size("label", 25))
        tracking = int(self.theme.data.get("type", {}).get("label_tracking", 120))

        if label:
            if not self._fits_one_line([label], label_size, lw, True):
                raise SystemExit(f"statement label does not fit: {label!r}")
            tlb, tlf = textbox(slide, lx, ly, lw, lh, anchor=MSO_ANCHOR.MIDDLE)
            _, rl = para(tlf, label, first=True, align=align)
            style(rl, label_size, self.theme.accent, self.theme.sans,
                  bold=True, spc=tracking)
            rule_spec = (self.theme.data.get("layout") or {}).get("label_rule")
            if isinstance(rule_spec, dict):
                hline(slide, float(rule_spec["x"]), float(rule_spec["y"]),
                      float(rule_spec["w"]), self.theme.accent,
                      float(rule_spec.get("weight", 1.0)))

        lo = int(self.theme.data["sizes"].get("statement_min", 44))
        hi = int(self.theme.data["sizes"].get("statement_max", 140))
        factor = float(self.theme.data.get("type", {}).get("statement_line", 1.08))
        chosen = None
        fixed = spec.get("size") or spec.get("statement_size")
        if fixed:
            fixed = int(fixed)
            ls = round(fixed * factor)
            if (fixed < lo or ls * len(lines) > sh * 72 + 0.5
                    or not self._fits_one_line(lines, fixed, sw, bold)):
                raise SystemExit(
                    f"statement does not fit at its pinned size ({fixed}pt): {lines!r}\n"
                    "Reduce the pinned size (theme minimum is "
                    f"{lo}pt) or split the slide.")
            chosen = fixed
        else:
            for size in range(hi, lo - 1, -1):
                ls = round(size * factor)
                total = ls * len(lines)
                if total <= sh * 72 + 0.5 and self._fits_one_line(lines, size, sw, bold):
                    chosen = size
                    break
            if chosen is None:
                widest = max(lines, key=lambda t: ImageFont.truetype(
                    resolve_font(self.theme.serif, bold, False), lo).getlength(t))
                raise SystemExit(
                    "statement does not fit at the theme minimum "
                    f"({lo}pt, {self.theme.max_lines} lines max): {widest!r}\n"
                    "Split it into another statement slide rather than shrinking the type.")
        ls = round(chosen * factor)
        bar = (self.theme.data.get("layout") or {}).get("bar")
        if isinstance(bar, dict):
            block_h = ls * len(lines) / 72.0
            pad = float(bar.get("pad", 0.06))
            vline(slide, float(bar["x"]),
                  sy + (sh - block_h) / 2.0 - pad,
                  float(bar.get("w", 0.045)), block_h + 2 * pad,
                  self.theme.accent)
        tb, tf = textbox(slide, sx, sy, sw, sh, anchor=MSO_ANCHOR.MIDDLE)
        for i, line in enumerate(lines):
            _, r = para(tf, line, first=(i == 0), line_spacing=Pt(ls), align=align)
            style(r, chosen, self.theme.primary, self.theme.serif, bold=bold)

        if subline:
            if spec.get("rule", True):
                rx, ry, rw, rh = self.theme.box("rule", (5.9165, 5.70, 1.50, 0.02))
                hline(slide, rx, ry, rw, self.theme.accent, 1.0)
            ux, uy, uw, uh = self.theme.box("subline", (0.80, 6.02, 11.73, 0.50))
            sub_size = int(self.theme.size("subline", 28))
            sub_track = int(self.theme.data.get("type", {}).get("subline_tracking", 220))
            if not self._fits_one_line([subline], sub_size, uw - 0.25, True):
                raise SystemExit(f"statement subline does not fit: {subline!r}")
            tlb, tlf = textbox(slide, ux, uy, uw, uh, anchor=MSO_ANCHOR.MIDDLE)
            _, rs = para(tlf, subline, first=True, align=align)
            style(rs, sub_size, self.theme.secondary, self.theme.sans,
                  bold=True, spc=sub_track)
        self._notes(slide, spec.get("notes"))
        return slide

    def song(self, spec):
        """Worship lyric slide: constant-size, lower-third, max two lines.

        Lines are authored exactly as they should appear (no on-screen labels,
        no punctuation, no auto-shrink). The builder fails loudly if a line
        would wrap; split the lyric in the manifest instead.
        """
        slide = self._new()
        self._bg(slide)
        lines = self._spec_lines(spec)
        if not lines:
            raise SystemExit("song slide needs `lines` or `text`")
        if len(lines) > self.theme.song_max_lines:
            raise SystemExit(
                f"song slide has {len(lines)} lines; max is {self.theme.song_max_lines}: {lines!r}")
        x, y, w, h = self.theme.box("song", (0.55, 4.78, 12.23, 2.36))
        size = self.theme.song_size
        if not self._fits_one_line(lines, size, w, self.theme.body_bold):
            too_wide = [line for line in lines
                        if ImageFont.truetype(
                            resolve_font(self.theme.serif, self.theme.body_bold, False),
                            size).getlength(line) > w * 72 * 0.985]
            raise SystemExit(
                f"song lyric wraps at {size}pt (split it in the manifest): {too_wide!r}")
        ls = round(size * float(self.theme.data.get("type", {}).get("song_line", 1.0625)))
        tb, tf = textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.MIDDLE)
        for i, line in enumerate(lines):
            _, r = para(tf, line, first=(i == 0), line_spacing=Pt(ls), align=self._align())
            style(r, size, self.theme.primary, self.theme.serif, bold=self.theme.body_bold)
        self._notes(slide, spec.get("notes"))
        return slide

    def blank(self, spec):
        slide = self._new()
        self._bg(slide)
        self._notes(slide, spec.get("notes"))
        return slide

    def build(self, spec):
        try:
            groups = grouped_ranges(spec["slides"])
        except ValueError as exc:
            raise SystemExit(f"{spec.get('title', 'deck')}: {exc}")
        for s in spec["slides"]:
            kind = s.get("type")
            fn = getattr(self, kind, None)
            if not fn or kind.startswith("_"):
                raise SystemExit(f"Unknown slide type: {kind!r}")
            fn(s)
        add_powerpoint_sections(self.prs, groups, spec.get("title", ""))


# --------------------------------------------------------------------- manifest
def resolve(base, path):
    if not path:
        return path
    return path if os.path.isabs(path) else os.path.normpath(os.path.join(base, path))


def resolve_theme(theme_rel, base):
    """Resolve a theme path: absolute, relative to the manifest, or skill themes/."""
    theme_rel = theme_rel or "sanctuary.json"
    theme_path = theme_rel if os.path.isabs(theme_rel) else os.path.join(base, theme_rel)
    if not os.path.exists(theme_path):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        name = theme_rel.split("/")[-1].split("\\")[-1]
        theme_path = os.path.join(root, "themes", name)
        if not theme_path.endswith(".json"):
            theme_path += ".json"
    if not os.path.exists(theme_path):
        raise SystemExit(f"Theme not found: {theme_rel!r}")
    return load_theme(theme_path)


def apply_slide_defaults(spec):
    """Return slides with deck-level defaults applied (e.g. statement_size).

    A deck can pin every statement slide to one size with `statement_size`;
    an individual slide's `size` overrides it.  Scripture decks use this so
    the whole reading stays at one size across slides.
    """
    default = spec.get("statement_size")
    out = []
    for s in spec.get("slides") or []:
        s = dict(s)
        if default and s.get("type") == "statement" and not s.get("size"):
            s["size"] = default
        out.append(s)
    return out


def build_spec(spec, base, default_theme=None, output_override=None):
    """Build one deck from an already-parsed manifest dict.

    Returns (output_path, theme, slide_count). Used by build.py and by the
    service builder, which passes `default_theme` from service.yaml.
    """
    theme_rel = spec.get("theme") or default_theme or "sanctuary"
    theme = resolve_theme(theme_rel, base)
    spec["slides"] = apply_slide_defaults(spec)

    for s in spec["slides"]:
        for key in ("image", "scrim"):
            if s.get(key):
                s[key] = resolve(base, s[key])

    deck = Deck(theme, base)
    deck.build(spec)

    out = output_override or resolve(base, spec.get("output") or "deck.pptx")
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)

    props = deck.prs.core_properties
    props.title = spec.get("title", "")
    props.author = (spec.get("meta") or {}).get("author", "")
    props.subject = (spec.get("meta") or {}).get("subject", "")
    props.comments = "Front of House deck built with the foh-slides skill."

    deck.prs.save(out)
    print(f"built {out}  ({len(deck.prs.slides)} slides, theme \"{theme.name}\")")
    return out, theme, len(deck.prs.slides)


def build(manifest_path):
    base = os.path.dirname(os.path.abspath(manifest_path))
    with open(manifest_path, encoding="utf-8") as f:
        spec = yaml.safe_load(f)
    out, _, _ = build_spec(spec, base)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("manifest")
    args = ap.parse_args()
    build(args.manifest)
