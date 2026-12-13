# Front of House Slide Standard

A repeatable system for Sunday projection. Conservative, dark, and built to be read from the back row.

The machine-readable half of this standard is `themes/sanctuary.json`. If the two disagree, the theme file wins and this document needs an edit.

---

## 1. What goes on the screen

**On screen:** scripture (full text and reference), section breaks, the closing, and one or two full-bleed images.

**In the speaker notes:** commentary, teaching points, applications, "not on screen" asides, and anything you would not want the room reading while you talk.

Working decks usually mark their own screen content with a warm accent colour. That mark is the rule: accent text becomes slides, everything else becomes notes. Nothing is deleted — it moves to the Notes pane, where the preacher still has it in Presenter View.

---

## 2. The look

Near-black, warm cream, one gold accent, one photograph. A quiet printed page, not a light show.

### Colour

| Role | Hex | Notes |
|---|---|---|
| Background | `#0B0B0C` → `#14100A` | Near-black with a soft warm pool at the bottom |
| Scripture / body | `#F6F0E2` | Warm cream, never pure white. **17:1** |
| Secondary text | `#C6BAA6` | Subtitles. **10.3:1** |
| Gold accent | `#E3B45C` | References, labels, rules. **10.3:1** |
| Hairline | `#3A3128` | Dividers only, never text |
| Small print | `#94897A` | Credits only. **5.7:1** |

Every text colour clears WCAG AA (4.5:1) with room to spare. Gold and cream are deliberately desaturated so a projector cannot make them glow.

### Type

| Use | Font | Size |
|---|---|---|
| Scripture | Verdana **Bold** | 38–42 pt |
| Reference (top of scripture slides) | Verdana Bold, uppercase, +1.6 pt tracking | **28 pt** |
| Message title | Verdana Bold | 62 pt |
| Section / subject name | Verdana Bold, **gold**, above the rule | 40 pt (scripture size) |
| Statement | Verdana Bold | 54 pt |
| Closing title | Verdana Bold | 54 pt |
| Closing lines | Verdana Bold | 44 pt (never smaller than scripture) |

**Sans, one family.** Verdana was drawn for screen reading: large x-height, open apertures, generous spacing. It holds together on a phone stream and at the back of the room, which a high-contrast serif does not. It ships with macOS and Windows, so the file travels.

**No italics anywhere.** Italic is the first thing to disappear at distance; it was the most common complaint on the first version of this deck.

### Layout

- 16:9, 13.333 × 7.5 in.
- Side margins **1.15 in**; text never crosses them.
- Reference sits top-left at 0.42 in, with a hairline at 0.98 in. The eye enters at the reference and falls into the verse.
- Scripture body starts at 1.08 in and runs to 6.44 in.
- Left-aligned, never justified.
- **Seven lines maximum.** If it will not fit at 40 pt, split the passage at a sentence boundary rather than shrinking the type.
- One idea per slide. White space is doing work.

---

## 3. Slide patterns

1. **Opener** — full-bleed artwork, no text.
2. **Title** — date kicker, gold rule, two-line title, subtitle, speaker.
3. **Section** — same anatomy as a scripture slide: the section name in gold *above* the rule, at scripture size, then the statement at 54 pt below it. The sentence people should remember is the largest thing on the slide; the name is a label, so it wears the reference colour. No kicker, no ordinal.
4. **Subject** — same structure: `The Donkey` at 40 pt, `Carrying what we cannot bear alone.` at 54 pt.
5. **Scripture** — reference + hairline, verse centred in the body area.
6. **Image** — full-bleed photograph, no text.
7. **Closing** — dimmed artwork full-bleed, full-width type: 54 pt title plus two 44 pt imperatives. No captions or labels here — anything on this slide must be at least as large as scripture. The take-home gets the largest type in the deck, and the artwork is dark enough that the text can run across it (worst-case contrast 8:1).
8. **Image only** — the same artwork at full brightness with no type, for prayer or response. Always include one after the closing so the pastor can end on the picture.

Add a slide by duplicating the closest pattern. Do not invent a new one mid-series.

When a photograph needs help carrying meaning (carved lettering, a dark subject), lift *only* the subject: a feathered mask on the object, not a global contrast curve, and never a rectangle. A straight mask edge reads as a panel seam on a projected image.

---

## 4. Accessibility checklist

- [ ] Body text is 38 pt or larger and bold.
- [ ] No more than 7 lines per slide.
- [ ] Sans only; no italics; no all-caps paragraphs.
- [ ] Text sits on near-black, never on busy artwork without a scrim.
- [ ] Contrast is at least 4.5:1 (all colours above pass; `verify.py` checks every run).
- [ ] Every slide has an explicit background fill, not just a full-bleed picture.
- [ ] No progress markers (`1 / 2`) on screen.
- [ ] Curly quotes and true en dashes (`–`) in references.
- [ ] Images have alt text.

---

## 5. ProPresenter and other importers

A slide whose background is only a full-bleed picture has **no** background fill in the file — the master's white shows through the moment an importer looks at the slide rather than the pixels. Every slide therefore carries an explicit `<p:bg>` solid fill, and so does the master.

If a deck still imports white, the importer is reading the theme rather than the slide; set the background on the theme's `bg1` as well.

Notes live in the speaker-notes pane, but ProPresenter drops them on import — they only exist when the deck is opened in PowerPoint. If ProPresenter is the presentation tool, plan a separate notes document for the pastor.

---

## 6. Files

| File | Purpose |
|---|---|
| `scripts/inspect_source.py` | Classify a notes PDF into screen text and notes text |
| `scripts/build.py` | Manifest → `.pptx` |
| `scripts/verify.py` | Preview render + accessibility/layout audit |
| `themes/sanctuary.json` | Palette, type scale, limits |
| `examples/donkey-and-sheep/` | Complete worked example |
