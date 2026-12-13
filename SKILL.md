---
name: foh-slides
description: Build Sunday Front-of-House slide decks from sermon notes. Use when the user shares a sermon PDF, outline, or notes and wants slides, a PowerPoint, ProPresenter-ready projection, or says "build the FOH deck", "make the screen slides", or "slides for Sunday".
---

# FOH Slides

Turn a sermon notes file into the deck that actually goes on the screens: scripture and titles, dark and conservative, readable from the back row. Output is a `.pptx` that imports into ProPresenter without a white background behind every slide.

## The rule

Working decks usually carry both layers: what the room should read, and what only the preacher should. Find the author's own mark — usually a warm accent colour — and split on it.

- **On screen:** opener and title slides, section breaks, the closing, and every accent-coloured span (scripture text and references).
- **In the speaker notes:** commentary, applications, bullet outlines, "not on screen" asides. All of it, verbatim enough to preach from.

Never move notes text onto a slide because the slide looks empty. An empty slide is doing its job.

## Process

### 1. Inventory the source

```bash
python scripts/inspect_source.py "sermon.pdf" --images art/
```

PyMuPDF reads each span's real colour, so `[SCREEN]` / `[NOTES]` is the author's own marking, not a guess. Artwork-only pages and title pages are screen content even with no accent text.

**Done when:** every page is classified, and you can name the artwork pages.

### 2. Choose the theme

Default is `themes/sanctuary.json` (near-black, cream, gold). Colours change; the geometry does not. To retheme, copy the JSON, change the hex values, and point the manifest at it. Then confirm every text colour still clears 4.5:1 — `verify.py` enforces it.

**Done when:** the manifest names a theme file, and you have said which one and why if it is not the default.

### 3. Write `deck.yaml`

One entry per slide, in service order. The patterns are `opener`, `title`, `section`, `subject`, `scripture`, `image`, `closing`, `blank` (see `examples/donkey-and-sheep/deck.yaml`).

Split scripture at sentence boundaries so each slide holds at most **7 lines** at 40 pt or larger. Two or three verses per slide is normal; one long passage may span four slides, and that is correct.

**Done when:** every `[SCREEN]` span appears in a slide, every `[NOTES]` span appears in some slide's `notes`, and the reference is attached to every scripture slide.

If the deck comes back edited — someone else's pass, or a round-trip through Google Slides — do not rebuild it and lose their text. Normalise it instead:

```bash
python scripts/normalize.py "edited.pptx" "normalised.pptx"
```

It keeps every word, then restores the scale: scripture 42/40/38, references 28 with tracking, subject name 40 gold above the rule, statements 54, list items 54, left-aligned. It prints what it changed, so you can report the drift rather than silently fixing it.

### 4. Build and verify

```bash
python scripts/build.py  examples/donkey-and-sheep/deck.yaml
python scripts/verify.py examples/donkey-and-sheep/deck.yaml
```

`verify.py` renders previews and fails on: a missing explicit background, text overflow, body text under the theme minimum, contrast under 4.5:1, or a picture without alt text.

**Done when:** it prints `all checks passed`, and you have looked at `out/preview/contact-1.png` yourself.

### 5. Hand off

Give the `.pptx`, the contact sheets, and one line of operator instructions: import into ProPresenter, backgrounds are baked in, and **speaker notes do not survive that import** — PowerPoint-only. If the team presents from ProPresenter, ask whether the pastor needs the notes as a separate printed outline. Mention anything you changed in the source text (typos, citations, splits).

Then write the cue sheet for whoever runs the screens:

```bash
python scripts/cue_sheet.py examples/donkey-and-sheep/cues.yaml
```

One row per slide, cues written as *the words to listen for* rather than timings — the pastor will not hit a clock. Mark the two or three slides that need a hold. Keep the sheet to header + rows: no setup paragraph, no glossary. Scope goes in the first cue ("cue when he steps up to preach, not during the welcome") and in the standard; operator keys go in the bottom box. It prints Letter, two pages, light paper.

**Done when:** the cue sheet covers every slide number in the deck and every hold has an explicit instruction.

## Hard rules

These are what make the deck readable in a room, and they are not stylistic preferences.

- **Body text 38–42 pt, bold, sans.** Verdana's large x-height and open apertures survive a phone stream and the back row; a light serif at 30–36 pt photographs fine and disappears on a projector.
- **7 lines maximum.** Split the passage rather than shrink the type.
- **Cream on near-black, one accent.** No pure white, no second accent colour.
- **Explicit background on every slide.** A full-bleed picture is not a background: without `<p:bg>`, importers show the master's white underneath.
- **Lettered labels, not progress markers.** No `1 / 2` counters on screen.
- **Left-aligned, never justified.** No text over busy artwork without a scrim.
- **Sans everywhere, no italics.** One family, one weight rule; italics and thin serifs are the first casualties at distance.
- **Alt text on every picture.**

## Changing colours

`themes/*.json` is the single source of truth:

```json
"background": {"top": "#0B0B0C", "bottom": "#14100A", "glow": "#7A5530"},
"ink": {"primary": "#F6F0E2", "secondary": "#C6BAA6", "muted": "#94897A",
        "accent": "#E3B45C", "rule": "#3A3128"}
```

Keep `primary` near-white and `accent` saturated; everything else follows. `verify.py` reports the contrast of every run, so a colour that looked fine in the editor but fails on the wall is caught before Sunday.

## Files

| Path | What it is |
|---|---|
| `scripts/inspect_source.py` | PDF → colour-classified inventory, optional image extraction |
| `scripts/build.py` | Manifest → `.pptx` (patterns, auto-fit, backgrounds, notes) |
| `scripts/verify.py` | Previews + accessibility/layout audit |
| `scripts/cue_sheet.py` | Print cue sheet (HTML → PDF) from a cues YAML |
| `scripts/normalize.py` | Bring an externally edited deck back to the type scale |
| `themes/sanctuary.json` | Default palette, type scale, limits |
| `STANDARD.md` | The design standard, rationale, and accessibility checklist |
| `examples/donkey-and-sheep/` | A complete deck: manifest, cue sheet, artwork, built output |

Requirements: `pip install -r scripts/requirements.txt`.
