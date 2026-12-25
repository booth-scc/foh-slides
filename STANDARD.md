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
2. **Title** — date kicker, gold rule, two-line title, subtitle. Never the speaker's name on screen; the speaker belongs in the cue sheet and speaker notes.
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

## 5. Service decks — the ProPresenter profile

Whole services add three things a sermon deck does not have: worship lyrics, timed production moments (countdown, video, spoken-only reading, candle lighting), and motion backgrounds owned by ProPresenter. The `cmg_service` theme encodes the house rules for those decks; `service.yaml` puts them in service order.

### What is different from the sermon standard

| | Sermon (`sanctuary`) | Service decks (`cmg_service`) |
|---|---|---|
| Background | Baked dark gradient picture + explicit solid fill | **Transparent**, explicit `<a:noFill/>`; ProPresenter plays a motion background once on **slide 1** (Background layer, Loop) |
| Type | Verdana Bold, sentence case | CMG Sans Bold, **ALL CAPS** |
| Alignment | Left | Centred |
| Scripture | Left-aligned, 38–42 pt, 7 lines | **Statement** pattern: gold label 25 pt at top, centred body auto-fit 140 → 44 pt, 8 lines max. Scripture readings use the optional `cmg_scripture` profile: left-aligned body, gold vertical bar, reference label + short gold rule on the final slide only, one pinned size across the whole reading (Christmas Eve: 50 pt) |
| Lyrics | — | **Song** pattern: 48 pt constant, 1–2 lines, lower third, no punctuation, no labels, never shrinks or wraps |
| Video | — | One **blank transparent slide**; Foreground media action, Stop, Hold Last Frame |
| Cue sheet | Single-deck cue sheet (one row per slide, `cue_sheet.py`) | **Sermon only.** Service elements (songs, welcome, video, scripture reading, closing) get no cue sheet. If a service includes a sanctuary sermon deck, print that deck's cue sheet with the same `cue_sheet.py` |

What does **not** change: one family, bold, no italics, no pure white, one gold accent, explicit background declaration on every slide, contrast ≥ 4.5:1, the words to listen for instead of clocks, every hold explicit.

### Service geometry (`themes/cmg_service.json`)

- 16:9, 13.333 × 7.5 in.
- Label box: x 0.80, y 0.38, w 11.73, h 0.55 in; 25 pt gold (`#E9C46A`), 1.2 pt tracking, centred, anchor middle.
- Statement body box: x 0.80, y 1.24, w 11.73, h 5.62 in; primary cream (`#FBF7EE`); exact line spacing 1.08 × size; each authored line stays on one display line.
- Song box: x 0.55, y 4.78, w 12.23, h 2.36 in; 48 pt; exact line spacing 1.0625 × size (51 pt); centred, anchor middle.
- `contrast_bg`: `#101827` (audit reference for transparent slides). Primary is 15.7:1 and gold is 9.8:1 on it.

### Service patterns

1. **Statement** — gold label above, centred statement below. Used for welcome/prayer, scripture, devotional, candle lighting, closing and post-service. The label names the moment; the large text is what the room reads. Segment titles may repeat the label as the statement (e.g. label `DEVOTIONAL`, statement `DEVOTIONAL / & CANDLES`).
   - **Hierarchy card (optional `subline` + `rule: true`)** — for an occasion or greeting, replace equal stacked lines with: gold label, large two-line hero (hero box y 1.22, h 4.30), a 1.50 in centred gold hairline at y 5.70, and a tracked 28 pt secondary subline at y 6.02. Pre-Service uses this: `CHRISTMAS EVE` / `MERRY` / `CHRISTMAS` (124 pt) / rule / `SHORES COMMUNITY CHURCH`. Two big words and air beat four equal 80 pt lines.
2. **Song** — one or two lyric lines in the lower third. No title, verse/chorus label, or progress marker. Split at phrase boundaries; strip punctuation; keep 48 pt on every slide. The repeated line on a chorus slide is authored twice (e.g. `O COME LET US ADORE HIM` / `O COME LET US ADORE HIM`).
   - **ProPresenter groups:** never on screen, always in the manifest and file. Every song slide has a `group` — `Verse 1`, `Verse 2`, `Chorus`, `Bridge`, `Tag` — covering every slide, contiguous and unique. Author each distinct verse/chorus/bridge **once**; a repeated chorus or verse reuses the same group in the ProPresenter arrangement (e.g. `Verse 1 · Chorus · Verse 2 · Chorus · Verse 3 · Chorus`), never separate `Chorus 2/3` groups or duplicate `(repeat)` slides. `build.py` writes the groups as PowerPoint sections (`p14:sectionLst`) in the song `.pptx`; verifiers check they match; `Service Overview.md` lists each song's planned sequence and group slide ranges so the labels can be assigned/confirmed under ProPresenter's Group menu.
3. **Blank / media** — one transparent slide for countdown and opening video; the video lives in ProPresenter as a Foreground media action, leaving the slide available for lighting macros and clear-alls.
4. **Sermon deck inside a service** — a deck can keep `theme: sanctuary.json` (baked art, notes) and sit alongside service decks in the same `service.yaml`; it is built and verified by the same commands.

### Scripture reading profile (`cmg_scripture.json`, optional)

- Same palette, fonts, ALL CAPS, transparency and contrast rules as `cmg_service`, but left-aligned (`"align": "left"`): body box x 1.05, y 0.94, w 11.45, h 5.62 in (vertically centred on the slide), exact line spacing 1.24 × size (62 pt at 50 pt), max 6 lines per slide.
- Gold vertical bar beside the body (`layout.bar`: x 0.78, w 0.045, pad 0.06 in) spans the text block on every slide. The gold label sits top-left (x 1.05, y 0.36) with a 1.25 in gold rule beneath it (`layout.label_rule`: x 1.05, y 0.98) — on the **final slide of the reading only**; the reference stays off the other slides.
- Keep all slides in a reading at one pinned size (Christmas Eve: `statement_size: 50`; 3–6 lines per slide). Re-split lines at phrase boundaries rather than shrinking one slide; the builder fails if a pinned line wraps or overflows.

### Consistent scripture size

- A scripture reading is one block of text across however many slides it needs. Pin the body size at deck level with `statement_size` (e.g. `statement_size: 50` on Isaiah 9:6 and all three Luke readings) so every slide in every reading matches.
- The pinned size must fit every line on one display line and the longest slide inside the theme's statement box. The builder fails if a pinned line would wrap; re-split that line, do not shrink one slide to fit.
- Titles, welcome, devotional, candle-lighting and closing statements remain auto-fit unless deliberately pinned.
- `verify.py` / `verify_service.py` check that every slide of a pinned deck is at that size and fails if any slide drifts.

### Media and backgrounds

- Motion backgrounds: 1920×1080 loops stored in `02 Media/Backgrounds/`; `service.yaml` names each deck's background key, ProPresenter layer, loop, and a still `preview` frame used only for compositing PNG previews.
- The `.pptx` never embeds the motion background or the video. `service.yaml` is the source of truth for the ProPresenter actions; `Service Overview.md` repeats them in operator language.
- Keep **One Solitary Life**-type spoken moments in `service.yaml` as `kind: spoken`; they have no deck and no slides, and they stay in the service order and `Service Overview.md`.

### Cue sheets are sermon-only

Service elements do not get cue sheets — no whole-service run sheet, no per-slide sheet for songs, welcome/prayer, video moments, scripture readings, candle lighting or closing. The only cue sheet is the sermon deck's: write `cues.yaml` from that deck's slides and render it with `cue_sheet.py` (Section B). If the service has no sermon deck, it has no cue sheet.

---

## 6. ProPresenter and other importers

A slide whose background is only a full-bleed picture has **no** background fill in the file — the master's white shows through the moment an importer looks at the slide rather than the pixels. Every slide therefore carries an explicit `<p:bg>` declaration, and so does the master: a **solid fill** for baked themes (`sanctuary`), an **explicit `<a:noFill/>`** for transparent service themes (`cmg_service`, where ProPresenter owns the background action).

If a deck still imports white, the importer is reading the theme rather than the slide; set the background on the theme's `bg1` as well. For transparent service decks, make sure the motion background action fires on slide 1 (Background layer, Loop) before the text appears.

Notes live in the speaker-notes pane, but ProPresenter drops them on import — they only exist when the deck is opened in PowerPoint. If ProPresenter is the presentation tool, plan a separate notes document for the pastor. Service decks carry no cue sheet; only the sermon deck does.

---

## 7. Files

| File | Purpose |
|---|---|
| `scripts/inspect_source.py` | Classify a notes PDF into screen text and notes text |
| `scripts/build.py` | Manifest → `.pptx` (sermon patterns + song/statement/blank service patterns, auto-fit, backgrounds, notes) |
| `scripts/build_service.py` | `service.yaml` → every deck in service order |
| `scripts/verify.py` | Preview render + accessibility/layout/pattern audit |
| `scripts/verify_service.py` | Whole service: previews over motion-bg stills, contact sheets, audits, overview |
| `scripts/service_common.py` | Service manifest loader, background/preview helpers, PDF printer |
| `scripts/cue_sheet.py` | Sermon-only cue sheet (HTML → PDF) |
| `scripts/normalize.py` | Restore an externally edited sermon deck to the sanctuary scale |
| `scripts/pp22_handoff.py` | Optional PP 22 handoff: PowerPoint → 1920×1080 PNGs → pro-crud `.probundle` (new presentation only) |
| `themes/sanctuary.json` | Sermon palette, type scale, limits |
| `themes/cmg_service.json` | ProPresenter service profile (transparent, CMG Sans, centred, 48 pt lyrics) |
| `themes/cmg_scripture.json` | Optional ProPresenter scripture-reading profile (left-aligned, gold bar, last-slide reference) |
| `examples/donkey-and-sheep/` | Complete sermon deck example |
| `examples/sunday-service/` | Complete mini whole-service example |
