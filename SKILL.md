---
name: foh-slides
description: Build Front-of-House slide decks for a whole Sunday service or special service (worship songs, scripture, welcome/prayer, video cues, closings) and sermon-only decks. Use when the user shares a service plan, Planning Center outline, sermon PDF/notes, or lyrics and wants slides, PowerPoints, ProPresenter-ready projection, a sermon cue sheet, or says "build the FOH deck", "make the screen slides", "build the service slides", or "slides for Sunday".
---

# FOH Slides

Turn the service plan into the decks that actually go on the screens: worship lyrics, scripture, titles, and video moments. Dark, conservative, readable from the back row, and built so every `.pptx` imports into ProPresenter without a white surprise.

Two deck families share one engine:

- **Sermon deck** (`themes/sanctuary.json`): baked near-black background, Verdana Bold, left-aligned scripture and take-home. The original flow below.
- **Service decks** (`themes/cmg_service.json`): transparent slides for ProPresenter motion backgrounds, CMG Sans Bold ALL CAPS, centred statements and lower-third worship lyrics. A `service.yaml` builds every deck in service order and writes the preview overview.

Use the service flow for a whole service. Use the sermon flow for a stand-alone message deck, or include a sanctuary sermon deck in `service.yaml` alongside the service decks.

**Cue sheets are for the sermon only.** Songs, welcome/prayer, video moments, scripture readings and other service elements do not get cue sheets. A service gets slides + previews; if a sermon deck is part of it, print that sermon deck's cue sheet with `cue_sheet.py` (Section B).

## Ask before assuming

Do not invent missing information. Before building — and again whenever a new gap appears — ask the user short, specific questions when any of these is missing or ambiguous:

- **Scope:** whole service (service flow) or stand-alone sermon; whether a live sermon deck is part of the service.
- **Sources:** the service plan/outline or sermon PDF/notes; lyrics and arrangement sequence; scripture text and translation; artwork, motion backgrounds and media files.
- **Order and wording:** sections, item order, presenters, durations, exact on-screen wording (song lines, verse/chorus groups, reference style).
- **Design choices:** any override of the default service theme (for example `cmg_scripture.json` for readings, a pinned size, or reference labels on every slide instead of the final slide only) and whether ProPresenter should be updated after building.
- **Outputs:** where the decks, previews and any ProPresenter updates should go.

When the user's source supplies a fact, use it as written. If a safe, reversible default is obvious, state which default you are using and proceed; otherwise stop and ask. Never invent song lines, arrangements, scripture wording, section order, media or design overrides to keep moving.

**Done when:** every open question that would change a deck, preview or ProPresenter state is answered, or the user has accepted a stated default.

---

## A. Whole-service workflow (`service.yaml`)

### 1. Inventory the plan

Read the Planning Center outline / service notes. List the sections and every item in order, including:

- timed items (pre-service, countdown, opening video, welcome, reading, songs, devotional, candle lighting, closing, post-service);
- **spoken-only moments** (readings with no slides) — keep them in `service.yaml` as `kind: spoken` so the service order and overview stay complete;
- each deck's **motion background** and any **Foreground video action**;
- each song's arrangement, key, singer, and sequence (V1, C, V2…).

Colour-classify a source PDF when it carries the screen/notes split:

```bash
python scripts/inspect_source.py "sermon.pdf" --images art/
```

**Done when:** you can name every section, deck, background, video action, spoken-only moment, and song sequence.

### 2. Pick the theme

- Service decks: `theme: cmg_service.json` (transparent, CMG Sans Bold, centred, ALL CAPS, 48 pt lower-third lyrics, gold label).
- Scripture reading decks may override with a left-aligned editorial theme: `theme: cmg_scripture.json` (same palette/fonts; left-aligned body at a pinned size with generous leading, optional `layout.bar` gold vertical bar beside the body and `layout.label_rule` short gold rule under the label; reference label on the final slide only).
- Sermon decks inside the service: `theme: sanctuary.json` (the default; baked).

To retheme, copy the JSON, change values, and name it in `service.yaml` / the deck. `verify.py` / `verify_service.py` enforce contrast ≥ 4.5:1. `cmg_service.json` needs the CMG Sans font installed (or it falls back to Verdana Bold for previews; confirm on the projection machine). Optional theme layout keys supported by `build.py`: `label_rule` (`x, y, w`, optional `weight`) draws a short rule under a statement label; `bar` (`x, w, pad`) draws a vertical accent bar spanning the statement body block.

**Done when:** `service.yaml` names the theme and every deck inherits or overrides it deliberately.

### 3. Write `service.yaml` and one YAML per deck

`service.yaml` holds the service order and background definitions:

```yaml
title: Christmas Eve Candlelight Service
date: December 24, 2026
theme: cmg_service.json
previews_dir: ../../04 Previews
media_dirs: ["../../02 Media"]
backgrounds:
  midnight_gold:
    label: BG Midnight Gold
    file: ../../02 Media/Backgrounds/BG Midnight Gold.mp4
    preview: backgrounds/bg-midnight-gold.jpg   # still frame for transparent previews
    pp_layer: Background
    pp_loop: true
sections:
  - name: OPENING
    items:
      - id: opening-video
        deck: Opening Video.yaml
      - id: welcome-prayer
        deck: Welcome & Prayer.yaml
  - name: THE CHRISTMAS STORY
    items:
      - id: one-solitary-life        # spoken-only: no deck, no slides
        kind: spoken
        title: "Reading: “One Solitary Life”"
        presenter: Jami
        duration: "20:00"
      - id: isaiah-9-6
        deck: Isaiah 9-6.yaml
```

Each deck manifest is normal FOH manifest YAML plus service metadata:

```yaml
title: Angels We Have Heard on High
kind: song                     # song | scripture | segment | welcome | devotional | closing | media
output: ../Angels We Have Heard on High.pptx
background: midnight_gold      # key in service.yaml backgrounds, or none
planning: {arrangement: Hillsong in D, sequence: "Verse 1 · Chorus · Verse 2 · Chorus · Verse 3 · Chorus", singer: Joy}
slides:
  - type: song
    group: Verse 1
    lines: [ANGELS WE HAVE, HEARD ON HIGH]
  - type: song
    group: Verse 1
    lines: [SWEETLY SINGING, OER THE PLAINS]
  - type: song
    group: Chorus
    lines: [GLORIA IN EXCELSIS DEO, GLORIA IN EXCELSIS DEO]
```

Slide types:

| Type | Use | Rules |
|---|---|---|
| `song` | worship lyrics | 1–2 authored lines, fixed song size (48), lower-third box, no punctuation, no labels/titles/section markers on screen, never shrinks or wraps. Every slide needs a `group` label (`Verse 1`, `Chorus 1`, `Bridge`, `Tag`…) for ProPresenter |
| `statement` | scripture, welcome/prayer, devotional, closing, segment titles | `label` in gold at top; `lines` centred below in the largest size from `statement_max` down to `statement_min`; fails if it will not fit rather than shrinking past the floor. Add `statement_size: 50` at deck level (or `size: 50` on a slide) to pin one consistent size across a reading. Add `subline` (tracked secondary line, 28 pt) and `rule: true` (short gold rule above it) for an occasion/hierarchy card |
| `blank` | countdown/opening video slide | one transparent blank slide over which ProPresenter plays the video as a Foreground media action |
| `opener` / `title` / `section` / `subject` / `scripture` / `image` / `closing` | sanctuary sermon decks | unchanged; see `examples/donkey-and-sheep/deck.yaml` |

For songs: **do not let the builder wrap lyrics silently**. Split at phrase boundaries in the manifest. Punctuation is stripped from on-screen lyrics (no commas, apostrophes, periods). Keep 48 pt on every lyric slide, including slides with fewer words. Match the planned sequence exactly; do not add arrangement details on screen.

**ProPresenter groups for songs.** Give every song slide a `group` label: `Verse 1`, `Verse 2`, `Chorus`, `Bridge`, `Tag`, etc. **Author each distinct verse/chorus/bridge once**: do not duplicate a repeated chorus or verse as `Chorus 2` / `Verse 1 (repeat)` slides or groups. Groups must cover every slide in the deck, be contiguous, and have unique labels; the planned sequence (`planning.sequence`) reuses the same group label in the ProPresenter arrangement (e.g. `Verse 1 · Chorus · Verse 2 · Chorus · Verse 3 · Chorus`, or Silent Night `Verse 1 · Verse 2 · Verse 3 · Verse 1 · Verse 2 · Verse 3`). `build.py` writes the groups as PowerPoint sections (`p14:sectionLst`) in the song `.pptx`; `verify_service.py` fails if the sections do not match the manifest, and `Service Overview.md` prints a **Song groups** table (planned sequence + group slide range) so the same labels can be assigned or confirmed in ProPresenter's Group menu after import. Nothing is added on screen.

For scripture readings: set `statement_size` once at deck level (e.g. `statement_size: 50` on Isaiah 9:6 and all three Luke readings) so every slide in every reading uses the same body size. Readings may use a project or shared theme such as `cmg_scripture.json` (left-aligned body, gold bar, reference label on the final slide only) — keep the same pinned size and leading across all readings. The builder validates every line at the pinned size and fails if a line would wrap or overflow; re-split a line rather than shrinking a reading. Statement titles outside the reading (welcome, devotional, closing) stay auto-fit unless pinned.

Occasion cards use hierarchy instead of four equal lines: a short gold label, a large two-line hero (`size: 124` if pinning), an optional short gold rule and a tracked secondary `subline`. Example — Pre-Service:

```yaml
- type: statement
  label: CHRISTMAS EVE
  lines: [MERRY, CHRISTMAS]
  size: 124
  subline: SHORES COMMUNITY CHURCH
  rule: true
```

For media decks:

```yaml
kind: media
background: none
duration: "5:00"
video_action: {media: "Christmas Eve - Countdown 5-00.mp4", layer: foreground, behavior: stop, end_behavior: hold_last_frame}
placeholder_label: Countdown 5:00 — Foreground video over blank transparent slide
slides:
  - type: blank
```

**Done when:** every screen item has a deck manifest, every spoken-only moment is a `kind: spoken` item, backgrounds/videos resolve, any scripture reading is pinned to one consistent size, and every song slide has a unique contiguous `group` label.

### 4. Build and verify

```bash
python scripts/build_service.py  "03 Presentations/_source/service.yaml"
python scripts/verify_service.py "03 Presentations/_source/service.yaml"
```

- `build_service.py` builds every deck from its own deck manifest: it checks IDs, output collisions, backgrounds, and media files first.
- `verify_service.py` opens every `.pptx`, compares slide counts, renders previews composited over each deck's `preview` still (for transparent decks), writes a 4-column contact sheet per deck and `Service Overview.md` (including the Song groups table), and runs the audit: explicit `<p:bg>` (noFill for transparent themes), fit, contrast, fonts, no italics, ALL CAPS, song size/line/no-punctuation/no-label/lower-third rules, song PowerPoint sections vs manifest groups, statement label/body scale/alignment/pinned size, alt text.

**Done when:** `verify_service.py` prints `all checks passed`, and you have looked at the contact sheets / `Service Overview.md` yourself.

### 5. Hand off

Give the `.pptx` decks, `04 Previews/` contact sheets, and `Service Overview.md`. Tell the operator:

- In ProPresenter, import each presentation. Service decks are **transparent** — set the motion background as a **Background action on slide 1 only** (Loop). Video decks are **blank transparent slides** with the video as a **Foreground media action** (Stop, Hold Last Frame). Apply these in ProPresenter; the `.pptx` records the intent in `service.yaml`, not as embedded media.
- **Speaker notes do not survive ProPresenter import** (PowerPoint-only). Service decks carry no cue sheet; only the sermon deck does.
- Mention any text changes: punctuation stripped from lyrics, references set with en dashes, line splits, corrected labels, pinned scripture size.

**Cue sheet — sermon only.** If the service includes a sanctuary sermon deck, write its `cues.yaml` from that deck's slides and print it with `cue_sheet.py` exactly as in Section B. Do not produce a cue sheet for songs, welcome/prayer, video moments, responsive readings, or any other service element.

---

## B. Sermon-only workflow (single deck)

### 1. Inventory the source

```bash
python scripts/inspect_source.py "sermon.pdf" --images art/
```

PyMuPDF reads each span's real colour, so `[SCREEN]` / `[NOTES]` is the author's own marking. Artwork-only pages and title pages are screen content even with no accent text.

**Done when:** every page is classified, and you can name the artwork pages.

### 2. Choose the theme

Default is `themes/sanctuary.json` (near-black, cream, gold). Colours change; geometry does not. `verify.py` enforces 4.5:1 contrast on every run.

**Done when:** the manifest names a theme file, and you have said which one and why if it is not the default.

### 3. Write `deck.yaml`

One entry per slide, in order. Patterns: `opener`, `title`, `section`, `subject`, `scripture`, `image`, `closing`, `blank` (see `examples/donkey-and-sheep/deck.yaml`).

**Title slide:** kicker, gold rule, title and subtitle only — **never put the speaker's name on the title slide** (it belongs in the cue sheet and speaker notes, not on screen).

**On screen:** opener/title, section breaks, closing, every accent-coloured span (scripture text and references).
**In speaker notes:** commentary, applications, bullet outlines, "not on screen" asides — verbatim enough to preach from. Never move notes text onto a slide because it looks empty.

Split scripture at sentence boundaries so each slide holds at most **7 lines** at 40 pt or larger. Two or three verses per slide is normal; one long passage may span four slides.

**Done when:** every `[SCREEN]` span appears in a slide, every `[NOTES]` span appears in some slide's `notes`, and the reference is attached to every scripture slide.

If the deck comes back edited — someone else's pass, or a round-trip through Google Slides — do not rebuild it and lose their text. Normalise instead:

```bash
python scripts/normalize.py "edited.pptx" "normalised.pptx"
```

It keeps every word, restores the sanctuary scale (scripture 42/40/38, references 28 with tracking, subject name 40 gold above the rule, statements 54, list items 54, left-aligned), and prints what it changed.

### 4. Build and verify

```bash
python scripts/build.py  examples/donkey-and-sheep/deck.yaml
python scripts/verify.py examples/donkey-and-sheep/deck.yaml
```

`verify.py` renders previews and fails on: a missing explicit background, text overflow, body text under the theme minimum, contrast under 4.5:1, or a picture without alt text.

**Done when:** it prints `all checks passed`, and you have looked at `out/preview/contact-1.png` yourself.

### 5. Hand off

Give the `.pptx`, the contact sheets, and one line of operator instructions: import into ProPresenter, backgrounds are baked in, and **speaker notes do not survive that import** — PowerPoint-only. If the team presents from ProPresenter, ask whether the pastor needs the notes as a separate printed outline. Mention anything you changed in the source text (typos, citations, splits).

**Native ProPresenter handoff (only when the church has the `propresenter` skill).** Probe the active workspace first with the `propresenter` skill's `ruby workspace_probe.rb` (from its `pptools/` folder). Do not decide from `check.rb`: a retained ProPresenter 7 folder can pass while ProPresenter 22 ignores it.

- **Active workspace is ProPresenter 22 (`pp22-native-loro-sqlite`):** build a `.probundle` with `python scripts/pp22_handoff.py "<deck>.pptx" --name "<Title>_FOH_<YYYY-MM-DD>"` (e.g. `Old-to-New_FOH_2026-12-27`; `--name` is the presentation name ProPresenter will show — the script names the `.pro` payload inside the bundle after it because PP imports the presentation under the payload's filename, not the bundle's or the document's internal name). It re-runs the probe and refuses unless the active workspace is PP 22, exports the deck through PowerPoint (not `out/preview/`), writes full-bleed 1920×1080 `Slide01.png`…, uses `pro-crud` to build one cue per slide image (full-bleed media-filled slide elements, not blank background-media actions), and verifies the bundle by rendering it back and checking each slide matches its PNG. Requires Microsoft PowerPoint, `pro-crud` and the `propresenter` skill's `workspace_probe.rb`; if PowerPoint shows *Grant File Access*, click **Select…**, go up to the parent folder so the target folder is selectable, click **Grant Access** (once per folder), and re-run. Never point `sermon_slides.rb`, `replace_images.rb` or any other `pptools` write tool at a PP 22 workspace. Give the operator the `.probundle` and: *open it in ProPresenter 22; in the Import Presentation dialog choose Library `Sermons` (the church's library for FOH decks) and Playlist `No Playlist` (or the service playlist if the team has one), then click OK.* Speaker notes do not transfer. This branch makes a new presentation only; it does not fill an existing Planning Center–linked placeholder in place — if that is required, import the bundle and re-link the placeholder to it in ProPresenter's UI (verify the link afterwards).
- **Active workspace is ProPresenter 7 (`pp7-protobuf`) and `ruby check.rb` passes on that active workspace:** the deck can land as a `.pro`: export real `Slide01.png`… files at 1920×1080 from PowerPoint (not `out/preview/`), quit ProPresenter, then have the `propresenter` skill run `sermon_slides.rb --src DIR --name "YYYY-MM-DD - Title"` for a new presentation, or `replace_images.rb --notes N=TEXT` to fill a linked placeholder while keeping its cues and macros. Audit the service afterwards.
- **Workspace unknown / probe fails:** keep the `.pptx` route above.

The cue sheet below is still required either way.

Then write the cue sheet:

```bash
python scripts/cue_sheet.py examples/donkey-and-sheep/cues.yaml
```

One row per slide, cues written as *the words to listen for* rather than timings. Mark the two or three slides that need a hold. Keep the sheet to header + rows: scope goes in the first cue ("cue when he steps up to preach, not during the welcome") and in the standard; operator keys go in the bottom box. Letter, two pages, light paper. `cue_sheet.py` finds Chrome/Chromium/Edge automatically (set `CHROME` to override).

**Done when:** the cue sheet covers every slide number in the deck and every hold has an explicit instruction.

---

## Hard rules — sermon standard (`sanctuary`)

- **Body text 38–42 pt, bold, sans.** Verdana's large x-height and open apertures survive a phone stream and the back row.
- **7 lines maximum.** Split the passage rather than shrink the type.
- **Cream on near-black, one accent.** No pure white, no second accent colour.
- **Explicit background on every slide.** A full-bleed picture is not a background: without `<p:bg>`, importers show the master's white underneath.
- **Lettered labels, not progress markers.** No `1 / 2` counters on screen.
- **Left-aligned, never justified.** No text over busy artwork without a scrim.
- **Sans everywhere, no italics.** One family, one weight rule.
- **Alt text on every picture.**

## Service-profile rules (`cmg_service`)

- **One family, bold, ALL CAPS.** CMG Sans Bold; no italics; no second font.
- **Songs:** 48 pt constant (even with fewer words), 1–2 lines maximum, lower third at x 0.55 / y 4.78 / w 12.23 / h 2.36 in, centred, no punctuation, no title/verse/chorus/section labels on screen, never auto-shrunk or wrapped. Every song slide carries a `group` label (Verse 1, Chorus, Bridge…): author each unique section once as a contiguous, uniquely named group; the arrangement reuses that group for repeats instead of duplicating slides or numbering extra groups. Groups become PowerPoint sections and the ProPresenter group guide in `Service Overview.md`.
- **Statements:** gold label 25 pt at top (x 0.80 / y 0.38 / w 11.73 / h 0.55), centred body in x 0.80 / y 1.24 / w 11.73 / h 5.62, each authored line on one display line, largest size from 140 pt down to a 44 pt floor, 8 lines max; builder refuses rather than silently overflow. Pin `statement_size` at deck level so a scripture reading stays at one size on every slide; the four Christmas Eve readings override with `cmg_scripture.json` (left-aligned 50 pt body, 1.24× leading, gold bar, label + gold rule on the final slide only).
- **Hierarchy cards (optional):** add `subline` and `rule: true` to a statement to move the hero body into x 0.80 / y 1.22 / w 11.73 / h 4.30, with a 1.50 in centred gold rule at y 5.70 and a 28 pt tracked secondary subline in x 0.80 / y 6.02 / w 11.73 / h 0.50. Used for Pre-Service; one hero idea instead of four equal lines.
- **Transparent background on every slide:** explicit `<a:noFill/>` in `<p:bg>` (and on the master). The motion background is applied once on slide 1 as a ProPresenter Background action. Preview stills live in `backgrounds/`.
- **Video decks:** one blank transparent slide; Foreground media action, Stop, Hold Last Frame. Never bake the video into the `.pptx`.
- **Contrast:** every run clears 4.5:1 against `contrast_bg` (`#101827`, the darkest common motion-background tone); primary `#FBF7EE`, accent `#E9C46A`.
- **One idea per slide / deck.** Countdown, Opening Video, and spoken-only moments stay in service order in `service.yaml` and `Service Overview.md`.
- **Cue sheets are sermon-only.** Print them from a sermon deck's `cues.yaml` via `cue_sheet.py`; never generate cue sheets for songs, welcome, video, or other service elements.

## Changing colours

Themes are the single source of truth:

```json
"background": {"top": "#0B0B0C", "bottom": "#14100A", "glow": "#7A5530"},
"ink": {"primary": "#F6F0E2", "secondary": "#C6BAA6", "muted": "#94897A",
        "accent": "#E3B45C", "rule": "#3A3128"}
```

For transparent service themes use `"mode": "transparent"`, `"contrast_bg"`, and `ink` + `sizes` + `layout` + `type` (see `themes/cmg_service.json`). Keep primary near-white and accent saturated. `verify.py` / `verify_service.py` report the contrast of every run, so a colour that looked fine in the editor but fails on the wall is caught before Sunday.

## Files

| Path | What it is |
|---|---|
| `scripts/inspect_source.py` | PDF → colour-classified inventory, optional image extraction |
| `scripts/build.py` | Manifest → `.pptx` (all patterns, auto-fit, backgrounds, notes) |
| `scripts/build_service.py` | `service.yaml` → every deck in service order |
| `scripts/verify.py` | Previews + accessibility/layout/pattern audit for one deck |
| `scripts/verify_service.py` | All decks: previews over motion-bg stills, contact sheets, service checks, overview |
| `scripts/service_common.py` | Service loading, backgrounds, preview naming, headless PDF printing |
| `scripts/cue_sheet.py` | Sermon-only cue sheet (HTML → PDF) from a cues YAML |
| `scripts/normalize.py` | Bring an externally edited sermon deck back to the sanctuary type scale |
| `scripts/pp22_handoff.py` | PP 22 new-presentation handoff: PowerPoint PDF → 1920×1080 PNGs → pro-crud `.probundle` (media-filled slides, verified) |
| `themes/sanctuary.json` | Sermon palette, type scale, limits |
| `themes/cmg_service.json` | ProPresenter service profile: transparent, CMG Sans, centred, 48 pt lyrics |
| `themes/cmg_scripture.json` | Optional scripture-reading profile: same palette/fonts, left-aligned body, gold bar, label + gold rule |
| `STANDARD.md` | Design standard, rationale, accessibility checklist, service profile |
| `examples/donkey-and-sheep/` | Complete sermon deck example |
| `examples/sunday-service/` | Complete mini whole-service example (song, scripture, message, sermon-only cue sheet) |

Requirements: `pip install -r scripts/requirements.txt`. A Chromium browser (Chrome/Edge/Chromium) is needed for sermon cue-sheet PDFs; CMG Sans must be installed on the build machine for the service profile (otherwise it falls back to Verdana Bold for previews).
