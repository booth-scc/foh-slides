# foh-slides

A skill for building Sunday Front-of-House slide decks: a single sermon deck or an entire service — worship songs, scripture, welcome/prayer, video moments and spoken-only items, and closings. Dark, conservative, and readable from the back row. Cue sheets are for the **sermon deck only**.

Built for a church projection workflow that ends in ProPresenter, but every deck is a plain `.pptx`.

## What it does

- **Sermon decks:** reads a sermon notes PDF, classifies each span as screen text or notes using the author's own accent colour, and builds a dark, baked-background `.pptx` from a YAML manifest.
- **Whole services:** `service.yaml` lists sections, decks, backgrounds and spoken-only items. `build_service.py` builds every deck; `verify_service.py` composites previews over each motion-background still, audits every deck, and writes `Service Overview.md`. No cue sheets are generated for service elements.
- **Worship songs:** constant 48 pt lower-third lyrics, max two lines, no punctuation, no labels on screen, never shrunk or wrapped silently. Every slide carries a ProPresenter group label (`Verse 1`, `Chorus`, `Bridge`…), written as a PowerPoint section and listed in `Service Overview.md`; each distinct verse/chorus is authored once and repeats reuse the same group in the arrangement.
- **Title slides:** kicker, rule, title and subtitle only — the speaker's name is never on the title slide (cue sheet/notes only).
- **Service statements:** centred gold label + statement in CMG Sans Bold ALL CAPS on transparent slides, with explicit `<a:noFill/>` and ProPresenter Background actions recorded in the manifest. Scripture readings can use the optional `cmg_scripture.json` profile (left-aligned 50 pt body, 1.24× leading, gold vertical bar, reference label + short gold rule on the final slide only) and pin `statement_size` so every slide in every reading uses the same size.
- **Sermon cue sheet only:** `cue_sheet.py` prints the single-deck, per-slide cue sheet for a sermon. Songs, welcome, video, scripture readings and other service elements have no cue sheet.
- **Verification:** overflow, minimum type size, pinned statement size, contrast, alt text, explicit backgrounds, ALL CAPS, no italics, song/statement pattern rules.
- **Clarify before building:** if scope, source material, wording, outputs or a design override is missing or ambiguous, the agent asks short clarifying questions instead of assuming.

The design standard lives in [`STANDARD.md`](STANDARD.md).

## Install

```bash
git clone git@github.com:booth-scc/foh-slides.git ~/.agents/skills/foh-slides
pip install -r ~/.agents/skills/foh-slides/scripts/requirements.txt
```

Then ask for "the FOH deck" or "the service slides" and the agent picks up the skill, or run the scripts directly. Cue-sheet PDFs need Chrome, Chromium or Edge (auto-detected; set `CHROME` to override). CMG Sans must be installed for the service profile; previews fall back to Verdana Bold if it is missing.

## Use — sermon deck

```bash
# 1. What is screen content, what is notes?
python scripts/inspect_source.py "Donkey & Sheep.pdf" --images art/

# 2. Write examples/my-message/deck.yaml, then:
python scripts/build.py  examples/my-message/deck.yaml

# 3. Check it before Sunday
python scripts/verify.py examples/my-message/deck.yaml

# 4. Print the sermon cue sheet (sermon deck only)
python scripts/cue_sheet.py examples/my-message/cues.yaml

# Optional: native ProPresenter 22 handoff (needs PowerPoint, pro-crud and the propresenter skill's probe)
# --name is the presentation name ProPresenter will show (e.g. Old-to-New_FOH_2026-12-27)
python scripts/pp22_handoff.py out/Deck.pptx --name "Old-to-New_FOH_2026-12-27"
```

`verify.py` writes `preview/slide-NN.png` and a contact sheet beside the deck, and exits non-zero if anything fails.

## Use — whole service or special service

```bash
# 1. Write service.yaml and one YAML per deck (see examples/sunday-service/)
python scripts/build_service.py  examples/sunday-service/service.yaml

# 2. Previews, audits, contact sheets, overview
python scripts/verify_service.py examples/sunday-service/service.yaml

# 3. Sermon-only cue sheet, if the service includes a sermon deck
python scripts/cue_sheet.py examples/sunday-service/message-cues.yaml
```

A service manifest can mix service decks (`cmg_service.json`), scripture readings using the optional left-aligned `cmg_scripture.json` profile, and a sanctuary sermon deck; each deck carries its own theme, output path, and background key. Service elements get no cue sheet — only the sermon deck does.

## Examples

- `examples/donkey-and-sheep/` — complete 29-slide sermon deck: manifest, artwork, cue sheet, built output.
- `examples/sunday-service/` — compact whole-service example: pre-service, a song, scripture, a sanctuary sermon deck with its own cue sheet, closing, transparent previews.

## Layout

```
SKILL.md                      the agent-facing process
STANDARD.md                   sermon standard + service profile
themes/sanctuary.json         sermon palette, type scale, limits
themes/cmg_service.json       ProPresenter service profile
themes/cmg_scripture.json     optional scripture-reading profile (left-aligned, gold bar, final-slide label + rule)
scripts/
  build.py                    manifest → .pptx
  build_service.py            service.yaml → all decks
  verify.py                   single-deck previews + audit
  verify_service.py           whole-service previews + audit + overview
  service_common.py           service loading, previews, PDF printing
  cue_sheet.py                sermon-only cue sheet
  inspect_source.py           PDF screen/notes inventory
  normalize.py                normalise an edited sermon deck
  pp22_handoff.py             PP 22 .probundle from a sermon deck + PowerPoint
examples/
  donkey-and-sheep/
  sunday-service/
```

## Requirements

Python 3.9+, `python-pptx`, `pillow`, `pyyaml`, `pymupdf`, `numpy` (see `scripts/requirements.txt`). Verdana (stock macOS/Windows) for sermons; CMG Sans for the service profile. A Chromium browser for sermon cue-sheet PDFs. The optional PP 22 handoff (`scripts/pp22_handoff.py`) also needs Microsoft PowerPoint and `pro-crud` on PATH.

## Private

This repository is private: it contains service content and artwork.
