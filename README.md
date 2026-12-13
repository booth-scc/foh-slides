# foh-slides

A skill for building Sunday Front-of-House slide decks from sermon notes: scripture and titles on screen, everything else in the speaker notes, dark and readable from the back row.

Built for a church projection workflow that ends in ProPresenter, but the output is plain `.pptx`.

## What it does

- Reads a sermon notes PDF and classifies each span as screen text or notes, using the author's own accent colour.
- Builds the deck from a small YAML manifest with seven slide patterns.
- Auto-fits scripture so it never drops below 40 pt, and splits long passages instead of shrinking them.
- Writes every slide with an explicit dark background, so importers never show white behind it.
- Verifies the result: overflow, minimum type size, contrast, alt text, background fill — then renders preview contact sheets.

The design standard lives in [`STANDARD.md`](STANDARD.md).

## Install

```bash
git clone git@github.com:booth-scc/foh-slides.git ~/.agents/skills/foh-slides
pip install -r ~/.agents/skills/foh-slides/scripts/requirements.txt
```

Then ask your agent for "the FOH deck" and it picks up the skill, or run the scripts directly.

## Use

```bash
# 1. What is screen content, what is notes?
python scripts/inspect_source.py "Donkey & Sheep.pdf" --images art/

# 2. Write examples/my-message/deck.yaml, then:
python scripts/build.py  examples/my-message/deck.yaml

# 3. Check it before Sunday
python scripts/verify.py examples/my-message/deck.yaml

# 4. Print the operator's cue sheet
python scripts/cue_sheet.py examples/my-message/cues.yaml
```

`verify.py` writes `preview/slide-NN.png` and a contact sheet beside the deck, and exits non-zero if anything fails.

## Example

`examples/donkey-and-sheep/` is a complete 28-slide deck: the manifest, the artwork, and the built preview contact sheets. It is the reference for how a deck should read.

## Layout

```
SKILL.md                 the agent-facing process
STANDARD.md              the design standard
themes/sanctuary.json    palette, type scale, limits
scripts/                 inspect_source.py · build.py · verify.py · cue_sheet.py
examples/donkey-and-sheep/
```

## Requirements

Python 3.9+, `python-pptx`, `pillow`, `pyyaml`, `pymupdf`, `numpy` (see `scripts/requirements.txt`). Verdana must be installed — it is on stock macOS and Windows.

## Private

This repository is private: it contains sermon content and artwork.
