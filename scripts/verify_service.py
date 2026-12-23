#!/usr/bin/env python3
"""
Verify a whole-service build: every presentation, previews, and service wiring.

    python scripts/verify_service.py path/to/service.yaml

For each deck in service.yaml this:
  - opens the built .pptx and checks slide count against the manifest,
  - renders previews composited over the deck's motion-background still
    (transparent ProPresenter themes) or its own baked background,
  - writes 04 Previews/<Deck>/NN.png and a 4-column contact sheet per deck,
  - runs the layout/accessibility audit plus the song and statement rules,
  - checks backgrounds/video actions and writes a Service Overview.md.

Exits non-zero if any deck fails, so it can gate Sunday.
"""

import argparse
import os
import re
import sys

from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from build import apply_slide_defaults, resolve_theme  # noqa: E402
from service_common import (background_action_text, check_service,  # noqa: E402
                            deck_entries, load_service, preview_dir_name,
                            preview_frame, resolve)
from verify import audit, make_contact_sheet, render, section_problems  # noqa: E402


def overview_markdown(service, entries, previews_dir):
    lines = [f"# {service.get('title', 'Service')} — Service Overview", ""]
    if service.get("date"):
        lines += [f"**Date:** {service['date']}  "]
    if service.get("call_time"):
        lines += [f"**Call time:** {service['call_time']}  "]
    lines += [f"**Previews:** `{os.path.basename(previews_dir.rstrip(os.sep))}/`", ""]
    lines += ["| # | Section | Item | Kind | Slides | Background / action | Preview |",
              "|---:|---|---|---|---:|---|---|"]
    n = 0
    total_slides = 0
    total_items = 0
    for e in entries:
        deck = e.get("deck")
        item = e["item"]
        total_items += 1
        if deck is None:
            n += 1
            lines.append(
                f"| {n} | {e['section'].get('name', '')} | {item.get('title', e['id'])} | "
                f"spoken only | — | no screen slides | — |")
            continue
        n += 1
        count = len(deck.get("slides") or [])
        total_slides += count
        name = preview_dir_name(deck, e["id"])
        action = background_action_text(service, deck).replace("<br>", "; ").replace("<b>", "").replace("</b>", "")
        lines.append(
            f"| {n} | {e['section'].get('name', '')} | {deck.get('title', e['id'])} | "
            f"{deck.get('kind', '')} | {count} | {action} | `{name}/` |")
    lines += ["", f"**Totals:** {len(deck_entries(service))} presentations · "
                  f"{total_slides} slides · {total_items} service items", ""]

    # ProPresenter groups for songs (also written as PowerPoint sections)
    song_rows = []
    for e in deck_entries(service):
        deck = e["deck"]
        ranges = []
        for i, slide in enumerate(deck.get("slides") or [], 1):
            g = slide.get("group")
            if not g:
                continue
            if ranges and ranges[-1][0] == g:
                ranges[-1][2] = i
            else:
                ranges.append([g, i, i])
        if ranges:
            seq = " → ".join(
                f"{g} ({a}–{b})" if a != b else f"{g} ({a})" for g, a, b in ranges)
            planned = str((deck.get("planning") or {}).get("sequence") or "")
            song_rows.append(f"| {deck.get('title', e['id'])} | {planned} | {seq} |")
    if song_rows:
        lines += [
            "## Song groups (ProPresenter)", "",
            "Each slide's group is embedded as a PowerPoint section and is the label to "
            "assign in ProPresenter (Group → existing/new label). Every unique "
            "verse/chorus/bridge is one group; repeated uses in the planned sequence reuse "
            "that same group in the ProPresenter arrangement instead of duplicating slides "
            "or numbering extra groups.", "",
            "| Song deck | Planned sequence (arrangement) | Groups in deck (slide range) |",
            "|---|---|---|",
        ] + song_rows + [""]
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("service")
    args = ap.parse_args()

    service = load_service(args.service)
    problems = check_service(service)
    previews_dir = resolve(service["_base"], service.get("previews_dir") or "previews")
    os.makedirs(previews_dir, exist_ok=True)

    stats = {"slides": 0, "decks": 0, "songs": 0, "statements": 0}
    smallest = 99
    entries = service["_entries"]

    for entry in entries:
        deck = entry.get("deck")
        if deck is None:
            continue
        label = entry["id"]
        out = entry["output"]
        if not os.path.exists(out):
            problems.append(f"{label}: built deck missing: {out}")
            continue
        try:
            prs = Presentation(out)
        except Exception as exc:
            problems.append(f"{label}: cannot open {out}: {exc}")
            continue

        expected_n = len(deck.get("slides") or [])
        if len(prs.slides) != expected_n:
            problems.append(f"{label}: built deck has {len(prs.slides)} slides, manifest says {expected_n}")
        stats["slides"] += len(prs.slides)
        stats["decks"] += 1

        theme = resolve_theme(deck.get("theme") or service.get("theme") or "sanctuary", entry["deck_base"])
        frame = preview_frame(service, deck) if theme.transparent else None
        if theme.transparent and deck.get("background") not in (None, "none") and not frame:
            problems.append(f"{label}: no preview still defined for background {deck.get('background')!r}")
        if frame and not os.path.exists(frame):
            problems.append(f"{label}: preview still not found: {frame}")
            frame = None

        name = preview_dir_name(deck, label)
        outdir = os.path.join(previews_dir, name)
        if os.path.isdir(outdir):
            # clear stale preview images (both NN.png and slide-NN.png) so a
            # shortened deck cannot leave an old extra slide behind
            for old in os.listdir(outdir):
                if re.match(r"^(slide-)?\d+\.png$", old):
                    os.remove(os.path.join(outdir, old))
        render(prs, outdir, background_path=frame)
        files = []
        for f in sorted(os.listdir(outdir)):
            m = re.match(r"^slide-(\d+)\.png$", f)
            if m:
                final = f"{m.group(1)}.png"
                os.replace(os.path.join(outdir, f), os.path.join(outdir, final))
                files.append(os.path.join(outdir, final))
        files.sort(key=lambda p: int(os.path.splitext(os.path.basename(p))[0]))
        make_contact_sheet(files, os.path.join(previews_dir, f"{name} - Contact Sheet.png"),
                           title=deck.get("title") or name)

        slides_eff = apply_slide_defaults(deck)
        deck_problems, deck_stats = audit(prs, theme, slides_eff)
        deck_problems.extend(section_problems(prs, slides_eff))
        problems.extend(f"{label}: {p}" for p in deck_problems)
        stats["songs"] += deck_stats["songs"]
        stats["statements"] += deck_stats["statements"]
        smallest = min(smallest, deck_stats["smallest"])
        mark = "ok" if not deck_problems else f"{len(deck_problems)} issue(s)"
        print(f"  {name}: {len(prs.slides)} slides · {mark}")

    overview_path = os.path.join(previews_dir, "Service Overview.md")
    with open(overview_path, "w", encoding="utf-8") as f:
        f.write(overview_markdown(service, entries, previews_dir))

    print(f"{stats['decks']} presentations · {stats['slides']} slides · "
          f"{stats['songs']} song slides · {stats['statements']} statement slides · "
          f"smallest text {smallest if smallest < 99 else '-'}pt")
    print(f"previews: {previews_dir}")
    print(f"overview: {overview_path}")
    if problems:
        print("\nISSUES")
        for p in problems:
            print("  -", p)
        sys.exit(1)
    print("all checks passed")


if __name__ == "__main__":
    main()
