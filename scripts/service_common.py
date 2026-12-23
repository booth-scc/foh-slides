#!/usr/bin/env python3
"""Shared helpers for full-service manifests (service.yaml + deck YAML files)."""

import html
import os
import pathlib
import re
import shutil
import subprocess
import tempfile

import yaml

HERE = os.path.dirname(os.path.abspath(__file__))


def resolve(base, path):
    if not path:
        return path
    return path if os.path.isabs(path) else os.path.normpath(os.path.join(base, path))


def load_yaml(path):
    with open(path, encoding="utf-8") as f:
        return yaml.safe_load(f)


def load_service(service_path):
    """Load service.yaml and every deck it references.

    Returns the service dict with:
      _path, _base
      _entries: ordered list of {section, item, deck, deck_base, deck_path, id}
    A string item or `deck: file.yaml` loads a deck manifest. An item with
    `kind: spoken` (and no deck) is a spoken-only moment, such as a reading;
    it stays in service order and in Service Overview.md.
    An inline dict under `deck:` is supported for small services.
    """
    service_path = os.path.abspath(service_path)
    base = os.path.dirname(service_path)
    service = load_yaml(service_path)
    service["_path"] = service_path
    service["_base"] = base
    entries = []
    seen_ids = set()
    seen_outputs = {}
    default_theme = service.get("theme")
    author = (service.get("meta") or {}).get("author", "")

    for section in service.get("sections", []):
        for item in section.get("items", []):
            if isinstance(item, str):
                item = {"deck": item}
            entry = {
                "section": section,
                "item": item,
                "deck": None,
                "deck_base": base,
                "deck_path": None,
                "id": item.get("id"),
            }
            deck_ref = item.get("deck")
            if deck_ref is not None:
                if isinstance(deck_ref, str):
                    deck_path = resolve(base, deck_ref)
                    deck = load_yaml(deck_path)
                    deck_base = os.path.dirname(deck_path)
                    entry["deck_path"] = deck_path
                else:
                    deck = dict(deck_ref)
                    deck_base = base
                deck = dict(deck)
                deck["theme"] = deck.get("theme") or default_theme
                meta = dict(deck.get("meta") or {})
                meta.setdefault("author", author)
                meta.setdefault(
                    "subject",
                    f"{service.get('title', '')} — {section.get('name', '')}")
                deck["meta"] = meta
                entry["deck"] = deck
                entry["deck_base"] = deck_base
                entry["id"] = item.get("id") or deck.get("id") or deck.get("title")
                entry["output"] = resolve(deck_base, deck.get("output") or "deck.pptx")
            else:
                entry["id"] = item.get("id") or item.get("title") or f"item-{len(entries) + 1}"

            eid = str(entry["id"])
            if eid in seen_ids:
                raise ValueError(f"duplicate service item id: {eid!r}")
            seen_ids.add(eid)
            if entry.get("output"):
                norm = os.path.normcase(os.path.abspath(entry["output"]))
                if norm in seen_outputs:
                    raise ValueError(
                        f"two decks write the same file: {entry['output']} "
                        f"({seen_outputs[norm]!r} and {eid!r})")
                seen_outputs[norm] = eid
            entries.append(entry)

    service["_entries"] = entries
    return service


def deck_entries(service):
    return [e for e in service["_entries"] if e.get("deck")]


def background_defs(service):
    return service.get("backgrounds") or {}


def background_for(service, key):
    """Resolved background definition, or None for `none` / missing."""
    if not key or key == "none":
        return None
    defs = background_defs(service)
    if key not in defs:
        raise ValueError(f"unknown background key: {key!r}")
    base = service["_base"]
    bg = dict(defs[key])
    for field in ("file", "preview"):
        if bg.get(field):
            bg[field + "_path"] = resolve(base, bg[field])
    return bg


def preview_frame(service, deck):
    """Still frame used to composite transparent decks in previews."""
    bg = background_for(service, deck.get("background"))
    if bg and bg.get("preview_path"):
        return bg["preview_path"]
    return None


def preview_dir_name(deck, fallback="deck"):
    """Filesystem-safe folder/sheet name for a deck's previews."""
    name = str(deck.get("preview_name") or deck.get("title") or fallback)
    name = re.sub(r'[<>:"/\\|?*]+', " - ", name)
    return re.sub(r"\s+", " ", name).strip(" .-") or fallback


def background_action_text(service, deck):
    key = deck.get("background")
    parts = []
    if key and key != "none":
        bg = background_for(service, key)
        action = deck.get("background_action", "slide1")
        layer = bg.get("pp_layer", "Background")
        loop = " · Loop" if bg.get("pp_loop", True) else ""
        where = "slide 1 only" if action == "slide1" else action
        parts.append(f"<b>{html.escape(bg.get('label', key))}</b> · {layer}{loop} · {where}")
    if deck.get("video_action"):
        va = deck["video_action"]
        end_map = {"hold_last_frame": "Hold Last Frame", "loop": "Loop", "stop": "Stop"}
        end_label = end_map.get(str(va.get("end_behavior", "hold_last_frame")),
                                str(va.get("end_behavior", "Hold Last Frame")).replace("_", " ").title())
        parts.append(
            f"<b>Foreground video</b> · {html.escape(str(va.get('media', '')))} · "
            f"{html.escape(str(va.get('behavior', 'stop')).title())} · "
            f"{html.escape(end_label)}")
    placeholder = deck.get("placeholder_label")
    if placeholder:
        parts.append(f"<b>{html.escape(placeholder)}</b>")
    if not parts and deck.get("kind") in ("sermon", "message"):
        return "<b>Baked dark background</b> · in the deck"
    return "<br>".join(parts) if parts else "—"


def check_service(service):
    """Structural checks that do not depend on the built PPTX files."""
    problems = []
    if not service.get("sections"):
        problems.append("service has no sections")
    entries = service["_entries"]
    if not entries:
        problems.append("service has no items")
    defs = background_defs(service)
    for e in entries:
        deck = e.get("deck")
        label = e["id"]
        if deck is None:
            if e["item"].get("kind") != "spoken":
                problems.append(f"{label}: item has no deck and is not marked kind: spoken")
            continue
        if not deck.get("slides"):
            problems.append(f"{label}: deck has no slides")
            continue
        if deck.get("theme") is None:
            problems.append(f"{label}: no theme on deck or service")
        key = deck.get("background")
        if key and key != "none" and key not in defs:
            problems.append(f"{label}: unknown background {key!r}")
        if key and key != "none":
            bg = defs[key]
            fp = resolve(service["_base"], bg["file"]) if bg.get("file") else None
            if fp and not os.path.exists(fp):
                problems.append(f"{label}: background media not found: {fp}")
            pp = resolve(service["_base"], bg["preview"]) if bg.get("preview") else None
            if pp and not os.path.exists(pp):
                problems.append(f"{label}: background preview not found: {pp}")
        if deck.get("video_action"):
            media = deck["video_action"].get("media")
            if media:
                media_search = service.get("media_dirs") or []
                found = any(os.path.exists(resolve(service["_base"], os.path.join(d, media)))
                            for d in media_search) or os.path.exists(resolve(service["_base"], media))
                if not found:
                    problems.append(f"{label}: video action media not found: {media}")
        if deck.get("kind") == "song":
            for i, slide in enumerate(deck.get("slides", []), 1):
                if slide.get("type") != "song":
                    problems.append(f"{label} slide {i}: song deck must use type: song")
    return problems


# --------------------------------------------------------------------- PDF
def find_chrome():
    """Locate a Chromium browser for headless HTML → PDF printing."""
    env = os.environ.get("CHROME") or os.environ.get("CHROME_PATH")
    candidates = [env] if env else []
    candidates += [
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        shutil.which("google-chrome"),
        shutil.which("google-chrome-stable"),
        shutil.which("chromium"),
        shutil.which("chromium-browser"),
        shutil.which("microsoft-edge"),
        shutil.which("msedge"),
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    raise SystemExit(
        "No Chrome/Chromium/Edge found for PDF printing. "
        "Set CHROME to the browser executable.")


def print_pdf(html_path, pdf_path):
    chrome = find_chrome()
    html_path = os.path.abspath(html_path)
    pdf_path = os.path.abspath(pdf_path)
    os.makedirs(os.path.dirname(pdf_path) or ".", exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="foh-print-") as profile:
        cmd = [
            chrome, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
            f"--user-data-dir={profile}",
            f"--print-to-pdf={pdf_path}",
            pathlib.Path(html_path).resolve().as_uri(),
        ]
        subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL,
                       stderr=subprocess.DEVNULL, timeout=120)
    if not os.path.exists(pdf_path):
        raise SystemExit(f"PDF was not written: {pdf_path}")
