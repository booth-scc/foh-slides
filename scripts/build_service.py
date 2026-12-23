#!/usr/bin/env python3
"""
Build every deck in a whole-service manifest.

    python scripts/build_service.py path/to/service.yaml

service.yaml lists the service sections and the deck manifests in service
order, plus the motion backgrounds each deck uses in ProPresenter.  This
script builds each deck from its own YAML (the same builder and themes as a
single sermon deck) and checks the cross-deck wiring first: unique IDs and
output files, known backgrounds, and existing background/video media.
"""

import argparse
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from build import build_spec  # noqa: E402
from service_common import check_service, deck_entries, load_service  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("service")
    ap.add_argument("--only", action="append", default=[],
                    help="build only this deck id (repeatable)")
    args = ap.parse_args()

    service = load_service(args.service)
    problems = check_service(service)
    if problems:
        print("SERVICE ISSUES")
        for p in problems:
            print("  -", p)
        sys.exit(1)

    decks = deck_entries(service)
    if args.only:
        wanted = set(args.only)
        unknown = wanted - {e["id"] for e in decks}
        if unknown:
            raise SystemExit(f"unknown deck id(s): {', '.join(sorted(unknown))}")
        decks = [e for e in decks if e["id"] in wanted]

    total = 0
    for entry in decks:
        out, theme, n = build_spec(
            entry["deck"], entry["deck_base"],
            default_theme=service.get("theme"),
            output_override=entry["output"])
        total += n
        bg = entry["deck"].get("background", "none")
        print(f"  {entry['id']}: {n} slides · {bg}")

    print(f"built {len(decks)} presentation(s), {total} slides for {service.get('title', '')}")


if __name__ == "__main__":
    main()
