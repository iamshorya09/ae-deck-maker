#!/usr/bin/env python3
"""CLI: append one or more on-brand slides, copied from the master deck's
template library, into a target deck (job 2 / job 3-lite).

Usage:
    python3 build_deck.py <spec.json> <output.pptx>

spec.json shape:
{
  "master_deck": "master-deck/master-deck.pptx",
  "base_deck": "test-inputs/zenskar-deck.pptx"   // optional; omit to start
                                                   // a fresh deck from the
                                                   // master deck itself
  "slides": [
    {
      "template_slide_number": 41,        // from brand-kit/master-deck-catalog.json
      "replacements": {
        "Layout one with image, header size 32px": "Collections Automation",
        "Layout one, header sized 32px": "Automated dunning..."
      }
    },
    ...
  ]
}

Every "replacements" entry does an exact-substring run-level replace, so the
copied run's existing font/size/color (already on-brand, straight from the
master deck) is preserved untouched — this script never invents formatting.
"""
import sys
import os
import json

sys.path.insert(0, os.path.dirname(__file__))
from pptx import Presentation
from deck_tools import copy_slide_from, set_slide_text


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    spec_path, out_path = sys.argv[1], sys.argv[2]
    with open(spec_path) as f:
        spec = json.load(f)

    master_path = spec["master_deck"]
    base_path = spec.get("base_deck", master_path)
    dest = Presentation(base_path)

    added = 0
    for slide_spec in spec["slides"]:
        n = slide_spec["template_slide_number"]
        new_slide = copy_slide_from(master_path, n, dest)
        replacements = slide_spec.get("replacements", {})
        if replacements:
            unmatched = set_slide_text(new_slide, replacements)
            if unmatched:
                print(f"  WARNING: template {n} — these strings weren't found on the slide "
                      f"(check list_slide_text.py output for exact text): {unmatched}")
        added += 1

    dest.save(out_path)
    print(f"Added {added} slide(s). Saved to {out_path} ({len(dest.slides)} slides total).")


if __name__ == "__main__":
    main()
