#!/usr/bin/env python3
"""CLI: dump every text string on one slide of a deck, so the skill can see
exactly what needs replacing before drafting a build_deck.py spec — the
single biggest failure mode otherwise is leaving template filler text
("Lorem ipsum...", "Description text 1 size: 22px...") uncovered in a
replacements map.

Usage:
    python3 list_slide_text.py <deck.pptx> <slide_number_1_indexed>
"""
import sys
import os

sys.path.insert(0, os.path.dirname(__file__))
from pptx import Presentation
from deck_tools import find_shapes_recursive


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    deck_path, slide_number = sys.argv[1], int(sys.argv[2])
    prs = Presentation(deck_path)
    slide = prs.slides[slide_number - 1]

    print(f"Slide {slide_number} (layout: {slide.slide_layout.name})")
    # recurse into groups — team-roster cards, testimonial quotes, and
    # presenter photo captions all live nested inside GROUP shapes, and a
    # top-level-only scan reports them as empty when they're not.
    text_shapes = find_shapes_recursive(slide.shapes, lambda s: s.has_text_frame and s.text_frame.text.strip())
    for shape in text_shapes:
        for para in shape.text_frame.paragraphs:
            text = "".join(r.text for r in para.runs)
            if text.strip():
                print(f"  {text!r}")

    pictures = find_shapes_recursive(slide.shapes, lambda s: s.shape_type == 13)
    if pictures:
        print(f"  [{len(pictures)} picture(s) on this slide — logos/photos/testimonial images, not shown as text]")


if __name__ == "__main__":
    main()
