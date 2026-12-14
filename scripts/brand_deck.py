#!/usr/bin/env python3
"""CLI: re-brand an existing .pptx to match the Zenskar brand kit (job 1).

Usage:
    python3 brand_deck.py <input.pptx> <output.pptx>

Writes <output.pptx> plus a sibling "<output>.report.txt" listing every
font/size/color change that was made, so a human can spot-check the diff
instead of trusting it blindly.
"""
import sys
import os

sys.path.insert(0, os.path.dirname(__file__))
from deck_tools import apply_branding


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    in_path, out_path = sys.argv[1], sys.argv[2]
    report_path = out_path.rsplit(".", 1)[0] + ".report.txt"
    changes = apply_branding(in_path, out_path, report_path)
    print(f"Branded deck saved to {out_path}")
    print(f"{len(changes)} run(s) changed — see {report_path}")


if __name__ == "__main__":
    main()
