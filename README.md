# AE Deck Maker

Build PowerPoint slides from your own template. Install `python3 -m pip install python-pptx`. Place the approved template at `master-deck/master-deck.pptx`. Run `python3 scripts/list_slide_text.py master-deck/master-deck.pptx 1` and edit `spec.example.json` to match the exact source text. Run `python3 scripts/build_deck.py spec.example.json output.pptx`. Keep customer decks and private templates outside Git.
