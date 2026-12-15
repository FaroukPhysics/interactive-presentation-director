# Contributing to Interactive Presentation Director

Contributions are welcome!

## Ideas for PRs
- New WCAG-verified widescreen themes in `presets/themes.json`
- New interactive HTML5 widgets or SVG chart primitives in `scripts/build_deck.py`
- Additional bilingual demo specs in `examples/`

## Running Tests Locally
```bash
pip install -r requirements.txt
playwright install chromium
python -m unittest discover -s tests -v
```
