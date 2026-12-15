# Interactive Presentation Director

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10+-3776AB.svg)](https://www.python.org/downloads/)
[![CI](https://github.com/ahmed-sysy/interactive-presentation-director/actions/workflows/ci.yml/badge.svg)](https://github.com/ahmed-sysy/interactive-presentation-director/actions/workflows/ci.yml)
[![Works With](https://img.shields.io/badge/Works%20With-ChatGPT%20%7C%20Claude%20%7C%20Gemini%20%7C%20Codex%20%7C%20Cursor-111827.svg)](#two-ways-to-run)

**Build single-file interactive `16:9` HTML presentations (`1920×1080`) with Step-by-Step Click-to-Reveal pacing, animated SVG charts (`bar` + Dataset Switcher, `line` trend curve, `donut` ring), clickable tabs & roadmaps, Presenter Mode (`P` + timer + speaker notes), 1-click PDF & PowerPoint (`.pptx`) export, Brand Identity Onboarding (`--brand`), native Arabic RTL + English LTR BiDi support, and strict WCAG 2.2 AA QA.**

Live browser demos (GitHub Pages):
- **English Keynote Demo:** [Open Live Interactive Presentation](https://ahmed-sysy.github.io/interactive-presentation-director/en/)
- **Arabic RTL Strategy Demo:** [افتح العرض التفاعلي العربي مباشرة](https://ahmed-sysy.github.io/interactive-presentation-director/ar/)

---

## Why This Beats Static AI Slide Generators

| Feature | Generic HTML Slide Skills | Slidev / Reveal.js Boilerplates | `interactive-presentation-director` (This Repo) |
| :--- | :---: | :---: | :---: |
| **Zero-Bloat Single Offline HTML** | Yes | Requires Node build | **Yes (1 portable `.html` file)** |
| **Real Interactive Widgets & Pacing** | Rare (static bullets) | Manual coding | **Click-to-Reveal (`R`), Animated Bar/Line/Donut Charts, KPIs, Tabs & Timeline** |
| **Presenter Mode (`P`) + Timer** | Rare | Plugin setup | **Built-in drawer with notes + live timer** |
| **PDF + `.pptx` (with Notes) Export** | HTML only | Manual PDF | **16:9 PDF + `.pptx` with Speaker Notes via `--pptx`** |
| **Brand Identity Onboarding (`--brand`)** | Generic lookalikes | Manual theme CSS | **5-question onboarding + `brand-profile.json` + WCAG math** |
| **Arabic RTL + BiDi Isolation** | Frequently broken | Manual CSS overrides | **Chromium + Cairo / IBM Plex + RTL keyboard nav + BiDi spans** |
| **No-Code Web Chat Mode** | Coding Agents only | CLI only | **Works in ChatGPT / Claude / Gemini via `WEB_CHAT_PROMPT.md`** |

---

## Live Preview Snapshots (English LTR & Arabic RTL)

### English Interactive Keynote (`midnight-keynote` — 9 slides)
![English Interactive Deck Contact Sheet](docs/demo-en-contact-sheet.jpg)

### Arabic RTL Executive Strategy (`warm-executive` — 8 slides)
![Arabic RTL Interactive Deck Contact Sheet](docs/demo-ar-contact-sheet.jpg)

---

## Two Ways to Run

### Option 1 — No-Code Web Chat Mode (ChatGPT / Claude / Gemini)
1. Copy the prompt from [`prompts/WEB_CHAT_PROMPT.md`](prompts/WEB_CHAT_PROMPT.md).
2. Paste it into **Claude (Artifacts)**, **Gemini (Canvas / Gems)**, or **ChatGPT**.
3. Answer the **5 Brand Onboarding questions** and review the storyboard.
4. Present directly in your browser or click **"Export 16:9 PDF"**.

### Option 2 — Pro Coding Agent & CLI Mode (Claude Code / Codex / Antigravity / Cursor)

```bash
git clone https://github.com/ahmed-sysy/interactive-presentation-director.git
cd interactive-presentation-director
pip install -r requirements.txt
playwright install chromium

# Build the English 8-slide interactive keynote + 16:9 PDF + PPTX + Strict QA
python scripts/build_deck.py --spec examples/en-ai-product-keynote.json --out-dir out/demo-en --pptx --strict

# Build the Arabic RTL 7-slide executive deck + 16:9 PDF + PPTX + Strict QA
python scripts/build_deck.py --spec examples/ar-strategy-presentation.json --out-dir out/demo-ar --pptx --strict
```

---

## 10 Slide Layouts & 5 WCAG-Verified Themes

- **Interactive Layouts:** `kpi_grid`, `interactive_tabs`, `process_timeline`, `comparison_split`.
- **Visual / Editorial Layouts:** `title_hero`, `split_visual`, `bento_grid`, `data_chart`, `quote_thesis`, `closing_cta` (full schema in [`references/layouts.md`](references/layouts.md)).
- **Themes:** `midnight-keynote`, `warm-executive`, `cobalt-summit`, `emerald-boardroom`, `monochrome-studio` (`python scripts/build_deck.py --list-themes`).

---

## Keyboard Shortcuts Inside `presentation.html`
- `Click Stage` / `→` / `←` *(RTL-aware)* / `Space` / `Enter`: Reveal next point step-by-step, then advance slide
- `R`: Toggle **Step-by-Step Click-to-Reveal** ON/OFF (PDF & PPTX always export complete)
- `P`: Toggle **Presenter Mode** (Speaker Notes + Up Next + Elapsed Timer)
- `O`: Toggle **Slide Overview Grid**
- `F`: Toggle **Fullscreen**

---

## Contributing & License

See [CONTRIBUTING.md](CONTRIBUTING.md). Released under the [MIT License](LICENSE) by **Ahmed Sysy** ([GitHub](https://github.com/ahmed-sysy)).
