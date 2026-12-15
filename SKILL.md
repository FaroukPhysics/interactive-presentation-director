---
name: interactive-presentation-director
description: Design, validate, and compile single-file interactive 16:9 HTML presentations (1920x1080) with animated KPI counters, clickable tabs, clickable milestone timelines, Presenter Mode (P + speaker notes + timer), 1-click PDF & PowerPoint (.pptx) export, Brand Identity Onboarding (--brand), 3D/SVG visuals, native Arabic RTL and English LTR BiDi support, and strict WCAG 2.2 AA QA.
---

# Interactive Presentation Director (Open-Source Agent Skill)

Turn any outline, document, or workshop syllabus into a **single-file interactive `16:9` HTML presentation** — plus a crisp **16:9 PDF**, an editable **`.pptx` with Speaker Notes**, a **`contact-sheet.jpg`**, and **`qa_report.json`** verified mathematically (`--strict`).

*(No terminal or Python setup? Use [`prompts/WEB_CHAT_PROMPT.md`](prompts/WEB_CHAT_PROMPT.md) inside ChatGPT, Claude Web, or Gemini.)*

---

## Three-Gate Workflow

### Gate 0: Brand Identity Onboarding (First Run Only)
1. Check if `brand-profile.json` exists. If missing, ask **5 quick questions** (or run `python scripts/build_deck.py --init-brand brand-profile.json`):
   - Brand Name, `@handle`, and Website URL
   - Brand Colors (`bg`, `ink`, `accent` HEX) or choice from `presets/themes.json`
   - Logo file path (dark/light ground variants optional)
   - Target Audience & Voice Tone
   - Default Language (`en` LTR or `ar` RTL)
2. Validate custom brand palettes via `--validate-only --brand brand-profile.json`.

### Gate 1: Slide Storyboard Table (Confirm Before Building)
1. Present a concise storyboard table:
   - `Slide #` | `Layout (from references/layouts.md)` | `Headline & Core Points` | `Interactive / Visual Element` | `Speaker Note`
2. Rotate across the **10 layouts** (`title_hero`, `kpi_grid`, `interactive_tabs`, `process_timeline`, `comparison_split`, `split_visual`, `bento_grid`, `data_chart`, `quote_thesis`, `closing_cta`) — never repeat layouts back-to-back.
3. Wait for user confirmation unless instructed to build immediately.

### Gate 2: Visual Assets, Build & Strict QA

1. *(Optional)* Generate text-free 3D visuals matched to slide HEX via `scripts/generate_visuals.py` (`GEMINI_API_KEY`).
2. Write `deck.json` following `references/layouts.md` (include `"notes"` on each slide for Presenter Mode and `.pptx`).
3. Validate schema & WCAG contrast math:
   ```bash
   python scripts/build_deck.py --spec deck.json --brand brand-profile.json --validate-only
   ```
4. Build interactive HTML + PNGs + 16:9 PDF + `.pptx` + Strict QA:
   ```bash
   python scripts/build_deck.py --spec deck.json --brand brand-profile.json --out-dir out/my-deck --pptx --strict
   ```
5. Inspect `contact-sheet.jpg` visually to verify typography, margins, RTL BiDi isolation, and zero visual glitches.

---

## Keyboard Shortcuts Inside `presentation.html`
- `Click Stage` / `→` / `←` *(auto-reversed in Arabic RTL)* / `Space` / `Enter`: Reveal next point step-by-step, then advance slide
- `R`: Toggle **Step-by-Step Click-to-Reveal** ON/OFF
- `P`: Toggle **Presenter Mode** (Speaker Notes + Next Slide + Elapsed Timer)
- `O`: Toggle **Slide Overview Grid**
- `F`: Toggle **Fullscreen**
- **Export PDF** button: Prints exact `1920×1080` slides to PDF with all revealed points visible and zero blank pages
