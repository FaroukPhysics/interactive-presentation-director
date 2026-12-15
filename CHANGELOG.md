# Changelog

## [1.0.0] - 2026-12-15

### Added
- Single-file `1920×1080` interactive HTML5 presentation compiler (`scripts/build_deck.py`) with responsive viewport scaling.
- 10 widescreen layouts including live interactive widgets (`kpi_grid`, `interactive_tabs`, `process_timeline`, `comparison_split`) and **Step-by-Step Click-to-Reveal (`R`)** pacing.
- 3 **Interactive Animated SVG Charts** (`data_chart`: `bar` with live Dataset Switcher, `line` animated trend curve, `donut` interactive ring chart) with hover/click detail tooltips.
- Built-in Presenter Mode (`P` + live timer + speaker notes), Slide Overview Grid (`O`), Fullscreen (`F`), and RTL-aware keyboard navigation.
- Multi-format export: offline `presentation.html`, exact `1920×1080` multi-page PDF, optional `.pptx` with Speaker Notes (`--pptx`), and `contact-sheet.jpg`.
- Brand Identity Onboarding (`Gate 0` + `--brand` / `--init-brand`) + strict mathematical `--strict` WCAG 2.2 AA, overflow, margin, and overlap QA.
- No-Code Web Chat Mode (`prompts/WEB_CHAT_PROMPT.md`) for ChatGPT, Claude, and Gemini.
- 5 WCAG-verified themes, 17 built-in SVG icons, optional `scripts/generate_visuals.py` 3D helper, English & Arabic live demos, and GitHub Actions CI.
