import json
import subprocess
import sys
import unittest
from pathlib import Path

from scripts.build_deck import (
    ICONS,
    REPO_DIR,
    STAGE_H,
    STAGE_W,
    VALID_LAYOUTS,
    apply_brand_profile,
    build_deck_html,
    contrast_ratio,
    format_bidi_text,
    hex_to_rgb,
    load_themes,
    render_icon_svg,
    validate_spec,
)


class PresentationEngineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.themes = load_themes()

    def test_contrast_ratio_math(self) -> None:
        self.assertEqual(contrast_ratio((0, 0, 0), (255, 255, 255)), 21.0)
        self.assertEqual(contrast_ratio((255, 255, 255), (255, 255, 255)), 1.0)
        self.assertGreaterEqual(contrast_ratio(hex_to_rgb("#0F172A"), hex_to_rgb("#FAF6EE")), 15.0)

    def test_all_bundled_themes_pass_wcag_aa(self) -> None:
        self.assertGreaterEqual(len(self.themes), 5)
        for theme_name, theme in self.themes.items():
            for entry in theme["palette_cycle"]:
                bg = hex_to_rgb(entry["bg"])
                ink = hex_to_rgb(entry["ink"])
                muted = hex_to_rgb(entry["muted"])
                card_bg = hex_to_rgb(entry["card_bg"])
                card_ink = hex_to_rgb(entry["card_ink"])
                accent = hex_to_rgb(entry["accent"])

                self.assertGreaterEqual(contrast_ratio(ink, bg), 4.5, f"{theme_name}/{entry['name']} ink/bg")
                self.assertGreaterEqual(contrast_ratio(muted, bg), 4.5, f"{theme_name}/{entry['name']} muted/bg")
                self.assertGreaterEqual(contrast_ratio(card_ink, card_bg), 4.5, f"{theme_name}/{entry['name']} card")
                self.assertGreaterEqual(contrast_ratio(accent, card_bg), 4.5, f"{theme_name}/{entry['name']} accent")

    def test_brand_profile_and_wcag_rejection(self) -> None:
        brand = json.loads((REPO_DIR / "presets" / "brand-profile.example.json").read_text(encoding="utf-8"))
        spec = {
            "title": "Branded Keynote",
            "slides": [
                {"type": "title_hero", "headline": "Cover"},
                {"type": "closing_cta", "headline": "End", "cta": "Go", "bg": "#111827", "ink": "#F9FAFB"},
            ],
        }
        merged = apply_brand_profile(spec, brand, REPO_DIR)
        self.assertEqual(merged["handle"], "@northstar_ai")
        self.assertEqual(merged["website"], "northstar.example.dev")
        self.assertEqual(merged["theme"], "cobalt-summit")
        self.assertEqual(merged["slides"][0]["bg"], "#0A2540")
        self.assertEqual(merged["slides"][1]["bg"], "#111827")
        self.assertEqual(validate_spec(merged, self.themes), [])

        bad_brand = {"custom_palette": {"bg": "#FFFFFF", "ink": "#EAEAEA"}}
        bad_merged = apply_brand_profile({"title": "Bad", "slides": [{"type": "title_hero", "headline": "Hi"}]}, bad_brand)
        errs = validate_spec(bad_merged, self.themes)
        self.assertTrue(any("contrast" in e for e in errs))

    def test_bidi_isolation_and_icons(self) -> None:
        self.assertGreaterEqual(len(ICONS), 17)
        self.assertIn("<svg", render_icon_svg("rocket"))
        self.assertEqual(render_icon_svg("missing"), "")

        rtl = format_bidi_text("عرض 16:9 بنسبة 97% ونسخة v1.0 @ahmed", is_rtl=True)
        self.assertIn('<span dir="ltr" class="bidi-ltr">16:9</span>', rtl)
        self.assertIn('<span dir="ltr" class="bidi-ltr">97%</span>', rtl)
        self.assertIn('<span dir="ltr" class="bidi-ltr">v1.0</span>', rtl)
        self.assertIn('<span dir="ltr" class="bidi-ltr">@ahmed</span>', rtl)

    def test_all_10_layouts_and_interactive_controls(self) -> None:
        self.assertEqual(len(VALID_LAYOUTS), 10)
        slides = [
            {"type": "title_hero", "headline": "Hero", "icon": "cpu", "notes": "Note 1"},
            {"type": "kpi_grid", "headline": "KPIs", "kpis": [{"value": "97%", "label": "Pass"}]},
            {"type": "interactive_tabs", "headline": "Tabs", "tabs": [{"label": "A", "title": "Tab A", "points": ["P1"]}]},
            {"type": "process_timeline", "headline": "Flow", "steps": [{"step": "01", "label": "S1", "title": "Step 1"}]},
            {"type": "comparison_split", "headline": "Cmp", "before_points": ["Old"], "after_points": ["New"]},
            {"type": "split_visual", "headline": "Split", "points": [{"title": "T", "text": "B"}]},
            {"type": "bento_grid", "headline": "Bento", "cards": [{"title": "C1", "text": "T1"}]},
            {"type": "data_chart", "headline": "Chart", "bars": [{"label": "B1", "value": "90%", "pct": 90, "highlight": True}], "takeaway": "Fast"},
            {"type": "quote_thesis", "quote": "Ship deterministic decks.", "speaker": "Lead"},
            {"type": "closing_cta", "headline": "Done", "cta": "Visit"},
        ]
        spec = {"title": "All 10", "theme": "midnight-keynote", "dir": "rtl", "lang": "ar", "slides": slides}
        self.assertEqual(validate_spec(spec, self.themes), [])
        html_doc = build_deck_html(spec, self.themes, REPO_DIR)
        self.assertIn(f"{STAGE_W}px", html_doc)
        self.assertIn(f"{STAGE_H}px", html_doc)
        self.assertIn("presenter-drawer", html_doc)
        self.assertIn("overview-modal", html_doc)
        self.assertIn('data-widget="tabs"', html_doc)
        self.assertIn('data-widget="timeline"', html_doc)
        self.assertIn('data-widget="compare"', html_doc)
        self.assertIn("const IS_RTL = true;", html_doc)
        self.assertIn("@media print", html_doc)
        self.assertIn('data-reveal="1"', html_doc)
        self.assertIn("reveal-enabled", html_doc)

    def test_interactive_charts_bar_line_donut(self) -> None:
        spec = {
            "title": "Charts Test",
            "theme": "midnight-keynote",
            "slides": [
                {
                    "type": "data_chart",
                    "chart_type": "bar",
                    "headline": "Bar Datasets",
                    "datasets": [
                        {"label": "DS1", "bars": [{"label": "A", "value": "50%", "pct": 50, "highlight": True}]},
                        {"label": "DS2", "bars": [{"label": "A", "value": "80%", "pct": 80, "highlight": True}]},
                    ],
                    "takeaway": "Switchable",
                },
                {
                    "type": "data_chart",
                    "chart_type": "line",
                    "headline": "Trend Line",
                    "points": [{"x": "W1", "y": 20, "value": "20%"}, {"x": "W2", "y": 90, "value": "90%"}],
                    "takeaway": "Rising",
                },
                {
                    "type": "data_chart",
                    "chart_type": "donut",
                    "headline": "Donut Mix",
                    "segments": [
                        {"label": "Plan", "value": "60%", "pct": 60, "color": "#C2410C"},
                        {"label": "Ship", "value": "40%", "pct": 40, "color": "#1D4ED8"},
                    ],
                    "takeaway": "Balanced",
                },
            ],
        }
        self.assertEqual(validate_spec(spec, self.themes), [])
        html_doc = build_deck_html(spec, self.themes, REPO_DIR)
        self.assertIn("chart-ds-btn", html_doc)
        self.assertIn("data-datasets", html_doc)
        self.assertIn("line-chart-svg", html_doc)
        self.assertIn("line-path", html_doc)
        self.assertIn("line-area", html_doc)
        self.assertIn("donut-svg", html_doc)
        self.assertIn("donut-seg", html_doc)
        self.assertIn("data-seg-len", html_doc)
        self.assertIn("data-circ", html_doc)
        self.assertIn('class="chart-val" dir="ltr" data-kpi-target=', html_doc)
        self.assertIn('class="donut-center-val" dir="ltr" data-kpi-target=', html_doc)

    def test_web_chat_prompt_and_example_specs_cli(self) -> None:
        prompt_text = (REPO_DIR / "prompts" / "WEB_CHAT_PROMPT.md").read_text(encoding="utf-8")
        self.assertIn("BRAND IDENTITY ONBOARDING", prompt_text)
        self.assertIn("Export 16:9 PDF", prompt_text)
        self.assertIn("Presenter Mode", prompt_text)

        for name in ("en-ai-product-keynote.json", "ar-strategy-presentation.json"):
            path = REPO_DIR / "examples" / name
            proc = subprocess.run(
                [sys.executable, str(REPO_DIR / "scripts" / "build_deck.py"), "--spec", str(path), "--validate-only"],
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assertEqual(proc.returncode, 0, proc.stderr)
            self.assertIn("SPEC VALID", proc.stdout)


if __name__ == "__main__":
    unittest.main()
