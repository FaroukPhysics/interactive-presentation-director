# 10 Widescreen Interactive Slide Layouts & Schema

`interactive-presentation-director` builds **1920×1080 (`16:9`)** single-file interactive HTML presentations across **10 non-repeating layouts**, **3 animated SVG chart types**, and **Step-by-Step Click-to-Reveal pacing** (toggleable via `R` — always exported complete in PDF/PPTX).

---

## 1. Interactive Slide Layouts

| Layout `type` | Interactive Behavior in Browser | Required / Optional Fields |
| :--- | :--- | :--- |
| `kpi_grid` | Step-by-step reveal + count-up KPI animation | `headline`, `kpis`: list of `{value, label, note, icon}`, `takeaway`, `reveal` |
| `interactive_tabs` | Clickable tab switcher changing live content panel | `headline`, `subhead`, `tabs`: list of `{label, icon, title, metric, body, points}` |
| `process_timeline` | Clickable milestone stepper revealing phase detail card | `headline`, `steps`: list of `{step, label, title, badge, body, points}` |
| `comparison_split` | Step-by-step reveal + live focus toggle (`Both` / `Before` / `After`) | `headline`, `before_label`, `before_points`, `after_label`, `after_points`, `takeaway` |
| `data_chart` | Animated SVG charts + hover/click tooltips + dataset switcher | `headline`, `chart_type` (`bar` \| `line` \| `donut`), `bars`/`datasets`/`points`/`segments`, `takeaway` |

---

## 2. Animated SVG Charts (`data_chart`)

- **`chart_type: "bar"`** *(default)*: Supports `"bars"` or multi-view `"datasets": [{"label", "bars"}]` with live switching + hover/click `.chart-tooltip-bar`.
- **`chart_type: "line"`**: Animated SVG trend curve (`stroke-dashoffset`) with `"points": [{"x", "y", "value", "detail"}]`, gradient area fill, and interactive data nodes.
- **`chart_type: "donut"`**: Interactive SVG ring chart with `"segments": [{"label", "value", "pct", "color", "detail"}]`, live center readout, and clickable legend.

---

## 3. Visual & Editorial Slide Layouts

| Layout `type` | Visual Structure | Required / Optional Fields |
| :--- | :--- | :--- |
| `title_hero` | 55/45 widescreen hero + seamless 3D/SVG stage | `headline`, `kicker`, `icon`, `subhead`, `meta`, `image` / `svg`, `image_frame` |
| `split_visual` | 55/45 split + sequential reveal (`image_side`: `"right"` \| `"left"`) | `headline`, `icon`, `subhead`, `points` (`{icon, title, text}`), `image` / `svg` |
| `bento_grid` | 3 or 4 icon-anchored cards + sequential reveal | `headline`, `subhead`, `cards`: list of `{icon, tag, title, text}` |
| `quote_thesis` | Dramatic thesis quote card + attribution + optional visual | `quote`, `speaker`, `role`, `headline`, `image` / `svg` |
| `closing_cta` | Final action stage + clickable CTA pill + 3D visual | `headline`, `kicker`, `icon`, `body`, `cta`, `cta_url`, `image` / `svg`, `image_frame` |
