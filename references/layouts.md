# 10 Widescreen Interactive Slide Layouts & Schema

`interactive-presentation-director` builds **1920×1080 (`16:9`)** single-file interactive HTML presentations across **10 non-repeating layouts** (4 interactive + 6 visual/editorial) with **17 built-in crisp SVG icons**.

---

## 1. Interactive Slide Layouts

| Layout `type` | Interactive Behavior in Browser | Required / Optional Fields |
| :--- | :--- | :--- |
| `kpi_grid` | Count-up KPI animation on slide enter | `headline`, `kpis`: list of `{value, label, note, icon}`, `takeaway` |
| `interactive_tabs` | Clickable tab switcher changing live content panel | `headline`, `subhead`, `tabs`: list of `{label, icon, title, metric, body, points}` |
| `process_timeline` | Clickable milestone stepper revealing phase detail card | `headline`, `steps`: list of `{step, label, title, badge, body, points}` |
| `comparison_split` | Live focus toggle (`Both` / `Before` / `After`) | `headline`, `before_label`, `before_points`, `after_label`, `after_points`, `takeaway` |

---

## 2. Visual & Editorial Slide Layouts

| Layout `type` | Visual Structure | Required / Optional Fields |
| :--- | :--- | :--- |
| `title_hero` | 55/45 widescreen hero + seamless 3D/SVG stage | `headline`, `kicker`, `icon`, `subhead`, `meta`, `image` / `svg`, `image_frame` |
| `split_visual` | 55/45 split (`image_side`: `"right"` \| `"left"`) | `headline`, `icon`, `subhead`, `points` (`{icon, title, text}`), `image` / `svg` |
| `bento_grid` | 3 or 4 icon-anchored modern bento cards | `headline`, `subhead`, `cards`: list of `{icon, tag, title, text}` |
| `data_chart` | Animated horizontal comparison bars + insight panel | `headline`, `bars`: list of `{label, value, pct, highlight}`, `takeaway_title`, `takeaway` |
| `quote_thesis` | Dramatic thesis quote card + attribution + optional visual | `quote`, `speaker`, `role`, `headline`, `image` / `svg` |
| `closing_cta` | Final action stage + clickable CTA pill + 3D visual | `headline`, `kicker`, `icon`, `body`, `cta`, `cta_url`, `image` / `svg`, `image_frame` |

---

## 3. Presenter Mode & Deck JSON Schema

Every slide supports `"notes": "Speaker notes shown in Presenter Mode (P) and exported to PowerPoint Notes"`.

```json
{
  "title": "Presentation Title",
  "theme": "midnight-keynote",
  "dir": "ltr",
  "lang": "en",
  "handle": "@yourhandle",
  "website": "yourdomain.com",
  "pdf_filename": "presentation-16x9.pdf",
  "pptx_filename": "presentation-16x9.pptx",
  "slides": [
    {
      "type": "title_hero",
      "name": "cover",
      "kicker": "KEYNOTE 2026",
      "icon": "cpu",
      "headline": "Ship Deterministic AI Systems",
      "subhead": "From prompt experiments to verified production workflows.",
      "notes": "Welcome everyone — open with the reliability gap.",
      "image": "assets/hero-3d.jpg",
      "image_frame": false
    }
  ]
}
```
