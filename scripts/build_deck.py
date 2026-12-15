"""Interactive Presentation Director — Single-File 16:9 HTML + PDF + PPTX Compiler & WCAG QA Engine.

Builds self-contained interactive 1920x1080 HTML presentations featuring:
- 10 widescreen layouts (4 interactive + 6 visual/editorial) & 17 built-in SVG icons
- Native Arabic RTL / English LTR typography with automatic BiDi token isolation
- Brand Identity Onboarding (--brand / --init-brand) with WCAG contrast verification
- Keyboard nav (RTL-aware), Presenter Mode (P), Overview Grid (O), Fullscreen (F)
- Playwright 1920x1080 PNG export, 16:9 multi-page PDF, optional .pptx with Speaker Notes,
  contact-sheet.jpg, and strict mathematical WCAG / overflow / margin / overlap QA (--strict)
"""

from __future__ import annotations

import argparse
import base64
import copy
import html as html_lib
import json
import math
import re
import sys
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw
from playwright.sync_api import sync_playwright

try:
    from pypdf import PdfReader
except ImportError:  # pragma: no cover
    PdfReader = None  # type: ignore[assignment]

try:
    from pptx import Presentation
    from pptx.util import Inches
except ImportError:  # pragma: no cover
    Presentation = None  # type: ignore[assignment]
    Inches = None  # type: ignore[assignment]

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

REPO_DIR = Path(__file__).resolve().parent.parent
THEMES_PATH = REPO_DIR / "presets" / "themes.json"

STAGE_W = 1920
STAGE_H = 1080

VALID_LAYOUTS = {
    "title_hero",
    "kpi_grid",
    "interactive_tabs",
    "process_timeline",
    "comparison_split",
    "split_visual",
    "bento_grid",
    "data_chart",
    "quote_thesis",
    "closing_cta",
}

ICONS: dict[str, str] = {
    "rocket": '<path d="M4.5 16.5c-1.5 1.26-2 5-2 5s3.74-.5 5-2c.71-.84.7-2.13-.09-2.91a2.18 2.18 0 0 0-2.91-.09z"/><path d="M12 15l-3-3a22 22 0 0 1 2-3.95A12.88 12.88 0 0 1 22 2c0 2.72-.78 7.5-6 11a22.35 22.35 0 0 1-4 2z"/><path d="M9 12H4s.55-3.03 2-4c1.62-1.08 5 0 5 0"/><path d="M12 15v5s3.03-.55 4-2c1.08-1.62 0-5 0-5"/>',
    "shield": '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/>',
    "cpu": '<rect x="4" y="4" width="16" height="16" rx="2"/><rect x="9" y="9" width="6" height="6"/><path d="M9 1v3M15 1v3M9 20v3M15 20v3M20 9h3M20 14h3M1 9h3M1 14h3"/>',
    "layers": '<polygon points="12 2 2 7 12 12 22 7 12 2"/><polyline points="2 17 12 22 22 17"/><polyline points="2 12 12 17 22 12"/>',
    "sparkles": '<path d="m12 3-1.912 5.813a2 2 0 0 1-1.275 1.275L3 12l5.813 1.912a2 2 0 0 1 1.275 1.275L12 21l1.912-5.813a2 2 0 0 1 1.275-1.275L21 12l-5.813-1.912a2 2 0 0 1-1.275-1.275L12 3Z"/><path d="M5 3v4M19 17v4M3 5h4M17 19h4"/>',
    "alert": '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3Z"/><path d="M12 9v4"/><path d="M12 17h.01"/>',
    "check": '<circle cx="12" cy="12" r="10"/><path d="m9 12 2 2 4-4"/>',
    "target": '<circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="6"/><circle cx="12" cy="12" r="2"/>',
    "chart": '<path d="M3 3v18h18"/><path d="M18 17V9"/><path d="M13 17V5"/><path d="M8 17v-3"/>',
    "bolt": '<polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>',
    "globe": '<circle cx="12" cy="12" r="10"/><path d="M12 2a14.5 14.5 0 0 0 0 20 14.5 14.5 0 0 0 0-20"/><path d="M2 12h20"/>',
    "code": '<polyline points="16 18 22 12 16 6"/><polyline points="8 6 2 12 8 18"/>',
    "wand": '<path d="M15 4V2M15 16v-2M8 9h2M20 9h2M17.8 11.8 19 13M17.8 6.2 19 5M3 21l9-9M12.2 6.2 11 5"/>',
    "pdf": '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><path d="M9 15h6"/><path d="M9 11h3"/>',
    "eye": '<path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/>',
    "ruler": '<path d="M21.3 15.3a2.4 2.4 0 0 1 0 3.4l-2.6 2.6a2.4 2.4 0 0 1-3.4 0L2.7 8.7a2.41 2.41 0 0 1 0-3.4l2.6-2.6a2.41 2.41 0 0 1 3.4 0Z"/><path d="m14.5 12.5 2-2"/><path d="m11.5 9.5 2-2"/><path d="m8.5 6.5 2-2"/><path d="m17.5 15.5 2-2"/>',
    "layout": '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18"/><path d="M9 21V9"/>',
}


def render_icon_svg(name: str, cls: str = "ui-icon") -> str:
    body = ICONS.get(str(name or "").strip().lower())
    if not body:
        return ""
    return (
        f'<svg class="{html_lib.escape(cls)}" viewBox="0 0 24 24" fill="none" '
        f'stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'
        f"{body}</svg>"
    )


# --- Color & Contrast Math ---

def hex_to_rgb(hx: str) -> tuple[int, int, int]:
    s = hx.strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if len(s) != 6:
        raise ValueError(f"Invalid hex color: {hx!r}")
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def srgb_to_lin(c: float) -> float:
    c /= 255.0
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def rel_lum(rgb: tuple[int, int, int]) -> float:
    return 0.2126 * srgb_to_lin(rgb[0]) + 0.7152 * srgb_to_lin(rgb[1]) + 0.0722 * srgb_to_lin(rgb[2])


def contrast_ratio(fg: tuple[int, int, int], bg: tuple[int, int, int]) -> float:
    l1, l2 = rel_lum(fg), rel_lum(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 2)


def rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    return "#{:02X}{:02X}{:02X}".format(*[max(0, min(255, int(round(c)))) for c in rgb])


def is_dark_hex(hx: str) -> bool:
    return rel_lum(hex_to_rgb(hx)) < 0.32


def pick_best_ink(bg_hex: str) -> str:
    bg = hex_to_rgb(bg_hex)
    dark_cr = contrast_ratio((15, 23, 42), bg)
    light_cr = contrast_ratio((255, 255, 255), bg)
    return "#0F172A" if dark_cr >= light_cr else "#FFFFFF"


# --- Brand, Helpers & Validation ---

def resolve_brand_asset(path_str: str, brand_base_dir: Path | None) -> str:
    if not path_str or path_str.startswith(("data:", "http://", "https://")):
        return path_str
    p = Path(path_str)
    if not p.is_absolute() and brand_base_dir is not None:
        return str((brand_base_dir / p).resolve())
    return path_str


def apply_brand_profile(
    spec: dict[str, Any],
    brand: dict[str, Any],
    brand_base_dir: Path | None = None,
) -> dict[str, Any]:
    """Merge brand-profile.json defaults into a presentation spec without overriding explicit choices."""
    merged = copy.deepcopy(spec)
    for key in ("handle", "website", "dir", "lang", "theme"):
        if not merged.get(key) and brand.get(key):
            merged[key] = brand[key]

    for logo_key in ("logo", "logo_dark_ground", "logo_light_ground"):
        if not merged.get(logo_key) and brand.get(logo_key):
            merged[logo_key] = resolve_brand_asset(str(brand[logo_key]), brand_base_dir)

    custom_pal = brand.get("custom_palette")
    if isinstance(custom_pal, dict):
        slides = merged.get("slides")
        if isinstance(slides, list):
            for sl in slides:
                if not isinstance(sl, dict):
                    continue
                for c_key in ("bg", "ink", "muted", "accent", "card_bg", "card_ink", "border"):
                    if not sl.get(c_key) and custom_pal.get(c_key):
                        sl[c_key] = custom_pal[c_key]
    return merged


def init_brand_profile(out_path: Path) -> Path:
    starter = {
        "brand_name": "Your Brand Name",
        "handle": "@yourhandle",
        "website": "yourdomain.com",
        "logo": "",
        "dir": "ltr",
        "lang": "en",
        "theme": "midnight-keynote",
        "voice_tone": "Sharp, executive, practical",
        "audience": "Founders, educators, and builders",
        "custom_palette": {
            "bg": "#090D16",
            "ink": "#F8FAFC",
            "muted": "#CBD5E1",
            "accent": "#38BDF8",
            "card_bg": "#131C2E",
            "card_ink": "#F8FAFC",
            "border": "#334155",
        },
    }
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(starter, ensure_ascii=False, indent=2), encoding="utf-8")
    return out_path


def load_themes(themes_path: Path = THEMES_PATH) -> dict[str, Any]:
    return json.loads(themes_path.read_text(encoding="utf-8"))


def resolve_slide_palette(slide: dict[str, Any], idx: int, theme: dict[str, Any]) -> dict[str, str]:
    cycle = theme["palette_cycle"]
    base = dict(cycle[idx % len(cycle)])
    if slide.get("palette_name"):
        for item in cycle:
            if item.get("name") == slide["palette_name"]:
                base = dict(item)
                break
    for k in ("bg", "ink", "muted", "accent", "card_bg", "card_ink", "border"):
        if slide.get(k):
            base[k] = slide[k]
    return base


def validate_spec(spec: dict[str, Any], themes: dict[str, Any]) -> list[str]:
    errors: list[str] = []
    if not isinstance(spec, dict):
        return ["Spec root must be a JSON object."]

    theme_key = spec.get("theme") or "midnight-keynote"
    if theme_key not in themes:
        errors.append(f"Unknown theme {theme_key!r}. Available: {', '.join(themes)}")
        return errors

    theme = themes[theme_key]
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append("Spec must contain a non-empty 'slides' array.")
        return errors

    for i, sl in enumerate(slides):
        if not isinstance(sl, dict):
            errors.append(f"Slide {i + 1}: must be an object.")
            continue
        stype = sl.get("type", "title_hero" if i == 0 else ("closing_cta" if i == len(slides) - 1 else "bento_grid"))
        if stype not in VALID_LAYOUTS:
            errors.append(f"Slide {i + 1}: unknown layout {stype!r}.")
        if not sl.get("headline") and not sl.get("quote"):
            errors.append(f"Slide {i + 1} ({stype}): missing 'headline' (or 'quote').")

        try:
            pal = resolve_slide_palette(sl, i, theme)
            bg_rgb = hex_to_rgb(pal["bg"])
            ink_rgb = hex_to_rgb(pal["ink"])
            muted_rgb = hex_to_rgb(pal["muted"])
            card_bg_rgb = hex_to_rgb(pal["card_bg"])
            card_ink_rgb = hex_to_rgb(pal["card_ink"])

            for label, fg_c, bg_c in (
                ("ink/bg", ink_rgb, bg_rgb),
                ("muted/bg", muted_rgb, bg_rgb),
                ("card_ink/card_bg", card_ink_rgb, card_bg_rgb),
            ):
                cr = contrast_ratio(fg_c, bg_c)
                if cr < 4.5:
                    errors.append(f"Slide {i + 1}: palette {label} contrast {cr}:1 < 4.5:1.")
        except ValueError as exc:
            errors.append(f"Slide {i + 1}: {exc}")

    return errors


def file_to_data_uri(path_str: str, base_dir: Path | None = None) -> str:
    if not path_str:
        return ""
    if path_str.startswith(("data:", "http://", "https://")):
        return path_str
    p = Path(path_str)
    if not p.is_absolute() and base_dir is not None:
        p = (base_dir / p).resolve()
    if not p.exists():
        return ""
    ext = p.suffix.lower().lstrip(".")
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else ("image/svg+xml" if ext == "svg" else "image/png")
    b64 = base64.b64encode(p.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{b64}"


def format_bidi_text(text: str, is_rtl: bool) -> str:
    """Escape HTML and isolate mixed LTR ratios, metrics, currencies, handles, and versions inside RTL prose."""
    escaped = html_lib.escape(str(text)).replace("\n", "<br>")
    if not is_rtl:
        return escaped
    return re.sub(
        r"(\d+(?:\.\d+)?:\d+(?:\.\d+)?|[+\-]\d+(?:[.,]\d+)?(?:\s*(?:LUFS|dB|%|px|ms|x))?|\$\d[\d.,]*|\d+(?:\.\d+)?[x×](?:\d+)?|\d+(?:\.\d+)?%|v\d+(?:\.\d+)?|@[A-Za-z0-9_.]+)",
        r'<span dir="ltr" class="bidi-ltr">\1</span>',
        escaped,
    )


def slugify_name(name: str, fallback: str) -> str:
    cleaned = re.sub(r"[^a-zA-Z0-9\u0600-\u06FF_-]+", "-", str(name or "").strip()).strip("-")
    return cleaned[:48] or fallback


# --- Slide Content Rendering ---

def render_media(slide: dict[str, Any], base_dir: Path | None) -> str:
    if slide.get("svg"):
        return f'<div class="svg-stage">{slide["svg"]}</div>'
    src = file_to_data_uri(slide.get("image", ""), base_dir)
    if src:
        seamless = (slide.get("image_frame") is False) or bool(slide.get("seamless"))
        fit = slide.get("image_fit", "cover" if not seamless else "contain")
        cls = f"stage-img fit-{fit}" + (" is-seamless" if seamless else "")
        return f'<img class="{cls}" src="{src}" alt="">'
    return ""


def render_slide_inner(
    slide: dict[str, Any],
    idx: int,
    total: int,
    theme: dict[str, Any],
    pal: dict[str, str],
    spec: dict[str, Any],
    base_dir: Path | None,
) -> str:
    is_rtl = spec.get("dir", theme.get("default_dir", "ltr")) == "rtl"
    stype = slide.get("type", "title_hero" if idx == 0 else ("closing_cta" if idx == total - 1 else "bento_grid"))

    handle = html_lib.escape(spec.get("handle", "@presenter"))
    website = html_lib.escape(spec.get("website", ""))
    deck_title = html_lib.escape(spec.get("title", "Presentation"))

    logo_path = (
        spec.get("logo_dark_ground") or theme.get("logo_dark_ground")
        if is_dark_hex(pal["bg"])
        else spec.get("logo_light_ground") or theme.get("logo_light_ground")
    )
    logo_uri = file_to_data_uri(spec.get("logo") or logo_path or "", base_dir)
    logo_html = f'<img class="brand-logo" src="{logo_uri}" alt="">' if logo_uri else ""

    headline = format_bidi_text(slide.get("headline", ""), is_rtl)
    subhead = format_bidi_text(slide.get("subhead", ""), is_rtl) if slide.get("subhead") else ""
    body = format_bidi_text(slide.get("body", ""), is_rtl) if slide.get("body") else ""
    kicker = format_bidi_text(slide.get("kicker", ""), is_rtl) if slide.get("kicker") else ""
    icon_svg = render_icon_svg(slide.get("icon", ""), "icon-svg") if slide.get("icon") else ""
    icon_badge = f'<span class="icon-badge">{icon_svg}</span>' if icon_svg else ""
    media_html = render_media(slide, base_dir)

    def rev_attr(step_num: int) -> str:
        return f' data-reveal="{step_num}"' if slide.get("reveal", True) else ""

    def header_block(h_tag: str = "h2", cls: str = "slide-h2") -> str:
        meta_row = ""
        if icon_badge and kicker:
            meta_row = f'<div class="meta-row">{icon_badge}<span class="kicker-pill">{kicker}</span></div>'
        elif kicker:
            meta_row = f'<span class="kicker-pill">{kicker}</span>'
        elif icon_badge:
            meta_row = f'<div class="meta-row">{icon_badge}</div>'
        sub = f'<p class="slide-sub">{subhead}</p>' if subhead else ""
        return f'<div class="slide-head-block">{meta_row}<{h_tag} class="{cls}">{headline}</{h_tag}>{sub}</div>'

    content_html = ""

    if stype == "title_hero":
        meta_txt = format_bidi_text(slide.get("meta", website or handle), is_rtl)
        vis_side = (
            f'<div class="hero-media-col">{media_html}</div>'
            if media_html
            else '<div class="hero-media-col"><div class="hero-orb-card"><div class="orb-ring"></div><div class="orb-core"></div></div></div>'
        )
        content_html = f"""
          <div class="layout-hero">
            <div class="hero-text-col">
              {header_block("h1", "hero-title")}
              {f'<div class="hero-meta-chip">{meta_txt}</div>' if meta_txt else ''}
            </div>
            {vis_side}
          </div>
        """

    elif stype == "kpi_grid":
        kpis = slide.get("kpis", [])
        cards = []
        for ki, k in enumerate(kpis):
            k_icon = render_icon_svg(k.get("icon", "chart"), "kpi-icon-svg")
            raw_val = str(k.get("value", "0"))
            val_esc = format_bidi_text(raw_val, is_rtl)
            lbl = format_bidi_text(k.get("label", ""), is_rtl)
            note = format_bidi_text(k.get("note", ""), is_rtl) if k.get("note") else ""
            cards.append(
                f'<div class="kpi-card"{rev_attr(ki + 1)}>'
                f'<div class="kpi-card-top"><span class="icon-badge sm">{k_icon}</span>'
                f'{f"<span class=\"kpi-note\">{note}</span>" if note else ""}</div>'
                f'<div class="kpi-value" dir="ltr" data-kpi-target="{html_lib.escape(raw_val)}">{val_esc}</div>'
                f'<div class="kpi-label">{lbl}</div>'
                f'</div>'
            )
        takeaway = format_bidi_text(slide.get("takeaway", body), is_rtl) if (slide.get("takeaway") or body) else ""
        content_html = f"""
          <div class="layout-col">
            {header_block()}
            <div class="kpi-grid cols-{min(4, max(1, len(kpis)))}">{"".join(cards)}</div>
            {f'<div class="insight-banner"{rev_attr(len(kpis) + 1)}>{takeaway}</div>' if takeaway else ''}
          </div>
        """

    elif stype == "interactive_tabs":
        tabs = slide.get("tabs", [])
        btns_html = []
        panels_html = []
        for ti, t in enumerate(tabs):
            active_cls = " is-active" if ti == 0 else ""
            t_icon = render_icon_svg(t.get("icon", "layers"), "tab-btn-svg")
            t_lbl = format_bidi_text(t.get("label", f"Tab {ti + 1}"), is_rtl)
            t_title = format_bidi_text(t.get("title", t.get("label", "")), is_rtl)
            t_metric = format_bidi_text(t.get("metric", ""), is_rtl) if t.get("metric") else ""
            t_body = format_bidi_text(t.get("body", ""), is_rtl) if t.get("body") else ""
            pts = "".join(
                f'<li><span class="pt-dot"></span><span>{format_bidi_text(pt, is_rtl)}</span></li>'
                for pt in t.get("points", [])
            )
            btns_html.append(
                f'<button type="button" class="tab-btn{active_cls}" data-tab-idx="{ti}">'
                f'{t_icon}<span>{t_lbl}</span></button>'
            )
            panels_html.append(
                f'<div class="tab-panel{active_cls}" data-tab-idx="{ti}">'
                f'<div class="tab-panel-head"><h3>{t_title}</h3>'
                f'{f"<span class=\"tab-metric-pill\" dir=\"ltr\">{t_metric}</span>" if t_metric else ""}</div>'
                f'{f"<p class=\"tab-panel-body\">{t_body}</p>" if t_body else ""}'
                f'{f"<ul class=\"panel-list\">{pts}</ul>" if pts else ""}'
                f'</div>'
            )
        content_html = f"""
          <div class="layout-col interactive-widget" data-widget="tabs">
            {header_block()}
            <div class="tab-btn-bar">{"".join(btns_html)}</div>
            <div class="tab-panels-wrap">{"".join(panels_html)}</div>
          </div>
        """

    elif stype == "process_timeline":
        steps = slide.get("steps", [])
        nodes_html = []
        details_html = []
        for si, st in enumerate(steps):
            active_cls = " is-active" if si == 0 else ""
            num = html_lib.escape(str(st.get("step", f"0{si + 1}")))
            s_lbl = format_bidi_text(st.get("label", f"Step {si + 1}"), is_rtl)
            s_title = format_bidi_text(st.get("title", s_lbl), is_rtl)
            s_badge = format_bidi_text(st.get("badge", ""), is_rtl) if st.get("badge") else ""
            s_body = format_bidi_text(st.get("body", ""), is_rtl) if st.get("body") else ""
            pts = "".join(
                f'<li><span class="pt-dot"></span><span>{format_bidi_text(pt, is_rtl)}</span></li>'
                for pt in st.get("points", [])
            )
            nodes_html.append(
                f'<button type="button" class="tl-node{active_cls}" data-tl-idx="{si}">'
                f'<span class="tl-dot" dir="ltr">{num}</span>'
                f'<span class="tl-node-lbl">{s_lbl}</span></button>'
            )
            details_html.append(
                f'<div class="tl-detail-panel{active_cls}" data-tl-idx="{si}">'
                f'<div class="tab-panel-head"><h3>{s_title}</h3>'
                f'{f"<span class=\"tab-metric-pill\">{s_badge}</span>" if s_badge else ""}</div>'
                f'{f"<p class=\"tab-panel-body\">{s_body}</p>" if s_body else ""}'
                f'{f"<ul class=\"panel-list\">{pts}</ul>" if pts else ""}'
                f'</div>'
            )
        content_html = f"""
          <div class="layout-col interactive-widget" data-widget="timeline">
            {header_block()}
            <div class="tl-rail">{"".join(nodes_html)}</div>
            <div class="tl-details-wrap">{"".join(details_html)}</div>
          </div>
        """

    elif stype == "comparison_split":
        b_lbl = format_bidi_text(slide.get("before_label", "قبل" if is_rtl else "Before"), is_rtl)
        a_lbl = format_bidi_text(slide.get("after_label", "بعد" if is_rtl else "After"), is_rtl)
        b_pts = "".join(
            f'<li><span class="cmp-mark no">✕</span><span>{format_bidi_text(p, is_rtl)}</span></li>'
            for p in slide.get("before_points", [])
        )
        a_pts = "".join(
            f'<li><span class="cmp-mark ok">✓</span><span>{format_bidi_text(p, is_rtl)}</span></li>'
            for p in slide.get("after_points", [])
        )
        t_both = "عرض الكل" if is_rtl else "Compare Both"
        t_bef = slide.get("before_label", "قبل" if is_rtl else "Before")
        t_aft = slide.get("after_label", "بعد" if is_rtl else "After")
        takeaway = format_bidi_text(slide.get("takeaway", body), is_rtl) if (slide.get("takeaway") or body) else ""
        content_html = f"""
          <div class="layout-col interactive-widget" data-widget="compare">
            <div class="comp-top-bar">
              {header_block()}
              <div class="comp-toggle-bar" data-interactive="true">
                <button type="button" class="comp-toggle-btn is-active" data-interactive="true" data-comp-mode="both">{html_lib.escape(t_both)}</button>
                <button type="button" class="comp-toggle-btn" data-interactive="true" data-comp-mode="before">{html_lib.escape(str(t_bef))}</button>
                <button type="button" class="comp-toggle-btn" data-interactive="true" data-comp-mode="after">{html_lib.escape(str(t_aft))}</button>
              </div>
            </div>
            <div class="comp-grid mode-both">
              <div class="comp-card comp-before"{rev_attr(1)}>
                <div class="comp-badge bad">✕ {b_lbl}</div>
                <ul class="comp-list">{b_pts}</ul>
              </div>
              <div class="comp-card comp-after"{rev_attr(2)}>
                <div class="comp-badge good">✓ {a_lbl}</div>
                <ul class="comp-list">{a_pts}</ul>
              </div>
            </div>
            {f'<div class="insight-banner"{rev_attr(3)}>{takeaway}</div>' if takeaway else ''}
          </div>
        """

    elif stype == "split_visual":
        side = slide.get("image_side", "right")
        pts_html = []
        for pi, p in enumerate(slide.get("points", [])):
            p_icon = render_icon_svg(p.get("icon", "check"), "pt-icon-svg")
            p_title = format_bidi_text(p.get("title", ""), is_rtl)
            p_txt = format_bidi_text(p.get("text", ""), is_rtl)
            pts_html.append(
                f'<div class="split-pt-card"{rev_attr(pi + 1)}>'
                f'<span class="icon-badge sm">{p_icon}</span>'
                f'<div><div class="split-pt-title">{p_title}</div>'
                f'{f"<div class=\"split-pt-text\">{p_txt}</div>" if p_txt else ""}</div>'
                f'</div>'
            )
        copy_col = f"""
          <div class="split-copy-col">
            {header_block()}
            <div class="split-pts-stack">{"".join(pts_html)}</div>
            {f'<p class="slide-body">{body}</p>' if body and not pts_html else ''}
          </div>
        """
        media_col = f'<div class="split-media-col">{media_html}</div>'
        content_html = f'<div class="layout-split side-{html_lib.escape(side)}">{copy_col}{media_col}</div>'

    elif stype == "bento_grid":
        cards = slide.get("cards", [])
        bento_items = []
        for ci, c in enumerate(cards):
            c_icon = render_icon_svg(c.get("icon", "sparkles"), "kpi-icon-svg")
            c_tag = format_bidi_text(c.get("tag", ""), is_rtl) if c.get("tag") else ""
            c_title = format_bidi_text(c.get("title", ""), is_rtl)
            c_txt = format_bidi_text(c.get("text", ""), is_rtl)
            bento_items.append(
                f'<div class="bento-card"{rev_attr(ci + 1)}>'
                f'<div class="bento-top"><span class="icon-badge sm">{c_icon}</span>'
                f'{f"<span class=\"bento-tag\">{c_tag}</span>" if c_tag else ""}</div>'
                f'<h3 class="bento-title">{c_title}</h3>'
                f'<p class="bento-text">{c_txt}</p>'
                f'</div>'
            )
        cols = 2 if len(cards) == 4 else min(3, max(1, len(cards)))
        content_html = f"""
          <div class="layout-col">
            {header_block()}
            <div class="bento-grid cols-{cols}">{"".join(bento_items)}</div>
          </div>
        """

    elif stype == "data_chart":
        chart_type = slide.get("chart_type", "bar")
        default_tip = slide.get(
            "default_tip",
            "مرّر المؤشر أو اضغط على أي عنصر لعرض التفاصيل" if is_rtl else "Hover or click any data item to inspect details",
        )
        chart_inner = ""

        if chart_type == "line":
            pts = slide.get("points", [])
            max_y = float(slide.get("max_y") or max([float(p.get("y", 0)) for p in pts] + [100]))
            min_y = float(slide.get("min_y") or 0)
            span_y = max(1e-6, max_y - min_y)
            vw, vh = 860, 380
            pad_l, pad_r, pad_t, pad_b = 70, 34, 34, 58
            pw, ph = vw - pad_l - pad_r, vh - pad_t - pad_b

            grid_lines = []
            for gi in range(5):
                frac = gi / 4.0
                gy = pad_t + ph * (1.0 - frac)
                g_val = int(round(min_y + span_y * frac))
                grid_lines.append(
                    f'<line x1="{pad_l}" y1="{gy:.1f}" x2="{vw - pad_r}" y2="{gy:.1f}" '
                    f'stroke="var(--s-border)" stroke-opacity="0.45" stroke-width="2" stroke-dasharray="6 6"/>'
                    f'<text x="{pad_l - 12}" y="{gy + 6:.1f}" text-anchor="end" fill="currentColor" '
                    f'font-family="JetBrains Mono,monospace" font-size="18" font-weight="700">{g_val}</text>'
                )

            coords: list[tuple[float, float, dict[str, Any]]] = []
            n_pts = max(1, len(pts))
            for pi, pt in enumerate(pts):
                px = pad_l + (pw * pi / max(1, n_pts - 1)) if n_pts > 1 else pad_l + pw / 2
                py = pad_t + ph * (1.0 - ((float(pt.get("y", 0)) - min_y) / span_y))
                coords.append((px, py, pt))

            poly_pts = " ".join(f"{cx:.1f},{cy:.1f}" for cx, cy, _ in coords)
            area_pts = (
                f"{coords[0][0]:.1f},{pad_t + ph:.1f} {poly_pts} {coords[-1][0]:.1f},{pad_t + ph:.1f}"
                if coords
                else ""
            )
            path_len = 0.0
            for ci in range(1, len(coords)):
                dx = coords[ci][0] - coords[ci - 1][0]
                dy = coords[ci][1] - coords[ci - 1][1]
                path_len += math.hypot(dx, dy)
            path_len = max(100.0, path_len + 40.0)

            x_labels = []
            dots_html = []
            for pi, (cx, cy, pt) in enumerate(coords):
                x_lbl = html_lib.escape(str(pt.get("x", f"P{pi + 1}")))
                val_txt = html_lib.escape(str(pt.get("value", pt.get("y", ""))))
                det_txt = html_lib.escape(str(pt.get("detail", f"{x_lbl}: {val_txt}")))
                x_labels.append(
                    f'<text x="{cx:.1f}" y="{vh - 18}" text-anchor="middle" fill="currentColor" '
                    f'font-family="JetBrains Mono,monospace" font-size="19" font-weight="700">{x_lbl}</text>'
                )
                dots_html.append(
                    f'<circle class="line-dot-halo" data-dot-idx="{pi}" cx="{cx:.1f}" cy="{cy:.1f}" r="16" fill="var(--s-accent)" opacity="0.22"/>'
                    f'<circle class="line-dot" data-dot-idx="{pi}" data-interactive="true" cx="{cx:.1f}" cy="{cy:.1f}" r="9" '
                    f'fill="var(--s-accent)" stroke="var(--s-card-bg)" stroke-width="3" '
                    f'data-label="{x_lbl}" data-value="{val_txt}" data-detail="{det_txt}"/>'
                )

            grad_id = f"lineGrad_{idx}"
            chart_inner = f"""
              <div class="line-chart-wrap" data-interactive="true">
                <svg direction="ltr" viewBox="0 0 {vw} {vh}" class="line-chart-svg" style="color:var(--s-card-ink);">
                  <defs>
                    <linearGradient id="{grad_id}" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="0%" stop-color="var(--s-accent)" stop-opacity="0.34"/>
                      <stop offset="100%" stop-color="var(--s-accent)" stop-opacity="0.02"/>
                    </linearGradient>
                  </defs>
                  {"".join(grid_lines)}
                  {f'<polygon class="line-area" points="{area_pts}" fill="url(#{grad_id})"/>' if area_pts else ''}
                  {f'<polyline class="line-path" data-line-len="{path_len:.1f}" style="stroke-dasharray:{path_len:.1f};" points="{poly_pts}" fill="none" stroke="var(--s-accent)" stroke-width="6" stroke-linecap="round" stroke-linejoin="round"/>' if poly_pts else ''}
                  {"".join(x_labels)}
                  {"".join(dots_html)}
                </svg>
              </div>
              <div class="chart-tooltip-bar" data-default-tip="{html_lib.escape(default_tip)}">{html_lib.escape(default_tip)}</div>
            """

        elif chart_type == "donut":
            segments = slide.get("segments", [])
            fallback_colors = ["#C2410C", "#1D4ED8", "#047857", "#B45309", "#7C3AED"]
            r = 114.0
            circ = 2.0 * math.pi * r
            offset = 0.0
            circles = []
            legend_items = []
            first_seg = segments[0] if segments else {"value": "100%", "label": ""}

            for si, seg in enumerate(segments):
                pct = max(1.0, float(seg.get("pct", 25)))
                seg_len = circ * (pct / 100.0)
                col = html_lib.escape(str(seg.get("color") or fallback_colors[si % len(fallback_colors)]))
                s_lbl = str(seg.get("label", f"Item {si + 1}"))
                s_val = str(seg.get("value", f"{int(round(pct))}%"))
                s_det = str(seg.get("detail", f"{s_lbl} — {s_val}"))
                active_cls = " is-active" if si == 0 else ""

                circles.append(
                    f'<circle class="donut-seg{active_cls}" data-interactive="true" data-seg-idx="{si}" '
                    f'data-seg-len="{seg_len:.2f}" data-circ="{circ:.2f}" '
                    f'cx="170" cy="170" r="{r:.0f}" fill="none" stroke="{col}" stroke-width="38" '
                    f'stroke-dasharray="{seg_len:.2f} {circ:.2f}" stroke-dashoffset="{-offset:.2f}" '
                    f'transform="rotate(-90 170 170)" '
                    f'data-label="{html_lib.escape(s_lbl)}" data-value="{html_lib.escape(s_val)}" '
                    f'data-detail="{html_lib.escape(s_det)}"/>'
                )
                legend_items.append(
                    f'<button type="button" class="donut-leg-item{active_cls}" data-interactive="true" data-seg-idx="{si}" '
                    f'data-label="{html_lib.escape(s_lbl)}" data-value="{html_lib.escape(s_val)}" '
                    f'data-detail="{html_lib.escape(s_det)}">'
                    f'<span class="donut-swatch" style="background:{col};"></span>'
                    f'<span class="donut-leg-lbl">{format_bidi_text(s_lbl, is_rtl)}</span>'
                    f'<span class="donut-leg-val" dir="ltr">{format_bidi_text(s_val, is_rtl)}</span>'
                    f'</button>'
                )
                offset += seg_len

            first_val_esc = html_lib.escape(str(first_seg.get("value", "")))
            chart_inner = f"""
              <div class="donut-layout" data-widget="donut">
                <div class="donut-ring-wrap">
                  <svg direction="ltr" viewBox="0 0 340 340" class="donut-svg">
                    <circle cx="170" cy="170" r="{r:.0f}" fill="none" stroke="var(--s-border)" stroke-width="38" opacity="0.28"/>
                    {"".join(circles)}
                  </svg>
                  <div class="donut-center">
                    <div class="donut-center-val" dir="ltr" data-kpi-target="{first_val_esc}">{first_val_esc}</div>
                    <div class="donut-center-lbl">{format_bidi_text(first_seg.get('label', ''), is_rtl)}</div>
                  </div>
                </div>
                <div class="donut-legend">{"".join(legend_items)}</div>
              </div>
              <div class="chart-tooltip-bar" data-default-tip="{html_lib.escape(default_tip)}">{html_lib.escape(default_tip)}</div>
            """

        else:
            datasets = slide.get("datasets", [])
            ds_btns_html = ""
            ds_attr = ""
            if datasets:
                bars = datasets[0].get("bars", [])
                ds_btns = []
                for di, ds in enumerate(datasets):
                    d_cls = " is-active" if di == 0 else ""
                    ds_btns.append(
                        f'<button type="button" class="chart-ds-btn{d_cls}" data-interactive="true" data-ds-idx="{di}">'
                        f'{format_bidi_text(ds.get("label", f"Dataset {di + 1}"), is_rtl)}</button>'
                    )
                ds_btns_html = f'<div class="chart-ds-bar" data-interactive="true">{"".join(ds_btns)}</div>'
                ds_attr = f' data-datasets="{html_lib.escape(json.dumps(datasets, ensure_ascii=False))}"'
            else:
                bars = slide.get("bars", [])

            bar_rows = []
            for b in bars:
                pct = max(6, min(100, int(b.get("pct", 50))))
                hi_cls = " is-hi" if b.get("highlight") else ""
                b_lbl = format_bidi_text(b.get("label", ""), is_rtl)
                raw_b_val = str(b.get("value", f"{pct}%"))
                b_val = format_bidi_text(raw_b_val, is_rtl)
                b_det = html_lib.escape(str(b.get("detail", f"{b.get('label', '')}: {raw_b_val}")))
                bar_rows.append(
                    f'<div class="chart-row{hi_cls}" data-interactive="true" data-detail="{b_det}">'
                    f'<div class="chart-row-meta"><span class="chart-lbl">{b_lbl}</span>'
                    f'<span class="chart-val" dir="ltr" data-kpi-target="{html_lib.escape(raw_b_val)}">{b_val}</span></div>'
                    f'<div class="chart-track"><div class="chart-fill" data-bar-pct="{pct}" style="width:{pct}%;"></div></div>'
                    f'</div>'
                )
            chart_inner = f"""
              {ds_btns_html}
              <div class="chart-bars-list"{ds_attr}>{"".join(bar_rows)}</div>
              <div class="chart-tooltip-bar" data-default-tip="{html_lib.escape(default_tip)}">{html_lib.escape(default_tip)}</div>
            """

        t_title = format_bidi_text(slide.get("takeaway_title", "Key Insight" if not is_rtl else "الخلاصة"), is_rtl)
        t_body = format_bidi_text(slide.get("takeaway", body), is_rtl)
        content_html = f"""
          <div class="layout-col">
            {header_block()}
            <div class="chart-split">
              <div class="chart-card"{rev_attr(1)}>{chart_inner}</div>
              <div class="chart-insight-card"{rev_attr(2)}>
                <div class="icon-badge">{render_icon_svg(slide.get("icon", "chart"), "icon-svg")}</div>
                <h3>{t_title}</h3>
                <p>{t_body}</p>
              </div>
            </div>
          </div>
        """

    elif stype == "quote_thesis":
        quote = format_bidi_text(slide.get("quote", slide.get("headline", "")), is_rtl)
        speaker = format_bidi_text(slide.get("speaker", ""), is_rtl) if slide.get("speaker") else ""
        role = format_bidi_text(slide.get("role", ""), is_rtl) if slide.get("role") else ""
        content_html = f"""
          <div class="layout-quote">
            <div class="quote-box">
              <div class="quote-mark">“</div>
              <blockquote class="quote-main">{quote}</blockquote>
              <div class="quote-attr">
                {f'<span class="quote-speaker">{speaker}</span>' if speaker else ''}
                {f'<span class="quote-role">{role}</span>' if role else ''}
              </div>
            </div>
            {f'<div class="quote-media">{media_html}</div>' if media_html else ''}
          </div>
        """

    elif stype == "closing_cta":
        cta = format_bidi_text(slide.get("cta", website or handle), is_rtl)
        cta_url = html_lib.escape(slide.get("cta_url", ""))
        cta_el = (
            f'<a class="cta-pill-btn" href="{cta_url}" target="_blank" rel="noopener">{cta}</a>'
            if cta_url
            else f'<div class="cta-pill-btn">{cta}</div>'
        )
        vis_side = (
            f'<div class="hero-media-col">{media_html}</div>'
            if media_html
            else '<div class="hero-media-col"><div class="hero-orb-card"><div class="orb-ring"></div><div class="orb-core"></div></div></div>'
        )
        content_html = f"""
          <div class="layout-hero">
            <div class="hero-text-col">
              {header_block("h2", "cta-title")}
              {f'<p class="cta-body">{body}</p>' if body else ''}
              {cta_el}
            </div>
            {vis_side}
          </div>
        """

    pct = ((idx + 1) / max(1, total)) * 100.0
    slide_name = slugify_name(slide.get("name", stype), f"slide-{idx + 1}")
    notes_attr = html_lib.escape(str(slide.get("notes", "")))
    title_attr = html_lib.escape(str(slide.get("headline", slide.get("quote", f"Slide {idx + 1}"))))
    accent_ink = pick_best_ink(pal["accent"])
    style_vars = (
        f"--s-bg:{pal['bg']};--s-ink:{pal['ink']};--s-muted:{pal['muted']};"
        f"--s-accent:{pal['accent']};--s-accent-ink:{accent_ink};"
        f"--s-card-bg:{pal['card_bg']};--s-card-ink:{pal['card_ink']};--s-border:{pal['border']};"
    )
    active_cls = " is-active" if idx == 0 else ""

    return f"""
      <section class="slide style-{theme.get('card_style', 'neo-editorial')}{active_cls}"
               data-idx="{idx}" data-name="{slide_name}" data-title="{title_attr}" data-notes="{notes_attr}"
               style="{style_vars}">
        <div class="slide-progress-track"><div class="slide-progress-fill" style="width:{pct:.1f}%;"></div></div>
        <div class="slide-safe">
          <header class="slide-top">
            <div class="top-brand">{logo_html}<span class="top-handle" dir="ltr">{handle}</span></div>
            <span class="top-deck">{deck_title}</span>
            <span class="top-count" dir="ltr">{idx + 1} / {total}</span>
          </header>
          <main class="slide-main">{content_html}</main>
          <footer class="slide-footer">
            <span class="footer-site" dir="ltr">{website}</span>
            <span class="footer-hint">{'استخدم الأسهم للتنقل • P للملاحظات' if is_rtl else 'Arrows to navigate • P for notes'}</span>
          </footer>
        </div>
      </section>
    """


def build_deck_html(spec: dict[str, Any], themes: dict[str, Any], base_dir: Path | None) -> str:
    theme_key = spec.get("theme") or "midnight-keynote"
    theme = dict(themes.get(theme_key, next(iter(themes.values()))))

    is_rtl = spec.get("dir", theme.get("default_dir", "ltr")) == "rtl"
    lang = spec.get("lang", "ar" if is_rtl else "en")
    dir_key = "rtl" if is_rtl else "ltr"

    fonts_bundle = theme.get("fonts", {})
    fonts = dict(fonts_bundle.get(dir_key) or fonts_bundle.get("ltr") or fonts_bundle)
    if spec.get("fonts"):
        fonts.update(spec["fonts"])
    if spec.get("card_style"):
        theme["card_style"] = spec["card_style"]

    title = html_lib.escape(spec.get("title", "Interactive Presentation"))
    slides = spec.get("slides", [])
    total = len(slides)

    rendered_slides = []
    overview_cards = []
    for i, sl in enumerate(slides):
        pal = resolve_slide_palette(sl, i, theme)
        rendered_slides.append(render_slide_inner(sl, i, total, theme, pal, spec, base_dir))
        s_title = html_lib.escape(str(sl.get("headline", sl.get("quote", f"Slide {i + 1}")))[:64])
        s_type = html_lib.escape(str(sl.get("type", "slide")))
        overview_cards.append(
            f'<button type="button" class="ov-card" data-jump-idx="{i}">'
            f'<span class="ov-num" dir="ltr">{i + 1:02d}</span>'
            f'<span class="ov-type">{s_type}</span>'
            f'<span class="ov-title">{s_title}</span></button>'
        )

    google_href = fonts.get("google_href", "")
    font_link = f'<link rel="stylesheet" href="{google_href}">' if google_href else ""

    lbl_prev = "السابق" if is_rtl else "Prev"
    lbl_next = "التالي" if is_rtl else "Next"
    lbl_overview = "الشرائح (O)" if is_rtl else "Grid (O)"
    lbl_notes = "الملاحظات (P)" if is_rtl else "Notes (P)"
    lbl_pdf = "تصدير PDF" if is_rtl else "Export PDF"
    lbl_fs = "ملء الشاشة (F)" if is_rtl else "Fullscreen (F)"
    lbl_presenter = "وضع المتحدث (Presenter Mode)" if is_rtl else "Presenter Mode"
    lbl_next_up = "الشريحة التالية:" if is_rtl else "Up Next:"
    lbl_no_notes = "لا توجد ملاحظات لهذه الشريحة." if is_rtl else "No speaker notes for this slide."

    return f"""<!DOCTYPE html>
<html lang="{lang}" dir="{'rtl' if is_rtl else 'ltr'}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title>
{font_link}
<style>
  :root {{
    --stage-w: {STAGE_W}px;
    --stage-h: {STAGE_H}px;
    --font-display: {fonts['display']};
    --font-body: {fonts['body']};
    --font-mono: {fonts['mono']};
  }}
  * {{ box-sizing: border-box; }}
  html, body {{
    margin: 0;
    padding: 0;
    width: 100%;
    height: 100%;
    overflow: hidden;
    background: #05070B;
    font-family: var(--font-body);
    direction: {'rtl' if is_rtl else 'ltr'};
  }}

  #stage-viewport {{
    position: fixed;
    inset: 0;
    display: flex;
    align-items: center;
    justify-content: center;
    overflow: hidden;
  }}
  #stage {{
    width: var(--stage-w);
    height: var(--stage-h);
    position: relative;
    transform-origin: center center;
    box-shadow: 0 32px 90px rgba(0,0,0,0.65);
    overflow: hidden;
  }}

  body.is-capturing #stage-viewport {{
    display: block;
  }}
  body.is-capturing #stage {{
    transform: none !important;
    box-shadow: none;
  }}
  body.is-capturing .deck-controls,
  body.is-capturing .presenter-drawer,
  body.is-capturing .overview-modal {{
    display: none !important;
  }}

  body.reveal-enabled:not(.is-capturing) .slide [data-reveal] {{
    opacity: 0;
    transform: translateY(22px);
    pointer-events: none;
    transition: opacity 0.34s ease, transform 0.34s ease;
  }}
  body.reveal-enabled:not(.is-capturing) .slide [data-reveal].is-revealed {{
    opacity: 1;
    transform: translateY(0);
    pointer-events: auto;
  }}
  body.is-capturing .slide [data-reveal] {{
    opacity: 1 !important;
    transform: none !important;
    pointer-events: auto !important;
  }}

  /* === SLIDE BASE === */
  .slide {{
    position: absolute;
    inset: 0;
    width: var(--stage-w);
    height: var(--stage-h);
    background-color: var(--s-bg);
    color: var(--s-ink);
    overflow: hidden;
    opacity: 0;
    pointer-events: none;
    transition: opacity 0.28s ease;
    direction: {'rtl' if is_rtl else 'ltr'};
  }}
  .slide.is-active {{
    opacity: 1;
    pointer-events: auto;
    z-index: 2;
  }}
  body.is-instant .slide {{
    transition: none !important;
  }}
  .slide::before {{
    content: "";
    position: absolute;
    inset: 0;
    background: radial-gradient(circle 560px at {'12% 10%' if is_rtl else '88% 10%'}, var(--s-accent) 0%, transparent 72%);
    opacity: 0.08;
    pointer-events: none;
    z-index: 0;
  }}
  .slide.style-obsidian-grid {{
    background-image:
      linear-gradient(rgba(255,255,255,0.032) 1px, transparent 1px),
      linear-gradient(90deg, rgba(255,255,255,0.032) 1px, transparent 1px);
    background-size: 56px 56px;
  }}
  .slide.style-neo-editorial {{
    background-image: radial-gradient(rgba(15,23,42,0.055) 1.4px, transparent 1.4px);
    background-size: 32px 32px;
  }}

  .slide-progress-track {{
    position: absolute;
    inset-block-start: 0;
    inset-inline: 0;
    height: 7px;
    z-index: 5;
    background: rgba(128,128,128,0.16);
    display: flex;
    justify-content: flex-start;
  }}
  .slide-progress-fill {{
    height: 100%;
    background: var(--s-accent);
  }}
  .slide-safe {{
    position: relative;
    z-index: 2;
    width: 100%;
    height: 100%;
    padding: 58px 82px 54px;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
  }}
  .bidi-ltr {{ display: inline-block; direction: ltr; unicode-bidi: isolate; }}

  /* Chrome Header & Footer */
  .slide-top {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 24px;
    font-family: var(--font-mono);
    font-size: 23px;
    font-weight: 700;
    color: var(--s-muted);
  }}
  .top-brand {{ display: flex; align-items: center; gap: 14px; }}
  .brand-logo {{ height: 36px; width: auto; display: block; }}
  .top-deck {{ font-family: var(--font-body); font-size: 22px; font-weight: 700; opacity: 0.9; }}
  .slide-footer {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 22px;
    font-weight: 700;
    color: var(--s-muted);
    padding-top: 12px;
  }}
  .footer-site {{ font-family: var(--font-mono); }}
  .footer-hint {{ opacity: 0.82; font-size: 20px; }}

  .slide-main {{
    flex: 1;
    min-height: 0;
    display: flex;
    flex-direction: column;
    justify-content: center;
    padding: 24px 0;
  }}

  /* Shared Typography & Badges */
  .meta-row {{ display: flex; align-items: center; gap: 16px; }}
  .icon-badge {{
    width: 64px;
    height: 64px;
    border-radius: 18px;
    background: var(--s-card-bg);
    color: var(--s-accent);
    border: 2px solid var(--s-border);
    display: inline-flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
    box-shadow: 0 10px 24px rgba(0,0,0,0.14);
  }}
  .icon-badge.sm {{ width: 52px; height: 52px; border-radius: 14px; }}
  .icon-svg, .kpi-icon-svg, .pt-icon-svg {{ width: 30px; height: 30px; display: block; }}
  .icon-badge.sm .kpi-icon-svg, .icon-badge.sm .pt-icon-svg {{ width: 25px; height: 25px; }}
  .kicker-pill {{
    display: inline-block;
    align-self: flex-start;
    padding: 10px 26px;
    border-radius: 999px;
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 2px solid var(--s-border);
    font-family: var(--font-display);
    font-weight: 800;
    font-size: 24px;
  }}
  .slide-head-block {{ display: flex; flex-direction: column; gap: 14px; }}
  .slide-h2 {{
    margin: 0;
    font-family: var(--font-display);
    font-weight: 900;
    font-size: 62px;
    line-height: 1.15;
    color: var(--s-ink);
  }}
  .slide-sub {{
    margin: 0;
    font-size: 30px;
    line-height: 1.4;
    font-weight: 600;
    color: var(--s-muted);
    max-width: 1460px;
  }}
  .slide-body {{
    margin: 0;
    font-size: 32px;
    line-height: 1.48;
    font-weight: 600;
    color: var(--s-ink);
  }}
  .layout-col {{
    display: flex;
    flex-direction: column;
    gap: 28px;
    height: 100%;
    justify-content: center;
  }}
  .insight-banner {{
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 2px solid var(--s-border);
    border-inline-start: 8px solid var(--s-accent);
    border-radius: 16px;
    padding: 20px 30px;
    font-size: 28px;
    font-weight: 700;
    line-height: 1.4;
  }}

  /* 1. Hero & Closing CTA */
  .layout-hero {{
    display: grid;
    grid-template-columns: 1.15fr 0.95fr;
    gap: 54px;
    align-items: center;
    height: 100%;
  }}
  .hero-text-col {{ display: flex; flex-direction: column; gap: 26px; }}
  .hero-title, .cta-title {{
    margin: 0;
    font-family: var(--font-display);
    font-weight: 900;
    font-size: 80px;
    line-height: 1.13;
    color: var(--s-ink);
  }}
  .cta-body {{
    margin: 0;
    font-size: 32px;
    line-height: 1.45;
    font-weight: 600;
    color: var(--s-muted);
  }}
  .hero-meta-chip {{
    display: inline-block;
    align-self: flex-start;
    padding: 12px 28px;
    border-radius: 999px;
    border: 2px solid var(--s-border);
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    font-family: var(--font-mono);
    font-size: 24px;
    font-weight: 700;
  }}
  .cta-pill-btn {{
    display: inline-block;
    align-self: flex-start;
    text-decoration: none;
    padding: 22px 44px;
    border-radius: 999px;
    background: var(--s-accent);
    color: var(--s-accent-ink);
    font-family: var(--font-display);
    font-weight: 900;
    font-size: 32px;
    box-shadow: 0 14px 32px rgba(0,0,0,0.22);
  }}
  .hero-media-col {{
    height: 640px;
    display: flex;
    align-items: center;
    justify-content: center;
    overflow: hidden;
    border-radius: 26px;
  }}
  .stage-img.fit-contain {{ max-width: 100%; max-height: 100%; object-fit: contain; display: block; border-radius: 24px; }}
  .stage-img.fit-cover {{ width: 100%; height: 100%; object-fit: cover; display: block; border-radius: 24px; border: 3px solid var(--s-border); }}
  .stage-img.is-seamless {{
    border: 0 !important;
    box-shadow: none !important;
    -webkit-mask-image: radial-gradient(ellipse 92% 88% at 50% 50%, #000 72%, transparent 100%);
    mask-image: radial-gradient(ellipse 92% 88% at 50% 50%, #000 72%, transparent 100%);
  }}
  .svg-stage {{ width: 100%; height: 100%; display: flex; align-items: center; justify-content: center; }}
  .svg-stage svg {{ width: 100%; height: 100%; max-height: 600px; display: block; }}
  .hero-orb-card {{
    width: 460px; height: 460px; border-radius: 40px;
    background: var(--s-card-bg); border: 3px solid var(--s-border);
    display: flex; align-items: center; justify-content: center; position: relative;
  }}
  .orb-ring {{ width: 280px; height: 280px; border-radius: 50%; border: 6px dashed var(--s-accent); opacity: 0.65; }}
  .orb-core {{ position: absolute; width: 140px; height: 140px; border-radius: 50%; background: var(--s-accent); opacity: 0.85; }}

  /* 2. KPI Grid */
  .kpi-grid {{ display: grid; gap: 28px; }}
  .kpi-grid.cols-1 {{ grid-template-columns: 1fr; }}
  .kpi-grid.cols-2 {{ grid-template-columns: repeat(2, 1fr); }}
  .kpi-grid.cols-3 {{ grid-template-columns: repeat(3, 1fr); }}
  .kpi-grid.cols-4 {{ grid-template-columns: repeat(4, 1fr); }}
  .kpi-card {{
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 3px solid var(--s-border);
    border-radius: 24px;
    padding: 36px 34px;
    display: flex;
    flex-direction: column;
    gap: 18px;
    box-shadow: 0 16px 36px rgba(0,0,0,0.16);
  }}
  .kpi-card-top {{ display: flex; justify-content: space-between; align-items: center; gap: 12px; }}
  .kpi-note {{ font-size: 22px; font-weight: 700; color: var(--s-muted); }}
  .kpi-value {{
    font-family: var(--font-display);
    font-weight: 900;
    font-size: 84px;
    line-height: 1.05;
    color: var(--s-accent);
    font-variant-numeric: tabular-nums;
    text-align: {'right' if is_rtl else 'left'};
  }}
  .kpi-label {{ font-size: 29px; font-weight: 700; line-height: 1.35; }}

  /* 3. Interactive Tabs */
  .tab-btn-bar {{ display: flex; gap: 16px; flex-wrap: wrap; }}
  .tab-btn {{
    appearance: none;
    border: 2px solid var(--s-border);
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    padding: 16px 28px;
    border-radius: 999px;
    font-family: var(--font-display);
    font-size: 26px;
    font-weight: 800;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    gap: 12px;
    transition: transform 0.15s ease, background 0.15s ease;
  }}
  .tab-btn-svg {{ width: 24px; height: 24px; display: block; }}
  .tab-btn.is-active {{
    background: var(--s-accent);
    color: var(--s-accent-ink);
    border-color: var(--s-accent);
  }}
  .tab-panels-wrap {{ position: relative; }}
  .tab-panel {{
    display: none;
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 3px solid var(--s-border);
    border-radius: 24px;
    padding: 38px 44px;
    box-shadow: 0 18px 40px rgba(0,0,0,0.18);
  }}
  .tab-panel.is-active {{ display: flex; flex-direction: column; gap: 22px; }}
  .tab-panel-head {{ display: flex; justify-content: space-between; align-items: center; gap: 20px; flex-wrap: wrap; }}
  .tab-panel-head h3 {{ margin: 0; font-family: var(--font-display); font-size: 40px; font-weight: 900; }}
  .tab-metric-pill {{
    padding: 10px 24px;
    border-radius: 999px;
    background: var(--s-accent);
    color: var(--s-accent-ink);
    font-family: var(--font-mono);
    font-size: 24px;
    font-weight: 800;
  }}
  .tab-panel-body {{ margin: 0; font-size: 29px; line-height: 1.45; opacity: 0.92; }}
  .panel-list {{
    margin: 0;
    padding: 0;
    list-style: none;
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    gap: 18px 32px;
  }}
  .panel-list li {{ display: flex; align-items: flex-start; gap: 14px; font-size: 27px; font-weight: 600; line-height: 1.38; }}
  .pt-dot {{ width: 12px; height: 12px; border-radius: 50%; background: var(--s-accent); margin-top: 12px; flex-shrink: 0; }}

  /* 4. Interactive Process Timeline */
  .tl-rail {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 18px;
  }}
  .tl-node {{
    appearance: none;
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 2px solid var(--s-border);
    border-radius: 20px;
    padding: 20px 22px;
    cursor: pointer;
    display: flex;
    align-items: center;
    gap: 16px;
    text-align: start;
    font-family: var(--font-display);
    font-size: 25px;
    font-weight: 800;
  }}
  .tl-dot {{
    width: 48px;
    height: 48px;
    border-radius: 14px;
    background: var(--s-bg);
    color: var(--s-ink);
    border: 2px solid var(--s-border);
    display: inline-flex;
    align-items: center;
    justify-content: center;
    font-family: var(--font-mono);
    font-size: 22px;
    font-weight: 800;
    flex-shrink: 0;
  }}
  .tl-node.is-active {{
    border-color: var(--s-accent);
    box-shadow: 0 0 0 3px var(--s-accent);
  }}
  .tl-node.is-active .tl-dot {{
    background: var(--s-accent);
    color: var(--s-accent-ink);
    border-color: var(--s-accent);
  }}
  .tl-detail-panel {{
    display: none;
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 3px solid var(--s-border);
    border-radius: 24px;
    padding: 36px 42px;
  }}
  .tl-detail-panel.is-active {{ display: flex; flex-direction: column; gap: 20px; }}

  /* 5. Interactive Comparison Split */
  .comp-top-bar {{ display: flex; justify-content: space-between; align-items: flex-end; gap: 24px; flex-wrap: wrap; }}
  .comp-toggle-bar {{ display: flex; gap: 10px; }}
  .comp-toggle-btn {{
    appearance: none;
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 2px solid var(--s-border);
    padding: 12px 22px;
    border-radius: 999px;
    font-family: var(--font-display);
    font-size: 22px;
    font-weight: 800;
    cursor: pointer;
  }}
  .comp-toggle-btn.is-active {{
    background: var(--s-accent);
    color: var(--s-accent-ink);
    border-color: var(--s-accent);
  }}
  .comp-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 30px; }}
  .comp-grid.mode-before {{ grid-template-columns: 1fr; }}
  .comp-grid.mode-before .comp-after {{ display: none; }}
  .comp-grid.mode-after {{ grid-template-columns: 1fr; }}
  .comp-grid.mode-after .comp-before {{ display: none; }}
  .comp-card {{
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 3px solid var(--s-border);
    border-radius: 24px;
    padding: 34px 38px;
    display: flex;
    flex-direction: column;
    gap: 22px;
  }}
  .comp-badge {{
    display: inline-block;
    align-self: flex-start;
    padding: 10px 24px;
    border-radius: 999px;
    font-family: var(--font-display);
    font-size: 25px;
    font-weight: 900;
    color: #FFFFFF;
  }}
  .comp-badge.bad {{ background: #B91C1C; }}
  .comp-badge.good {{ background: #15803D; }}
  .comp-list {{ margin: 0; padding: 0; list-style: none; display: flex; flex-direction: column; gap: 18px; }}
  .comp-list li {{ display: flex; align-items: flex-start; gap: 14px; font-size: 29px; font-weight: 600; line-height: 1.38; }}
  .cmp-mark {{ font-weight: 900; font-size: 28px; flex-shrink: 0; }}
  .cmp-mark.no {{ color: #FB7185; }}
  .cmp-mark.ok {{ color: #34D399; }}

  /* 6. Split Visual */
  .layout-split {{
    display: grid;
    grid-template-columns: 1.12fr 0.88fr;
    gap: 48px;
    align-items: center;
    height: 100%;
  }}
  .layout-split.side-left .split-media-col {{ order: -1; }}
  .split-copy-col {{ display: flex; flex-direction: column; gap: 24px; }}
  .split-pts-stack {{ display: flex; flex-direction: column; gap: 16px; }}
  .split-pt-card {{
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 2px solid var(--s-border);
    border-radius: 18px;
    padding: 20px 24px;
    display: flex;
    align-items: flex-start;
    gap: 18px;
  }}
  .split-pt-title {{ font-family: var(--font-display); font-size: 28px; font-weight: 800; margin-bottom: 4px; }}
  .split-pt-text {{ font-size: 24px; line-height: 1.38; opacity: 0.9; }}
  .split-media-col {{
    height: 620px;
    display: flex;
    align-items: center;
    justify-content: center;
    overflow: hidden;
    border-radius: 26px;
  }}

  /* 7. Bento Grid */
  .bento-grid {{ display: grid; gap: 24px; }}
  .bento-grid.cols-2 {{ grid-template-columns: repeat(2, 1fr); }}
  .bento-grid.cols-3 {{ grid-template-columns: repeat(3, 1fr); }}
  .bento-card {{
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 3px solid var(--s-border);
    border-radius: 22px;
    padding: 30px 32px;
    display: flex;
    flex-direction: column;
    gap: 14px;
  }}
  .bento-top {{ display: flex; justify-content: space-between; align-items: center; gap: 12px; }}
  .bento-tag {{ font-family: var(--font-mono); font-size: 20px; font-weight: 700; color: var(--s-accent); }}
  .bento-title {{ margin: 0; font-family: var(--font-display); font-size: 32px; font-weight: 800; }}
  .bento-text {{ margin: 0; font-size: 25px; line-height: 1.42; opacity: 0.92; }}

  /* 8. Interactive Data Charts (Bar / Line / Donut) */
  .chart-split {{
    display: grid;
    grid-template-columns: 1.38fr 0.72fr;
    gap: 32px;
    align-items: stretch;
  }}
  .chart-card {{
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 3px solid var(--s-border);
    border-radius: 24px;
    padding: 30px 36px;
    display: flex;
    flex-direction: column;
    gap: 18px;
    justify-content: space-between;
  }}
  .chart-ds-bar {{ display: flex; gap: 10px; flex-wrap: wrap; }}
  .chart-ds-btn {{
    appearance: none;
    background: var(--s-bg);
    color: var(--s-ink);
    border: 2px solid var(--s-border);
    padding: 9px 20px;
    border-radius: 999px;
    font-family: var(--font-display);
    font-size: 21px;
    font-weight: 800;
    cursor: pointer;
  }}
  .chart-ds-btn.is-active {{
    background: var(--s-accent);
    color: var(--s-accent-ink);
    border-color: var(--s-accent);
  }}
  .chart-bars-list {{ display: flex; flex-direction: column; gap: 18px; }}
  .chart-row {{
    display: flex;
    flex-direction: column;
    gap: 8px;
    cursor: pointer;
    padding: 4px 6px;
    border-radius: 12px;
    transition: background 0.15s ease;
  }}
  .chart-row:hover {{ background: rgba(128,128,128,0.1); }}
  .chart-row-meta {{ display: flex; justify-content: space-between; align-items: baseline; font-size: 25px; font-weight: 700; }}
  .chart-val {{ font-family: var(--font-mono); font-weight: 800; }}
  .chart-track {{
    width: 100%;
    height: 24px;
    border-radius: 999px;
    background: rgba(128,128,128,0.2);
    overflow: hidden;
  }}
  .chart-fill {{
    height: 100%;
    border-radius: 999px;
    background: var(--s-muted);
    transition: width 0.65s cubic-bezier(0.22, 1, 0.36, 1);
  }}
  .chart-row.is-hi .chart-fill {{ background: var(--s-accent); }}
  .chart-row.is-hi .chart-val {{ color: var(--s-accent); }}
  .chart-tooltip-bar {{
    background: var(--s-bg);
    color: var(--s-ink);
    border: 2px solid var(--s-border);
    border-radius: 14px;
    padding: 12px 18px;
    font-size: 21px;
    font-weight: 700;
    line-height: 1.35;
  }}

  /* Line Chart */
  .line-chart-wrap {{ width: 100%; flex: 1; display: flex; align-items: center; }}
  .line-chart-svg {{ width: 100%; height: auto; max-height: 410px; display: block; }}
  .line-path {{ transition: stroke-dashoffset 0.9s cubic-bezier(0.22, 1, 0.36, 1); }}
  .line-dot {{ cursor: pointer; transition: r 0.15s ease; }}
  .line-dot:hover {{ r: 13; }}

  /* Donut Chart */
  .donut-layout {{
    display: grid;
    grid-template-columns: 330px 1fr;
    gap: 28px;
    align-items: center;
    flex: 1;
  }}
  .donut-ring-wrap {{ position: relative; width: 320px; height: 320px; margin: auto; }}
  .donut-svg {{ width: 100%; height: 100%; display: block; }}
  .donut-seg {{ cursor: pointer; transition: opacity 0.2s ease, stroke-width 0.2s ease; opacity: 0.85; }}
  .donut-seg.is-active, .donut-seg:hover {{ opacity: 1; stroke-width: 44; }}
  .donut-center {{
    position: absolute;
    inset: 0;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    text-align: center;
    pointer-events: none;
    padding: 46px;
  }}
  .donut-center-val {{ font-family: var(--font-display); font-size: 54px; font-weight: 900; color: var(--s-card-ink); line-height: 1.05; }}
  .donut-center-lbl {{ font-size: 21px; font-weight: 700; color: var(--s-card-ink); margin-top: 6px; line-height: 1.25; }}
  .donut-legend {{ display: flex; flex-direction: column; gap: 12px; }}
  .donut-leg-item {{
    appearance: none;
    background: var(--s-bg);
    color: var(--s-ink);
    border: 2px solid var(--s-border);
    border-radius: 14px;
    padding: 13px 18px;
    display: flex;
    align-items: center;
    gap: 14px;
    cursor: pointer;
    font-family: var(--font-body);
    font-size: 22px;
    font-weight: 700;
    text-align: start;
  }}
  .donut-leg-item.is-active {{ border-color: var(--s-accent); box-shadow: 0 0 0 2px var(--s-accent); }}
  .donut-swatch {{ width: 18px; height: 18px; border-radius: 6px; flex-shrink: 0; }}
  .donut-leg-lbl {{ flex: 1; }}
  .donut-leg-val {{ font-family: var(--font-mono); font-weight: 800; }}

  .chart-insight-card {{
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 3px solid var(--s-border);
    border-radius: 24px;
    padding: 34px;
    display: flex;
    flex-direction: column;
    gap: 18px;
    justify-content: center;
  }}
  .chart-insight-card h3 {{ margin: 0; font-family: var(--font-display); font-size: 34px; font-weight: 900; }}
  .chart-insight-card p {{ margin: 0; font-size: 26px; line-height: 1.48; opacity: 0.92; }}

  /* 9. Quote Thesis */
  .layout-quote {{ display: flex; gap: 40px; align-items: center; height: 100%; }}
  .quote-box {{
    flex: 1;
    background: var(--s-card-bg);
    color: var(--s-card-ink);
    border: 3px solid var(--s-border);
    border-radius: 28px;
    padding: 54px 60px;
    display: flex;
    flex-direction: column;
    gap: 24px;
  }}
  .quote-mark {{ font-family: var(--font-display); font-size: 96px; line-height: 0.7; color: var(--s-accent); font-weight: 900; }}
  .quote-main {{ margin: 0; font-family: var(--font-display); font-size: 48px; font-weight: 800; line-height: 1.3; }}
  .quote-attr {{ display: flex; gap: 18px; align-items: center; flex-wrap: wrap; font-size: 26px; font-weight: 700; }}
  .quote-role {{ opacity: 0.75; }}
  .quote-media {{ flex: 0 0 38%; height: 520px; display: flex; align-items: center; justify-content: center; }}

  /* === FLOATING CONTROLS, PRESENTER MODE & OVERVIEW === */
  .deck-controls {{
    position: fixed;
    bottom: 18px;
    left: 50%;
    transform: translateX(-50%);
    z-index: 50;
    display: flex;
    align-items: center;
    gap: 8px;
    padding: 8px 14px;
    border-radius: 999px;
    background: rgba(15, 23, 42, 0.88);
    backdrop-filter: blur(12px);
    border: 1px solid rgba(148, 163, 184, 0.35);
    color: #F8FAFC;
    box-shadow: 0 12px 32px rgba(0,0,0,0.45);
  }}
  .ctrl-btn {{
    appearance: none;
    border: 1px solid rgba(148,163,184,0.28);
    background: rgba(30, 41, 59, 0.9);
    color: #F8FAFC;
    padding: 7px 14px;
    border-radius: 999px;
    font-family: var(--font-body);
    font-size: 13px;
    font-weight: 700;
    cursor: pointer;
  }}
  .ctrl-btn:hover {{ background: #334155; }}
  .ctrl-btn.accent {{ border-color: #38BDF8; color: #38BDF8; }}
  .ctrl-counter {{ font-family: var(--font-mono); font-size: 13px; font-weight: 700; padding: 0 8px; }}

  .presenter-drawer {{
    position: fixed;
    bottom: 76px;
    left: 50%;
    transform: translateX(-50%);
    width: min(820px, 92vw);
    z-index: 60;
    background: rgba(15, 23, 42, 0.96);
    border: 1px solid rgba(56, 189, 248, 0.45);
    border-radius: 18px;
    padding: 20px 24px;
    color: #F8FAFC;
    display: none;
    flex-direction: column;
    gap: 12px;
    box-shadow: 0 24px 60px rgba(0,0,0,0.65);
  }}
  .presenter-drawer.is-open {{ display: flex; }}
  .presenter-head {{ display: flex; justify-content: space-between; align-items: center; font-size: 14px; font-weight: 800; color: #38BDF8; }}
  .presenter-notes {{ font-size: 17px; line-height: 1.55; color: #F1F5F9; }}
  .presenter-next {{ font-size: 13px; color: #94A3B8; border-top: 1px solid rgba(148,163,184,0.2); padding-top: 10px; }}

  .overview-modal {{
    position: fixed;
    inset: 0;
    z-index: 70;
    background: rgba(5, 7, 11, 0.92);
    backdrop-filter: blur(10px);
    padding: 40px;
    display: none;
    flex-direction: column;
    gap: 20px;
    overflow-y: auto;
  }}
  .overview-modal.is-open {{ display: flex; }}
  .overview-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(260px, 1fr));
    gap: 16px;
  }}
  .ov-card {{
    appearance: none;
    background: #111827;
    border: 2px solid #334155;
    border-radius: 14px;
    padding: 18px;
    color: #F8FAFC;
    text-align: start;
    cursor: pointer;
    display: flex;
    flex-direction: column;
    gap: 8px;
  }}
  .ov-card:hover {{ border-color: #38BDF8; }}
  .ov-num {{ font-family: var(--font-mono); font-size: 14px; color: #38BDF8; font-weight: 800; }}
  .ov-type {{ font-family: var(--font-mono); font-size: 12px; color: #94A3B8; }}
  .ov-title {{ font-family: var(--font-display); font-size: 17px; font-weight: 800; line-height: 1.35; }}

  @media print {{
    @page {{ size: {STAGE_W}px {STAGE_H}px; margin: 0; }}
    html, body {{
      width: {STAGE_W}px !important;
      height: auto !important;
      margin: 0 !important;
      padding: 0 !important;
      background: none !important;
      overflow: visible !important;
    }}
    #stage-viewport {{
      position: static !important;
      display: block !important;
      overflow: visible !important;
    }}
    #stage {{
      position: static !important;
      width: {STAGE_W}px !important;
      height: auto !important;
      transform: none !important;
      box-shadow: none !important;
      overflow: visible !important;
    }}
    .slide {{
      position: relative !important;
      inset: auto !important;
      opacity: 1 !important;
      pointer-events: auto !important;
      page-break-after: always;
      break-after: page;
    }}
    .slide:last-of-type {{
      page-break-after: auto;
      break-after: auto;
    }}
    .slide [data-reveal] {{
      opacity: 1 !important;
      transform: none !important;
      pointer-events: auto !important;
    }}
    .deck-controls, .presenter-drawer, .overview-modal {{ display: none !important; }}
  }}
</style>
</head>
<body class="reveal-enabled">
  <div id="stage-viewport">
    <div id="stage">
      {"".join(rendered_slides)}
    </div>
  </div>

  <div class="deck-controls" role="toolbar" aria-label="Presentation controls">
    <button type="button" class="ctrl-btn" id="btn-prev">{lbl_prev}</button>
    <span class="ctrl-counter" id="ctrl-counter" dir="ltr">1 / {total}</span>
    <button type="button" class="ctrl-btn" id="btn-next">{lbl_next}</button>
    <button type="button" class="ctrl-btn accent" id="btn-reveal">{'التدريج: ON (R)' if is_rtl else 'Reveal: ON (R)'}</button>
    <button type="button" class="ctrl-btn" id="btn-overview">{lbl_overview}</button>
    <button type="button" class="ctrl-btn" id="btn-notes">{lbl_notes}</button>
    <button type="button" class="ctrl-btn accent" id="btn-pdf">{lbl_pdf}</button>
    <button type="button" class="ctrl-btn" id="btn-fs">{lbl_fs}</button>
  </div>

  <aside class="presenter-drawer" id="presenter-drawer" aria-label="Presenter notes">
    <div class="presenter-head">
      <span>{lbl_presenter}</span>
      <span dir="ltr" id="presenter-timer">00:00</span>
    </div>
    <div class="presenter-notes" id="presenter-notes">{lbl_no_notes}</div>
    <div class="presenter-next" id="presenter-next"></div>
  </aside>

  <div class="overview-modal" id="overview-modal">
    <div class="overview-grid">{"".join(overview_cards)}</div>
  </div>

<script>
(() => {{
  const IS_RTL = {'true' if is_rtl else 'false'};
  const REVEAL_ON_LBL = {'"التدريج: ON (R)"' if is_rtl else '"Reveal: ON (R)"'};
  const REVEAL_OFF_LBL = {'"التدريج: OFF (R)"' if is_rtl else '"Reveal: OFF (R)"'};
  const NO_NOTES = {json.dumps(lbl_no_notes)};
  const NEXT_UP = {json.dumps(lbl_next_up)};
  const slides = [...document.querySelectorAll('.slide')];
  const stage = document.getElementById('stage');
  const counterEl = document.getElementById('ctrl-counter');
  const revealBtn = document.getElementById('btn-reveal');
  const drawer = document.getElementById('presenter-drawer');
  const notesEl = document.getElementById('presenter-notes');
  const nextEl = document.getElementById('presenter-next');
  const timerEl = document.getElementById('presenter-timer');
  const ovModal = document.getElementById('overview-modal');

  let curIdx = 0;
  let curStep = 0;
  let revealEnabled = true;
  const startMs = Date.now();

  function fitStage() {{
    if (document.body.classList.contains('is-capturing')) {{
      stage.style.transform = 'none';
      return;
    }}
    const scale = Math.min(window.innerWidth / {STAGE_W}, window.innerHeight / {STAGE_H});
    stage.style.transform = `scale(${{scale}})`;
  }}

  function animateSingleKpi(el, instant, customDur = 620) {{
    const target = el.dataset.kpiTarget || '';
    if (instant) {{ el.textContent = target; return; }}
    const m = target.match(/^([^\\d.-]*)(-?\\d+(?:\\.\\d+)?)(.*)$/);
    if (!m) {{ el.textContent = target; return; }}
    const prefix = m[1], endVal = parseFloat(m[2]), suffix = m[3];
    const decimals = (m[2].split('.')[1] || '').length;
    const t0 = performance.now();
    const step = (now) => {{
      const p = Math.min(1, (now - t0) / customDur);
      const eased = 1 - Math.pow(1 - p, 3);
      el.textContent = prefix + (endVal * eased).toFixed(decimals) + suffix;
      if (p < 1) requestAnimationFrame(step);
      else el.textContent = target;
    }};
    requestAnimationFrame(step);
  }}

  function animateVisualsInNode(node, instant) {{
    node.querySelectorAll('[data-kpi-target]').forEach((el) => {{
      const dur = el.classList.contains('chart-val') ? 850 : 680;
      animateSingleKpi(el, instant, dur);
    }});

    node.querySelectorAll('.chart-fill[data-bar-pct]').forEach((bar, idx) => {{
      const pct = bar.dataset.barPct || '50';
      if (instant) {{
        bar.style.transition = 'none';
        bar.style.width = pct + '%';
      }} else {{
        bar.style.transition = 'none';
        bar.style.width = '0%';
        bar.getBoundingClientRect();
        setTimeout(() => {{
          bar.style.transition = 'width 0.9s cubic-bezier(0.22, 1, 0.36, 1)';
          bar.style.width = pct + '%';
        }}, 140 + idx * 120);
      }}
    }});

    node.querySelectorAll('.line-path[data-line-len]').forEach((poly) => {{
      const len = poly.dataset.lineLen || '800';
      const svg = poly.closest('svg');
      const area = svg ? svg.querySelector('.line-area') : null;
      const dots = svg ? [...svg.querySelectorAll('.line-dot')] : [];
      const halos = svg ? [...svg.querySelectorAll('.line-dot-halo')] : [];

      if (instant) {{
        poly.style.transition = 'none';
        poly.style.strokeDashoffset = '0';
        if (area) {{ area.style.transition = 'none'; area.style.opacity = '1'; }}
        dots.forEach(d => {{ d.style.transition = 'none'; d.style.opacity = '1'; }});
        halos.forEach(h => {{ h.style.transition = 'none'; h.style.opacity = '0.22'; }});
      }} else {{
        poly.style.transition = 'none';
        poly.style.strokeDashoffset = len;
        if (area) {{ area.style.transition = 'none'; area.style.opacity = '0'; }}
        dots.forEach(d => {{ d.style.transition = 'none'; d.style.opacity = '0'; }});
        halos.forEach(h => {{ h.style.transition = 'none'; h.style.opacity = '0'; }});
        poly.getBoundingClientRect();

        setTimeout(() => {{
          poly.style.transition = 'stroke-dashoffset 1.2s cubic-bezier(0.22, 1, 0.36, 1)';
          poly.style.strokeDashoffset = '0';
        }}, 140);
        if (area) {{
          setTimeout(() => {{
            area.style.transition = 'opacity 0.7s ease';
            area.style.opacity = '1';
          }}, 480);
        }}
        dots.forEach((d, di) => {{
          setTimeout(() => {{
            d.style.transition = 'opacity 0.35s ease';
            d.style.opacity = '1';
            if (halos[di]) {{
              halos[di].style.transition = 'opacity 0.35s ease';
              halos[di].style.opacity = '0.22';
            }}
          }}, 220 + di * 170);
        }});
      }}
    }});

    node.querySelectorAll('.donut-seg[data-seg-len]').forEach((seg, idx) => {{
      const segLen = seg.dataset.segLen || '100';
      const circ = seg.dataset.circ || '716';
      if (instant) {{
        seg.style.transition = 'none';
        seg.style.strokeDasharray = `${{segLen}} ${{circ}}`;
      }} else {{
        seg.style.transition = 'none';
        seg.style.strokeDasharray = `0 ${{circ}}`;
        seg.getBoundingClientRect();
        setTimeout(() => {{
          seg.style.transition = 'stroke-dasharray 0.95s cubic-bezier(0.22, 1, 0.36, 1), opacity 0.2s ease, stroke-width 0.2s ease';
          seg.style.strokeDasharray = `${{segLen}} ${{circ}}`;
        }}, 140 + idx * 140);
      }}
    }});
  }}

  function getMaxSteps(slideEl) {{
    const steps = [...slideEl.querySelectorAll('[data-reveal]')].map(el => parseInt(el.dataset.reveal, 10) || 0);
    return steps.length ? Math.max(...steps) : 0;
  }}

  function applyRevealState(slideEl, stepNum, instant) {{
    const maxStep = getMaxSteps(slideEl);
    const effective = (!revealEnabled || instant || document.body.classList.contains('is-capturing')) ? maxStep : stepNum;
    slideEl.querySelectorAll('[data-reveal]').forEach((el) => {{
      const s = parseInt(el.dataset.reveal, 10) || 1;
      const wasRev = el.classList.contains('is-revealed');
      const shouldRev = s <= effective;
      el.classList.toggle('is-revealed', shouldRev);
      if (shouldRev && !wasRev) animateVisualsInNode(el, instant);
    }});
    if (maxStep === 0) animateVisualsInNode(slideEl, instant);
    counterEl.textContent = (revealEnabled && maxStep > 0 && !instant)
      ? `${{curIdx + 1}} / ${{slides.length}} · ${{effective}}/${{maxStep}}`
      : `${{curIdx + 1}} / ${{slides.length}}`;
  }}

  function goTo(idx, instant = false, startAtEnd = false) {{
    const targetIdx = Math.max(0, Math.min(slides.length - 1, idx));
    const active = slides[targetIdx];
    const changingSlide = (targetIdx !== curIdx) || !active.classList.contains('is-active');
    curIdx = targetIdx;
    document.body.classList.toggle('is-instant', !!instant);
    slides.forEach((s, i) => s.classList.toggle('is-active', i === curIdx));
    if (!instant && changingSlide) {{
      active.querySelectorAll('[data-reveal]').forEach(el => el.classList.remove('is-revealed'));
    }}
    const maxStep = getMaxSteps(active);
    curStep = (instant || !revealEnabled || startAtEnd) ? maxStep : 0;
    notesEl.textContent = active.dataset.notes || NO_NOTES;
    nextEl.textContent = curIdx + 1 < slides.length
      ? `${{NEXT_UP}} ${{slides[curIdx + 1].dataset.title || ''}}`
      : '';
    applyRevealState(active, curStep, instant);
  }}

  function nextStep() {{
    const active = slides[curIdx];
    const maxStep = getMaxSteps(active);
    if (revealEnabled && curStep < maxStep) {{
      curStep += 1;
      applyRevealState(active, curStep, false);
    }} else if (curIdx + 1 < slides.length) {{
      goTo(curIdx + 1, false, false);
    }}
  }}

  function prevStep() {{
    const active = slides[curIdx];
    if (revealEnabled && curStep > 0) {{
      curStep -= 1;
      applyRevealState(active, curStep, false);
    }} else if (curIdx > 0) {{
      goTo(curIdx - 1, false, true);
    }}
  }}

  // Interactive widgets (tabs, timeline, compare, charts)
  document.querySelectorAll('[data-widget="tabs"]').forEach((w) => {{
    w.querySelectorAll('.tab-btn').forEach((btn) => {{
      btn.setAttribute('data-interactive', 'true');
      btn.addEventListener('click', () => {{
        const tid = btn.dataset.tabIdx;
        w.querySelectorAll('.tab-btn').forEach(b => b.classList.toggle('is-active', b.dataset.tabIdx === tid));
        w.querySelectorAll('.tab-panel').forEach(p => p.classList.toggle('is-active', p.dataset.tabIdx === tid));
      }});
    }});
  }});

  document.querySelectorAll('[data-widget="timeline"]').forEach((w) => {{
    w.querySelectorAll('.tl-node').forEach((node) => {{
      node.setAttribute('data-interactive', 'true');
      node.addEventListener('click', () => {{
        const sid = node.dataset.tlIdx;
        w.querySelectorAll('.tl-node').forEach(n => n.classList.toggle('is-active', n.dataset.tlIdx === sid));
        w.querySelectorAll('.tl-detail-panel').forEach(p => p.classList.toggle('is-active', p.dataset.tlIdx === sid));
      }});
    }});
  }});

  document.querySelectorAll('[data-widget="compare"]').forEach((w) => {{
    const grid = w.querySelector('.comp-grid');
    w.querySelectorAll('.comp-toggle-btn').forEach((btn) => {{
      btn.addEventListener('click', () => {{
        const mode = btn.dataset.compMode;
        w.querySelectorAll('.comp-toggle-btn').forEach(b => b.classList.toggle('is-active', b === btn));
        grid.className = `comp-grid mode-${{mode}}`;
      }});
    }});
  }});

  document.querySelectorAll('.chart-card').forEach((card) => {{
    const tip = card.querySelector('.chart-tooltip-bar');
    const bindRowTips = () => {{
      card.querySelectorAll('.chart-row[data-detail]').forEach((row) => {{
        const show = () => {{ if (tip) tip.textContent = row.dataset.detail; }};
        row.addEventListener('mouseenter', show);
        row.addEventListener('click', show);
      }});
    }};
    bindRowTips();

    const listEl = card.querySelector('.chart-bars-list[data-datasets]');
    if (listEl) {{
      const datasets = JSON.parse(listEl.dataset.datasets || '[]');
      card.querySelectorAll('.chart-ds-btn').forEach((btn) => {{
        btn.addEventListener('click', () => {{
          const ds = datasets[parseInt(btn.dataset.dsIdx, 10)];
          if (!ds) return;
          card.querySelectorAll('.chart-ds-btn').forEach(b => b.classList.toggle('is-active', b === btn));
          const rows = [...listEl.querySelectorAll('.chart-row')];
          (ds.bars || []).forEach((b, bi) => {{
            const row = rows[bi];
            if (!row) return;
            row.classList.toggle('is-hi', !!b.highlight);
            row.dataset.detail = b.detail || `${{b.label}}: ${{b.value}}`;
            const lblEl = row.querySelector('.chart-lbl');
            const valEl = row.querySelector('.chart-val');
            const fillEl = row.querySelector('.chart-fill');
            if (lblEl) lblEl.textContent = b.label || '';
            if (valEl) {{
              valEl.dataset.kpiTarget = b.value || `${{b.pct}}%`;
              animateSingleKpi(valEl, false, 450);
            }}
            if (fillEl) {{
              fillEl.dataset.barPct = String(b.pct || 50);
              fillEl.style.transition = 'width 0.65s cubic-bezier(0.22, 1, 0.36, 1)';
              fillEl.style.width = `${{b.pct || 50}}%`;
            }}
          }});
          if (tip) tip.textContent = ds.label ? `${{ds.label}} — ${{tip.dataset.defaultTip}}` : tip.dataset.defaultTip;
        }});
      }});
    }}

    card.querySelectorAll('.line-dot[data-detail]').forEach((dot) => {{
      const show = () => {{ if (tip) tip.textContent = dot.dataset.detail; }};
      dot.addEventListener('mouseenter', show);
      dot.addEventListener('click', show);
    }});

    const donut = card.querySelector('[data-widget="donut"]');
    if (donut) {{
      const cVal = donut.querySelector('.donut-center-val');
      const cLbl = donut.querySelector('.donut-center-lbl');
      const activateSeg = (idxStr, item) => {{
        donut.querySelectorAll('[data-seg-idx]').forEach(el => el.classList.toggle('is-active', el.dataset.segIdx === idxStr));
        if (cVal) {{
          cVal.dataset.kpiTarget = item.dataset.value || '';
          animateSingleKpi(cVal, false, 340);
        }}
        if (cLbl) cLbl.textContent = item.dataset.label || '';
        if (tip) tip.textContent = item.dataset.detail || tip.dataset.defaultTip;
      }};
      donut.querySelectorAll('[data-seg-idx]').forEach((el) => {{
        el.addEventListener('mouseenter', () => activateSeg(el.dataset.segIdx, el));
        el.addEventListener('click', () => activateSeg(el.dataset.segIdx, el));
      }});
    }}
  }});

  document.querySelectorAll('.ov-card').forEach((card) => {{
    card.addEventListener('click', () => {{
      goTo(parseInt(card.dataset.jumpIdx, 10));
      ovModal.classList.remove('is-open');
    }});
  }});

  const toggleRevealMode = () => {{
    revealEnabled = !revealEnabled;
    document.body.classList.toggle('reveal-enabled', revealEnabled);
    revealBtn.textContent = revealEnabled ? REVEAL_ON_LBL : REVEAL_OFF_LBL;
    applyRevealState(slides[curIdx], revealEnabled ? curStep : getMaxSteps(slides[curIdx]), false);
  }};

  stage.addEventListener('click', (e) => {{
    if (e.target.closest('[data-interactive="true"], button, a')) return;
    nextStep();
  }});

  document.getElementById('btn-prev').addEventListener('click', prevStep);
  document.getElementById('btn-next').addEventListener('click', nextStep);
  revealBtn.addEventListener('click', toggleRevealMode);
  document.getElementById('btn-overview').addEventListener('click', () => ovModal.classList.toggle('is-open'));
  document.getElementById('btn-notes').addEventListener('click', () => drawer.classList.toggle('is-open'));
  document.getElementById('btn-pdf').addEventListener('click', () => window.print());
  document.getElementById('btn-fs').addEventListener('click', () => {{
    if (!document.fullscreenElement) document.documentElement.requestFullscreen().catch(() => {{}});
    else document.exitFullscreen().catch(() => {{}});
  }});

  window.addEventListener('keydown', (e) => {{
    if (e.key === 'ArrowRight') IS_RTL ? prevStep() : nextStep();
    else if (e.key === 'ArrowLeft') IS_RTL ? nextStep() : prevStep();
    else if (e.key === ' ') {{ e.preventDefault(); nextStep(); }}
    else if (e.key === 'Enter' && !document.activeElement.closest('button, a')) nextStep();
    else if (e.key === 'Home') goTo(0);
    else if (e.key === 'End') goTo(slides.length - 1, false, true);
    else if (e.key.toLowerCase() === 'r') toggleRevealMode();
    else if (e.key.toLowerCase() === 'p') drawer.classList.toggle('is-open');
    else if (e.key.toLowerCase() === 'o') ovModal.classList.toggle('is-open');
    else if (e.key.toLowerCase() === 'f') document.getElementById('btn-fs').click();
    else if (e.key === 'Escape') {{ ovModal.classList.remove('is-open'); drawer.classList.remove('is-open'); }}
  }});

  setInterval(() => {{
    const sec = Math.floor((Date.now() - startMs) / 1000);
    const mm = String(Math.floor(sec / 60)).padStart(2, '0');
    const ss = String(sec % 60).padStart(2, '0');
    timerEl.textContent = `${{mm}}:${{ss}}`;
  }}, 1000);

  window.addEventListener('resize', fitStage);
  fitStage();
  goTo(0, true);
  window.__DECK__ = {{ goTo, nextStep, prevStep, slidesCount: slides.length }};
}})();
</script>
</body>
</html>
"""


def launch_browser(p: Any) -> Any:
    attempts: list[dict[str, Any]] = [
        {"headless": True},
        {"headless": True, "channel": "chrome"},
        {"headless": True, "channel": "msedge"},
    ]
    for exe in (
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        "/usr/bin/google-chrome",
        "/usr/bin/chromium",
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    ):
        if Path(exe).exists():
            attempts.append({"headless": True, "executable_path": exe})
    last_err: Exception | None = None
    for kw in attempts:
        try:
            return p.chromium.launch(**kw)
        except Exception as err:
            last_err = err
    raise RuntimeError(f"Could not launch Chromium/Chrome/Edge: {last_err}")


JS_SLIDE_QA = r"""
(slideIdx) => {
  const parseRGBA = (str) => {
    if (!str || str === 'transparent') return [0, 0, 0, 0];
    const m = str.match(/rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)/i);
    if (!m) return null;
    return [parseFloat(m[1]), parseFloat(m[2]), parseFloat(m[3]), m[4] !== undefined ? parseFloat(m[4]) : 1];
  };
  const blend = (top, bottom) => {
    const a = top[3];
    return [top[0]*a + bottom[0]*(1-a), top[1]*a + bottom[1]*(1-a), top[2]*a + bottom[2]*(1-a), 1];
  };
  const getBg = (el, stopAt) => {
    const chain = [];
    let cur = el;
    while (cur && cur.nodeType === 1) {
      const rgba = parseRGBA(window.getComputedStyle(cur).backgroundColor);
      if (rgba && rgba[3] > 0) chain.push(rgba);
      if (cur === stopAt) break;
      cur = cur.parentElement;
    }
    let acc = [255, 255, 255, 1];
    for (let i = chain.length - 1; i >= 0; i--) acc = blend(chain[i], acc);
    return [Math.round(acc[0]), Math.round(acc[1]), Math.round(acc[2])];
  };
  const rectsOverlap = (a, b, tol = 4) => {
    return !(a.right - tol <= b.left || b.right - tol <= a.left || a.bottom - tol <= b.top || b.bottom - tol <= a.top);
  };

  const slide = document.querySelectorAll('.slide')[slideIdx];
  const sRect = slide.getBoundingClientRect();
  const name = slide.dataset.name || `slide-${slideIdx + 1}`;
  const wordCount = (slide.innerText || '').trim().split(/\s+/).filter(Boolean).length;

  const marginViolations = [];
  const contrastSamples = [];
  const overlapViolations = [];
  const seen = new Set();

  for (const el of slide.querySelectorAll('*')) {
    const tag = el.tagName.toLowerCase();
    if (['svg', 'path', 'rect', 'circle', 'line', 'polygon', 'polyline', 'g', 'style', 'script'].includes(tag)) continue;
    let dText = '';
    for (const n of el.childNodes) if (n.nodeType === 3) dText += n.textContent;
    dText = dText.replace(/\s+/g, ' ').trim();
    if (!dText) continue;

    const r = el.getBoundingClientRect();
    if (r.width === 0 || r.height === 0) continue;

    const leftPx = r.left - sRect.left;
    const topPx = r.top - sRect.top;
    const rightPx = sRect.right - r.right;
    const bottomPx = sRect.bottom - r.bottom;
    if (leftPx < 56 || rightPx < 56 || topPx < 48 || bottomPx < 48) {
      marginViolations.push({
        text: dText.slice(0, 40),
        edges: { left: Math.round(leftPx), right: Math.round(rightPx), top: Math.round(topPx), bottom: Math.round(bottomPx) }
      });
    }

    const cs = window.getComputedStyle(el);
    const fg = parseRGBA(cs.color);
    if (fg && fg[3] > 0.2) {
      const bg = getBg(el, slide);
      const fgRgb = fg[3] < 1 ? blend(fg, [...bg, 1]).slice(0, 3).map(Math.round) : [Math.round(fg[0]), Math.round(fg[1]), Math.round(fg[2])];
      const fs = parseFloat(cs.fontSize) || 24;
      const fw = parseInt(cs.fontWeight, 10) || 400;
      const key = `${fgRgb.join(',')}|${bg.join(',')}|${fs >= 72 ? 'D' : 'N'}`;
      if (!seen.has(key)) {
        seen.add(key);
        contrastSamples.push({ text: dText.slice(0, 45), fg: fgRgb, bg, fontSize: Math.round(fs), fontWeight: fw, isDisplay: fs >= 72 });
      }
    }
  }

  const zones = [];
  for (const sel of ['.slide-top', '.slide-main', '.slide-footer']) {
    const node = slide.querySelector(sel);
    if (node) {
      const nr = node.getBoundingClientRect();
      if (nr.width > 0 && nr.height > 0) zones.push({ sel, rect: nr });
    }
  }
  for (let i = 0; i < zones.length; i++) {
    for (let j = i + 1; j < zones.length; j++) {
      if (rectsOverlap(zones[i].rect, zones[j].rect, 4)) {
        overlapViolations.push({ a: zones[i].sel, b: zones[j].sel });
      }
    }
  }

  const overflowY = slide.scrollHeight > slide.clientHeight + 4;
  const overflowX = slide.scrollWidth > slide.clientWidth + 4;
  return {
    index: slideIdx + 1,
    name,
    width: slide.offsetWidth,
    height: slide.offsetHeight,
    wordCount,
    overflowY,
    overflowX,
    marginViolations,
    overlapViolations,
    contrastSamples,
  };
}
"""


def build_contact_sheet(png_paths: list[Path], out_jpg: Path, max_sheet_w: int = 1280) -> Path:
    if not png_paths:
        return out_jpg
    n = len(png_paths)
    cols = 3 if n >= 5 else (2 if n >= 2 else 1)
    rows = math.ceil(n / cols)
    pad = 18
    cell_w = (max_sheet_w - pad * (cols + 1)) // cols
    cell_h = int(round(cell_w * (STAGE_H / STAGE_W)))
    label_h = 26
    sheet_w = cols * cell_w + (cols + 1) * pad
    sheet_h = rows * (cell_h + label_h) + (rows + 1) * pad

    sheet = Image.new("RGB", (sheet_w, sheet_h), (11, 14, 20))
    draw = ImageDraw.Draw(sheet)

    for idx, p in enumerate(png_paths):
        r, c = divmod(idx, cols)
        x = pad + c * (cell_w + pad)
        y = pad + r * (cell_h + label_h + pad)
        with Image.open(p) as im:
            thumb = im.convert("RGB").resize((cell_w, cell_h), Image.Resampling.LANCZOS)
            sheet.paste(thumb, (x, y))
        draw.text((x + 4, y + cell_h + 5), p.name[:34], fill=(203, 213, 225))

    sheet.save(out_jpg, format="JPEG", quality=86, optimize=True)
    return out_jpg


def export_pptx(png_paths: list[Path], slides_spec: list[dict[str, Any]], out_pptx: Path) -> Path:
    if Presentation is None or Inches is None:
        raise RuntimeError("python-pptx is required for --pptx export. Install with: pip install python-pptx")
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    for idx, png_path in enumerate(png_paths):
        slide = prs.slides.add_slide(blank_layout)
        slide.shapes.add_picture(str(png_path), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)
        notes_text = str(slides_spec[idx].get("notes", "")).strip()
        if notes_text:
            slide.notes_slide.notes_text_frame.text = notes_text

    prs.save(str(out_pptx))
    return out_pptx


def build_and_render(
    spec: dict[str, Any],
    themes: dict[str, Any],
    base_dir: Path | None,
    out_dir: Path,
    pdf_filename: str,
    do_pptx: bool = False,
) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    html_doc = build_deck_html(spec, themes, base_dir)
    html_path = out_dir / "presentation.html"
    html_path.write_text(html_doc, encoding="utf-8")

    png_paths: list[Path] = []
    raw_qa: list[dict[str, Any]] = []
    slides_spec = spec.get("slides", [])
    total = len(slides_spec)

    with sync_playwright() as p:
        browser = launch_browser(p)
        try:
            ctx = browser.new_context(viewport={"width": STAGE_W, "height": STAGE_H}, device_scale_factor=1)
            page = ctx.new_page()
            page.goto(html_path.resolve().as_uri(), wait_until="load", timeout=30000)
            page.evaluate("() => document.fonts ? document.fonts.ready : Promise.resolve()")
            page.wait_for_timeout(600)

            page.evaluate("() => document.body.classList.add('is-capturing')")
            for i in range(total):
                page.evaluate("(idx) => window.__DECK__.goTo(idx, true)", i)
                page.wait_for_timeout(120)
                qa_item = page.evaluate(JS_SLIDE_QA, i)
                raw_qa.append(qa_item)

                s_name = slugify_name(slides_spec[i].get("name", slides_spec[i].get("type", "slide")), f"slide-{i + 1}")
                out_png = out_dir / f"{i + 1:02d}-{s_name}.png"
                page.locator(".slide").nth(i).screenshot(path=str(out_png), type="png")
                png_paths.append(out_png)

            page.evaluate("() => document.body.classList.remove('is-capturing')")
            pdf_path = out_dir / (pdf_filename if pdf_filename.endswith(".pdf") else f"{pdf_filename}.pdf")
            page.emulate_media(media="print")
            page.pdf(
                path=str(pdf_path),
                width=f"{STAGE_W}px",
                height=f"{STAGE_H}px",
                print_background=True,
                margin={"top": "0px", "right": "0px", "bottom": "0px", "left": "0px"},
            )
            ctx.close()
        finally:
            browser.close()

    pdf_pages: int | None = None
    if PdfReader is not None and pdf_path.exists():
        pdf_pages = len(PdfReader(str(pdf_path)).pages)

    pptx_path: Path | None = None
    if do_pptx:
        pptx_name = spec.get("pptx_filename") or (Path(pdf_filename).stem + ".pptx")
        pptx_path = export_pptx(png_paths, slides_spec, out_dir / pptx_name)

    qa_slides: list[dict[str, Any]] = []
    total_contrast_fails = 0
    total_margin_fails = 0
    total_overflow_fails = 0
    total_overlap_fails = 0

    for sl in raw_qa:
        c_fails = []
        for sample in sl["contrastSamples"]:
            cr = contrast_ratio(tuple(sample["fg"]), tuple(sample["bg"]))
            req = 3.0 if sample["isDisplay"] else 4.5
            if cr < req:
                c_fails.append(
                    {
                        "text": sample["text"],
                        "fg": rgb_to_hex(tuple(sample["fg"])),
                        "bg": rgb_to_hex(tuple(sample["bg"])),
                        "ratio": cr,
                        "required": req,
                    }
                )
        total_contrast_fails += len(c_fails)
        total_margin_fails += len(sl["marginViolations"])
        total_overlap_fails += len(sl["overlapViolations"])
        if sl["overflowY"] or sl["overflowX"]:
            total_overflow_fails += 1

        qa_slides.append(
            {
                "index": sl["index"],
                "name": sl["name"],
                "size": f"{sl['width']}x{sl['height']}",
                "wordCount": sl["wordCount"],
                "overflowY": sl["overflowY"],
                "overflowX": sl["overflowX"],
                "marginViolations": sl["marginViolations"],
                "overlapViolations": sl["overlapViolations"],
                "contrastFails": c_fails,
                "pass": (
                    len(c_fails) == 0
                    and len(sl["marginViolations"]) == 0
                    and len(sl["overlapViolations"]) == 0
                    and not sl["overflowY"]
                    and not sl["overflowX"]
                ),
            }
        )

    contact_sheet = build_contact_sheet(png_paths, out_dir / "contact-sheet.jpg")
    pdf_mismatch = pdf_pages is not None and pdf_pages != len(png_paths)
    all_pass = (
        total_contrast_fails == 0
        and total_margin_fails == 0
        and total_overflow_fails == 0
        and total_overlap_fails == 0
        and not pdf_mismatch
    )

    qa_report = {
        "slides_count": len(png_paths),
        "pdf_pages": pdf_pages,
        "dimensions": f"{STAGE_W}x{STAGE_H}",
        "total_contrast_fails": total_contrast_fails,
        "total_margin_fails": total_margin_fails,
        "total_overflow_fails": total_overflow_fails,
        "total_overlap_fails": total_overlap_fails,
        "all_pass": all_pass,
        "html": str(html_path),
        "pdf": str(pdf_path),
        "pptx": str(pptx_path) if pptx_path else None,
        "contact_sheet": str(contact_sheet),
        "pngs": [str(p) for p in png_paths],
        "slides": qa_slides,
    }
    (out_dir / "qa_report.json").write_text(json.dumps(qa_report, ensure_ascii=False, indent=2), encoding="utf-8")
    return qa_report


def print_themes(themes: dict[str, Any]) -> None:
    print("Available WCAG-Verified Presentation Themes:")
    for key, t in themes.items():
        print(f"\n- {key}: {t.get('description', '')}")
        for p in t.get("palette_cycle", []):
            bg = hex_to_rgb(p["bg"])
            ink_cr = contrast_ratio(hex_to_rgb(p["ink"]), bg)
            muted_cr = contrast_ratio(hex_to_rgb(p["muted"]), bg)
            card_cr = contrast_ratio(hex_to_rgb(p["card_ink"]), hex_to_rgb(p["card_bg"]))
            print(
                f"    * {p['name']}: bg={p['bg']} ink={p['ink']} ({ink_cr}:1) "
                f"muted={p['muted']} ({muted_cr}:1) card={p['card_bg']}/{p['card_ink']} ({card_cr}:1)"
            )


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Interactive Presentation Director — Single-File 16:9 HTML + PDF + PPTX Compiler & WCAG QA."
    )
    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument("--spec", help="Path to presentation JSON specification")
    mode_group.add_argument("--list-themes", action="store_true", help="List bundled themes and WCAG contrast ratios")
    mode_group.add_argument("--init-brand", help="Write a starter brand-profile.json template to this path")

    parser.add_argument("--brand", default=None, help="Path to brand-profile.json")
    parser.add_argument("--out-dir", help="Output directory for presentation.html, PNGs, PDF, PPTX, contact-sheet.jpg")
    parser.add_argument("--pdf-name", default=None, help="Override output 16:9 PDF filename")
    parser.add_argument("--pptx", action="store_true", help="Also export editable 16:9 .pptx with Speaker Notes")
    parser.add_argument("--validate-only", action="store_true", help="Validate spec & contrast math without rendering")
    parser.add_argument("--strict", action="store_true", help="Exit with code 1 if any QA check fails")
    args = parser.parse_args()

    themes = load_themes()

    if args.list_themes:
        print_themes(themes)
        return

    if args.init_brand:
        created = init_brand_profile(Path(args.init_brand).resolve())
        print(f"BRAND PROFILE CREATED -> {created}")
        return

    if not args.spec:
        parser.error("Provide --spec, --list-themes, or --init-brand.")

    spec_path = Path(args.spec).resolve()
    spec_obj = json.loads(spec_path.read_text(encoding="utf-8"))
    if args.brand:
        brand_path = Path(args.brand).resolve()
        brand_obj = json.loads(brand_path.read_text(encoding="utf-8"))
        spec_obj = apply_brand_profile(spec_obj, brand_obj, brand_path.parent)

    errors = validate_spec(spec_obj, themes)
    if errors:
        print("SPEC VALIDATION FAILED:", file=sys.stderr)
        for err in errors:
            print(f"  - {err}", file=sys.stderr)
        sys.exit(1)

    if args.validate_only:
        print(f"SPEC VALID: {spec_path.name} ({len(spec_obj['slides'])} slides, theme={spec_obj.get('theme', 'midnight-keynote')})")
        return

    if not args.out_dir:
        parser.error("--out-dir is required unless using --validate-only.")

    pdf_name = args.pdf_name or spec_obj.get("pdf_filename") or "presentation-16x9.pdf"
    report = build_and_render(
        spec_obj,
        themes,
        spec_path.parent,
        Path(args.out_dir).resolve(),
        pdf_name,
        do_pptx=args.pptx,
    )

    print(f"PRESENTATION BUILD COMPLETE -> {args.out_dir}")
    print(f"  Interactive HTML : {report['html']}")
    print(f"  Slides PNGs      : {report['slides_count']} ({report['dimensions']})")
    print(f"  16:9 PDF         : {report['pdf']} (pages={report['pdf_pages']})")
    if report["pptx"]:
        print(f"  PowerPoint PPTX  : {report['pptx']}")
    print(f"  Contact Sheet    : {report['contact_sheet']}")
    print(
        f"  QA Verdict       : {'PASS' if report['all_pass'] else 'NEEDS FIX'} "
        f"(contrast={report['total_contrast_fails']}, margins={report['total_margin_fails']}, "
        f"overflow={report['total_overflow_fails']}, overlap={report['total_overlap_fails']})"
    )

    if args.strict and not report["all_pass"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
