"""Fast PPTX template style extractor (<0.5s, pure python-pptx + OOXML).

Extracts canvas dimensions, theme palette, top observed colors, major/minor fonts,
font-size hierarchy, slide backgrounds, layouts, and recurring brand elements
so AI scripts can match a user's PowerPoint template immediately.

Usage:
    python extract_template_style.py path/to/template.pptx
    python extract_template_style.py path/to/template.pptx --json style.json
"""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from typing import Any

from pptx import Presentation

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}

THEME_COLOR_KEYS = [
    "dk1", "lt1", "dk2", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
]


def _normalize_hex(val: str | None) -> str | None:
    if not val:
        return None
    s = val.strip().lstrip("#").upper()
    if len(s) == 6 and all(c in "0123456789ABCDEF" for c in s):
        return f"#{s}"
    return None


def _luminance(hex_color: str) -> float:
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _saturation(hex_color: str) -> float:
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    mx, mn = max(r, g, b), min(r, g, b)
    if mx == 0:
        return 0.0
    return (mx - mn) / mx


def _chroma(hex_color: str) -> float:
    """Absolute RGB channel spread (0..1); separates real brand colors from dark slate grays."""
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    return max(r, g, b) - min(r, g, b)


def _is_chromatic(hex_color: str) -> bool:
    return _saturation(hex_color) >= 0.28 and _chroma(hex_color) >= 0.18 and 0.10 < _luminance(hex_color) < 0.88


def _parse_theme_xml(pptx_path: Path) -> dict[str, Any]:
    """Read theme1.xml colors and major/minor Latin + East Asian fonts."""
    theme_colors: dict[str, str] = {}
    theme_fonts: dict[str, dict[str, str]] = {"major": {}, "minor": {}}
    theme_name = ""

    with zipfile.ZipFile(pptx_path, "r") as zf:
        theme_files = sorted(
            n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")
        )
        if not theme_files:
            return {"name": theme_name, "colors": theme_colors, "fonts": theme_fonts}

        root = ET.fromstring(zf.read(theme_files[0]))
        theme_name = root.attrib.get("name", "")

        clr_scheme = root.find(".//a:clrScheme", NS)
        if clr_scheme is not None:
            for key in THEME_COLOR_KEYS:
                node = clr_scheme.find(f"a:{key}", NS)
                if node is None:
                    continue
                srgb = node.find("a:srgbClr", NS)
                sys_clr = node.find("a:sysClr", NS)
                val = None
                if srgb is not None:
                    val = _normalize_hex(srgb.attrib.get("val"))
                elif sys_clr is not None:
                    val = _normalize_hex(sys_clr.attrib.get("lastClr"))
                if val:
                    theme_colors[key] = val

        font_scheme = root.find(".//a:fontScheme", NS)
        if font_scheme is not None:
            for role, tag in (("major", "a:majorFont"), ("minor", "a:minorFont")):
                fn = font_scheme.find(tag, NS)
                if fn is None:
                    continue
                latin = fn.find("a:latin", NS)
                ea = fn.find("a:ea", NS)
                if latin is not None and latin.attrib.get("typeface"):
                    theme_fonts[role]["latin"] = latin.attrib["typeface"]
                if ea is not None and ea.attrib.get("typeface"):
                    theme_fonts[role]["ea"] = ea.attrib["typeface"]
                for font_el in fn.findall("a:font", NS):
                    if font_el.attrib.get("script") == "Hans" and font_el.attrib.get("typeface"):
                        theme_fonts[role]["hans"] = font_el.attrib["typeface"]

    return {"name": theme_name, "colors": theme_colors, "fonts": theme_fonts}


def _iter_shapes(shapes):
    for sh in shapes:
        if getattr(sh, "shape_type", None) == 6:  # GROUP
            yield from _iter_shapes(sh.shapes)
        else:
            yield sh


def _extract_fill_hex(fill) -> str | None:
    try:
        if fill.type == 1 and fill.fore_color and fill.fore_color.rgb:
            return _normalize_hex(str(fill.fore_color.rgb))
    except Exception:
        pass
    return None


def _extract_line_hex(line) -> str | None:
    try:
        if line.fill.type == 1 and line.color and line.color.rgb:
            return _normalize_hex(str(line.color.rgb))
    except Exception:
        pass
    return None


def _extract_ea_font(run) -> str | None:
    try:
        rPr = run._r.rPr
        if rPr is not None:
            ea = rPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ea")
            if ea is not None and ea.attrib.get("typeface"):
                return ea.attrib["typeface"]
    except Exception:
        pass
    return None


def _pick_recommended_palette(
    theme_colors: dict[str, str],
    bg_counter: Counter[str],
    fill_counter: Counter[str],
    text_counter: Counter[str],
) -> dict[str, str]:
    """Synthesize a directly usable palette dict from observed + theme colors."""
    # Background light/dark
    bg_light = "#FFFFFF"
    bg_dark = ""
    for c, _ in bg_counter.most_common():
        lum = _luminance(c)
        if lum >= 0.85 and bg_light == "#FFFFFF":
            bg_light = c
        elif lum <= 0.25 and not bg_dark:
            bg_dark = c
    if not bg_dark:
        dk2 = theme_colors.get("dk2")
        dk1 = theme_colors.get("dk1")
        if dk2 and _luminance(dk2) <= 0.35:
            bg_dark = dk2
        elif dk1 and _luminance(dk1) <= 0.25:
            bg_dark = dk1

    # Gather real chromatic brand colors (weighted: observed fills + text, excluding dark grays)
    chroma_scores: Counter[str] = Counter()
    for c, n in fill_counter.items():
        if _is_chromatic(c):
            chroma_scores[c] += n * 2
    for c, n in text_counter.items():
        if _is_chromatic(c):
            chroma_scores[c] += n

    ranked_chroma = [c for c, _ in chroma_scores.most_common()]
    primary = ranked_chroma[0] if ranked_chroma else theme_colors.get("accent1", "#1F5378")

    # Pick accent with distinct hue/luminance from primary
    def _rgb_dist(c1: str, c2: str) -> float:
        h1, h2 = c1.lstrip("#"), c2.lstrip("#")
        return sum((int(h1[i:i+2], 16) - int(h2[i:i+2], 16)) ** 2 for i in (0, 2, 4)) ** 0.5

    accent = ""
    for c in ranked_chroma[1:]:
        if _rgb_dist(c, primary) >= 95:
            accent = c
            break
    if not accent:
        for k in ("accent2", "accent3", "accent4", "accent1"):
            cand = theme_colors.get(k)
            if cand and _is_chromatic(cand) and _rgb_dist(cand, primary) >= 60:
                accent = cand
                break
    if not accent:
        accent = theme_colors.get("accent2", "#F59E0B")

    # Dark text & muted text (prefer neutral/low-chroma grays for muted text)
    dark_texts = [c for c, _ in text_counter.most_common() if _luminance(c) <= 0.35 and c != primary]
    muted_texts = [
        c for c, _ in text_counter.most_common()
        if 0.32 < _luminance(c) <= 0.72 and _chroma(c) <= 0.25 and c not in (primary, accent)
    ]
    text_dark = dark_texts[0] if dark_texts else theme_colors.get("dk1", "#1E293B")
    text_muted = muted_texts[0] if muted_texts else "#64748B"

    # Light tint / surface
    tints = [
        c for c, _ in fill_counter.most_common()
        if 0.88 <= _luminance(c) < 0.995
    ]
    tint_bg = tints[0] if tints else "#F8FAFC"

    result = {
        "bg_light": bg_light,
        "primary": primary,
        "accent": accent,
        "text_dark": text_dark,
        "text_muted": text_muted,
        "tint_bg": tint_bg,
    }
    if bg_dark:
        result["bg_dark"] = bg_dark
    return result


def extract_template_style(pptx_path: Path) -> dict[str, Any]:
    prs = Presentation(str(pptx_path))
    theme = _parse_theme_xml(pptx_path)

    w_in = round(prs.slide_width.inches, 3)
    h_in = round(prs.slide_height.inches, 3)
    w_pt = round(prs.slide_width.pt, 1)
    h_pt = round(prs.slide_height.pt, 1)
    ratio = round(w_in / h_in, 2) if h_in else 0
    aspect = "16:9" if abs(ratio - 1.78) < 0.05 else ("4:3" if abs(ratio - 1.33) < 0.05 else f"{ratio}:1")

    bg_counter: Counter[str] = Counter()
    fill_counter: Counter[str] = Counter()
    line_counter: Counter[str] = Counter()
    text_color_counter: Counter[str] = Counter()
    font_counter: Counter[str] = Counter()
    size_counter: Counter[float] = Counter()

    slide_summaries = []
    has_master_graphics = False

    for master in prs.slide_masters:
        for sh in _iter_shapes(master.shapes):
            has_master_graphics = True
            fc = _extract_fill_hex(sh.fill) if hasattr(sh, "fill") else None
            if fc:
                fill_counter[fc] += 1

    layouts_info = []
    placeholder_layout_count = 0
    for layout in prs.slide_layouts:
        ph_types = [str(ph.placeholder_format.type).split(" ")[0] for ph in layout.placeholders]
        if ph_types:
            placeholder_layout_count += 1
        layouts_info.append({"name": layout.name, "placeholders": ph_types})

    for idx, slide in enumerate(prs.slides, 1):
        bg_hex = _extract_fill_hex(slide.background.fill)
        if bg_hex:
            bg_counter[bg_hex] += 1

        max_pt = 0.0
        shape_count = 0
        has_chart = False
        has_table = False
        has_picture = False
        for sh in _iter_shapes(slide.shapes):
            shape_count += 1
            if getattr(sh, "has_chart", False):
                has_chart = True
            if getattr(sh, "has_table", False):
                has_table = True
            if getattr(sh, "shape_type", None) == 13:  # PICTURE
                has_picture = True

            if hasattr(sh, "fill"):
                fc = _extract_fill_hex(sh.fill)
                if fc:
                    fill_counter[fc] += 1
            if hasattr(sh, "line"):
                lc = _extract_line_hex(sh.line)
                if lc:
                    line_counter[lc] += 1

            if getattr(sh, "has_text_frame", False):
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        fname = _extract_ea_font(r) or r.font.name
                        if fname:
                            font_counter[fname] += 1
                        if r.font.size:
                            pt = round(r.font.size.pt, 1)
                            size_counter[pt] += 1
                            if pt > max_pt:
                                max_pt = pt
                        try:
                            if r.font.color and r.font.color.type == 1 and r.font.color.rgb:
                                tc = _normalize_hex(str(r.font.color.rgb))
                                if tc:
                                    text_color_counter[tc] += 1
                        except Exception:
                            pass

        slide_summaries.append({
            "slide": idx,
            "layout": slide.slide_layout.name,
            "bg": bg_hex or "inherit",
            "shapes": shape_count,
            "max_font_pt": max_pt or None,
            "features": [
                k for k, v in (("chart", has_chart), ("table", has_table), ("picture", has_picture)) if v
            ],
        })

    # Determine dominant font recommendation
    primary_font = (
        font_counter.most_common(1)[0][0]
        if font_counter
        else (
            theme["fonts"].get("minor", {}).get("hans")
            or theme["fonts"].get("minor", {}).get("ea")
            or theme["fonts"].get("minor", {}).get("latin")
            or "微软雅黑"
        )
    )

    sizes_sorted = sorted(size_counter.keys())
    title_sizes = [s for s in sizes_sorted if s >= 18]
    body_sizes = [s for s in sizes_sorted if 10 <= s < 18]

    palette = _pick_recommended_palette(
        theme["colors"], bg_counter, fill_counter, text_color_counter
    )

    template_mode = (
        "layout-placeholders"
        if placeholder_layout_count >= max(1, len(layouts_info) // 2) and has_master_graphics
        else "freeform-shapes"
    )

    return {
        "file": str(pptx_path),
        "slide_count": len(prs.slides),
        "canvas": {
            "width_in": w_in,
            "height_in": h_in,
            "width_pt": w_pt,
            "height_pt": h_pt,
            "aspect": aspect,
        },
        "recommended_palette": palette,
        "recommended_font": primary_font,
        "font_size_hierarchy": {
            "title_pt_candidates": title_sizes[-4:],
            "body_pt_top": [s for s, _ in size_counter.most_common(6) if 10 <= s < 24][:4],
        },
        "theme": theme,
        "observed": {
            "backgrounds": dict(bg_counter.most_common(6)),
            "top_fill_colors": dict(fill_counter.most_common(10)),
            "top_text_colors": dict(text_color_counter.most_common(8)),
            "top_line_colors": dict(line_counter.most_common(6)),
            "top_fonts": dict(font_counter.most_common(6)),
        },
        "template_structure": {
            "mode": template_mode,
            "layout_count": len(layouts_info),
            "layouts": layouts_info[:12],
        },
        "slides": slide_summaries,
    }


def format_markdown(data: dict[str, Any]) -> str:
    c = data["canvas"]
    pal = data["recommended_palette"]
    lines = [
        f"# PPT Template Style Report: {Path(data['file']).name}",
        f"- **Canvas**: {c['width_in']} x {c['height_in']} in ({c['width_pt']} x {c['height_pt']} pt, {c['aspect']}) | **Slides**: {data['slide_count']}",
        f"- **Primary Font**: `{data['recommended_font']}` | **Top Fonts**: {data['observed']['top_fonts']}",
        f"- **Font Sizes**: Titles `{data['font_size_hierarchy']['title_pt_candidates']}` pt | Body `{data['font_size_hierarchy']['body_pt_top']}` pt",
        f"- **Template Mode**: `{data['template_structure']['mode']}` ({data['template_structure']['layout_count']} layouts)",
        "",
        "## Ready-to-Use Palette (copy into build script)",
        "```python",
        f"PALETTE = {json.dumps(pal, indent=4, ensure_ascii=False)}",
        "```",
        "",
        "## Theme Colors (`theme1.xml`)",
        f"- {data['theme']['colors']}",
        "",
        "## Observed Top Colors",
        f"- Backgrounds: {data['observed']['backgrounds']}",
        f"- Fills: {data['observed']['top_fill_colors']}",
        f"- Text: {data['observed']['top_text_colors']}",
        "",
        "## Slide Overview",
    ]
    for s in data["slides"][:20]:
        feat = f" [{','.join(s['features'])}]" if s["features"] else ""
        lines.append(
            f"- Slide {s['slide']:02d}: layout=`{s['layout']}`, bg=`{s['bg']}`, shapes={s['shapes']}, max_pt={s['max_font_pt']}{feat}"
        )
    if len(data["slides"]) > 20:
        lines.append(f"- ... ({len(data['slides']) - 20} more slides)")
    return "\n".join(lines)


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract palette, fonts, and layout style from a PPTX template.")
    parser.add_argument("pptx", type=Path, help="Path to the .pptx template or reference deck")
    parser.add_argument("--json", type=Path, default=None, help="Optional path to save full JSON output")
    args = parser.parse_args()

    if not args.pptx.exists():
        print(f"Error: file not found: {args.pptx}", file=sys.stderr)
        sys.exit(1)

    result = extract_template_style(args.pptx)
    if args.json:
        args.json.parent.mkdir(parents=True, exist_ok=True)
        args.json.write_text(json.dumps(result, indent=2, ensure_ascii=False), encoding="utf-8")

    print(format_markdown(result))


if __name__ == "__main__":
    main()
