"""Convert a 1280x720 HTML/CSS slide page into native editable PowerPoint shapes via Edge + COM."""

from __future__ import annotations

import argparse
import hashlib
import re
import sys
import tempfile
import time
from pathlib import Path
from typing import Any

from playwright.sync_api import sync_playwright

sys.path.insert(0, str(Path(__file__).resolve().parent))
from ppt_live_helpers import (  # noqa: E402
    DEFAULT_FONT,
    MSO_ANCHOR_TOP,
    MSO_FALSE,
    MSO_SHAPE_RECTANGLE,
    MSO_SHAPE_ROUNDED_RECTANGLE,
    MSO_TEXT_ORIENTATION_HORIZONTAL,
    MSO_TRUE,
    PP_ALIGN_CENTER,
    PP_ALIGN_LEFT,
    PP_ALIGN_RIGHT,
    PP_LAYOUT_BLANK,
    connect_ppt,
    create_widescreen_presentation,
    disable_shadow,
    export_slide_png,
    rgb_to_ole,
    set_dual_font,
)

VIEWPORT_W = 1280
VIEWPORT_H = 720
SCALE = 960.0 / VIEWPORT_W  # 0.75 pt per px for 16:9 (960x540 pt)

EXTRACT_JS = r"""
() => {
  const vw = window.innerWidth;
  const vh = window.innerHeight;

  function parseColor(str) {
    if (!str || str === 'transparent') return null;
    const m = str.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/);
    if (!m) return null;
    const a = m[4] === undefined ? 1 : parseFloat(m[4]);
    if (a <= 0.01) return null;
    return { r: +m[1], g: +m[2], b: +m[3], a };
  }

  function parseLinearGradient(bgImg) {
    if (!bgImg || !bgImg.includes('linear-gradient')) return null;
    const colors = [...bgImg.matchAll(/rgba?\([^)]+\)/g)].map(m => parseColor(m[0])).filter(Boolean);
    if (colors.length < 2) return null;
    return { c1: colors[0], c2: colors[colors.length - 1] };
  }

  function isVisible(el, cs) {
    if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity) <= 0.01) return false;
    const r = el.getBoundingClientRect();
    if (r.width <= 0.5 || r.height <= 0.5) return false;
    if (r.right < 0 || r.bottom < 0 || r.left > vw || r.top > vh) return false;
    return true;
  }

  const INLINE_TAGS = new Set(['SPAN', 'STRONG', 'B', 'EM', 'I', 'SMALL', 'CODE', 'A', 'U', 'MARK', 'SUB', 'SUP', 'BR']);

  function hasBlockChild(el) {
    for (const ch of el.children) {
      const tag = ch.tagName;
      if (!INLINE_TAGS.has(tag)) return true;
      const ccs = getComputedStyle(ch);
      if (ccs.display === 'block' || ccs.display === 'flex' || ccs.display === 'grid' || ccs.display === 'inline-block') {
        if (ch.getBoundingClientRect().width > 0 && ch.children.length > 0) return true;
      }
      if (hasBlockChild(ch)) return true;
    }
    return false;
  }

  function collectRuns(node, inheritedStyle, runs) {
    if (node.nodeType === Node.TEXT_NODE) {
      const txt = node.nodeValue.replace(/\s+/g, ' ');
      if (txt.trim().length > 0 || (runs.length > 0 && txt === ' ')) {
        runs.push({
          text: txt,
          color: inheritedStyle.color,
          fontSize: inheritedStyle.fontSize,
          bold: inheritedStyle.bold,
        });
      }
      return;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    if (node.tagName === 'BR') {
      runs.push({ text: '\r', color: inheritedStyle.color, fontSize: inheritedStyle.fontSize, bold: inheritedStyle.bold });
      return;
    }
    if (node.tagName === 'SVG') return;
    const cs = getComputedStyle(node);
    if (cs.display === 'none' || cs.visibility === 'hidden') return;
    const style = {
      color: parseColor(cs.color) || inheritedStyle.color,
      fontSize: parseFloat(cs.fontSize) || inheritedStyle.fontSize,
      bold: (parseInt(cs.fontWeight, 10) >= 600 || cs.fontWeight === 'bold'),
    };
    for (const child of node.childNodes) {
      collectRuns(child, style, runs);
    }
  }

  function trimRuns(runs) {
    if (!runs.length) return [];
    const out = runs.map(r => ({ ...r }));
    out[0].text = out[0].text.replace(/^\s+/, '');
    out[out.length - 1].text = out[out.length - 1].text.replace(/\s+$/, '');
    return out.filter(r => r.text.length > 0);
  }

  const root = document.querySelector('[data-slide]') || document.body;
  const rootCs = getComputedStyle(root);
  const bodyCs = getComputedStyle(document.body);
  const bg = parseColor(rootCs.backgroundColor) || parseColor(bodyCs.backgroundColor) || { r: 255, g: 255, b: 255, a: 1 };

  const items = [];

  function walk(el) {
    if (el.tagName === 'SCRIPT' || el.tagName === 'STYLE' || el.tagName === 'NOSCRIPT') return;
    const cs = getComputedStyle(el);
    if (!isVisible(el, cs)) return;
    const rect = el.getBoundingClientRect();

    // 1. Native Table
    if (el.tagName === 'TABLE') {
      const trs = [...el.querySelectorAll('tr')];
      if (trs.length > 0) {
        const firstCells = [...trs[0].children];
        const colWidths = firstCells.map(c => c.getBoundingClientRect().width);
        const rows = trs.map(tr => {
          const tcs = getComputedStyle(tr);
          const cells = [...tr.children].map(td => {
            const dcs = getComputedStyle(td);
            return {
              text: td.innerText.trim(),
              bg: parseColor(dcs.backgroundColor) || parseColor(tcs.backgroundColor) || { r: 255, g: 255, b: 255, a: 1 },
              color: parseColor(dcs.color) || { r: 30, g: 41, b: 59, a: 1 },
              fontSize: parseFloat(dcs.fontSize) || 13,
              bold: td.tagName === 'TH' || parseInt(dcs.fontWeight, 10) >= 600,
              align: dcs.textAlign,
              borderColor: parseColor(dcs.borderBottomColor) || parseColor(dcs.borderRightColor) || { r: 226, g: 232, b: 240, a: 1 },
            };
          });
          return { height: tr.getBoundingClientRect().height, cells };
        });
        items.push({
          kind: 'table',
          x: rect.left, y: rect.top, w: rect.width, h: rect.height,
          colWidths,
          rows,
        });
      }
      return;
    }

    // 2. Inline SVG Vector Icon / Graphic
    if (el.tagName.toLowerCase() === 'svg') {
      const clone = el.cloneNode(true);
      if (!clone.getAttribute('xmlns')) clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
      const curColor = cs.color || 'rgb(30,41,59)';
      let html = clone.outerHTML.replace(/currentColor/g, curColor);
      items.push({
        kind: 'svg',
        x: rect.left, y: rect.top, w: rect.width, h: rect.height,
        svg: html,
      });
      return;
    }

    // 3. Visual Box (skip root container background itself)
    if (el !== root && el !== document.body && el !== document.documentElement) {
      const fill = parseColor(cs.backgroundColor);
      const grad = parseLinearGradient(cs.backgroundImage);
      const bwTop = parseFloat(cs.borderTopWidth) || 0;
      const bwRight = parseFloat(cs.borderRightWidth) || 0;
      const bwBottom = parseFloat(cs.borderBottomWidth) || 0;
      const bwLeft = parseFloat(cs.borderLeftWidth) || 0;
      const bcTop = bwTop > 0 ? parseColor(cs.borderTopColor) : null;
      const bcRight = bwRight > 0 ? parseColor(cs.borderRightColor) : null;
      const bcBottom = bwBottom > 0 ? parseColor(cs.borderBottomColor) : null;
      const bcLeft = bwLeft > 0 ? parseColor(cs.borderLeftColor) : null;

      const hasUniformBorder = (bwTop > 0 && bwRight > 0 && bwBottom > 0 && bwLeft > 0 && bcTop);
      const hasLeftAccent = (!hasUniformBorder && bwLeft >= 2 && bcLeft);
      const hasTopAccent = (!hasUniformBorder && bwTop >= 2 && bcTop);
      const hasBottomAccent = (!hasUniformBorder && bwBottom >= 2 && bcBottom);

      if (fill || grad || hasUniformBorder || hasLeftAccent || hasTopAccent || hasBottomAccent) {
        const radius = parseFloat(cs.borderTopLeftRadius) || 0;
        items.push({
          kind: 'box',
          x: rect.left, y: rect.top, w: rect.width, h: rect.height,
          fill,
          grad,
          radius,
          border: hasUniformBorder ? { width: bwTop, color: bcTop } : null,
          leftAccent: hasLeftAccent ? { width: bwLeft, color: bcLeft } : null,
          topAccent: hasTopAccent ? { width: bwTop, color: bcTop } : null,
          bottomAccent: hasBottomAccent ? { width: bwBottom, color: bcBottom } : null,
        });
      }
    }

    // 4. Leaf Text Block (avoid double-reading parent + inline spans)
    const rawText = (el.innerText || '').trim();
    if (rawText.length > 0 && !hasBlockChild(el)) {
      const baseStyle = {
        color: parseColor(cs.color) || { r: 30, g: 41, b: 59, a: 1 },
        fontSize: parseFloat(cs.fontSize) || 14,
        bold: parseInt(cs.fontWeight, 10) >= 600 || cs.fontWeight === 'bold',
      };
      const runs = [];
      collectRuns(el, baseStyle, runs);
      const cleanRuns = trimRuns(runs);
      if (cleanRuns.length > 0) {
        const padL = parseFloat(cs.paddingLeft) || 0;
        const padR = parseFloat(cs.paddingRight) || 0;
        const padT = parseFloat(cs.paddingTop) || 0;
        const padB = parseFloat(cs.paddingBottom) || 0;
        const lhPx = parseFloat(cs.lineHeight);
        const fsPx = parseFloat(cs.fontSize) || 14;
        const lineSpacing = (!isNaN(lhPx) && fsPx > 0) ? Math.max(1.0, Math.min(1.8, lhPx / fsPx)) : 1.2;
        items.push({
          kind: 'text',
          x: rect.left + padL,
          y: rect.top + padT,
          w: Math.max(10, rect.width - padL - padR),
          h: Math.max(10, rect.height - padT - padB),
          align: cs.textAlign,
          lineSpacing,
          runs: cleanRuns,
        });
      }
      return; // do not walk inline text children again
    }

    for (const ch of el.children) {
      walk(ch);
    }
  }

  walk(root);
  return { vw, vh, bg, items };
}
"""


def _c_ole(c: dict[str, Any]) -> int:
    return rgb_to_ole(int(c["r"]), int(c["g"]), int(c["b"]))


def _align_const(align_str: str) -> int:
    if align_str in ("center", "-webkit-center"):
        return PP_ALIGN_CENTER
    if align_str in ("right", "end"):
        return PP_ALIGN_RIGHT
    return PP_ALIGN_LEFT


def extract_html_model(html_path: Path) -> dict[str, Any]:
    """Render HTML via local Edge in Playwright and extract exact pixel geometry & styles."""
    uri = html_path.resolve().as_uri()
    with sync_playwright() as p:
        try:
            browser = p.chromium.launch(channel="msedge", headless=True)
        except Exception:
            browser = p.chromium.launch(headless=True)
        page = browser.new_page(viewport={"width": VIEWPORT_W, "height": VIEWPORT_H})
        page.goto(uri, wait_until="load")
        html_raw = html_path.read_text(encoding="utf-8", errors="ignore")
        if "http://" in html_raw or "https://" in html_raw:
            try:
                page.wait_for_load_state("networkidle", timeout=1500)
            except Exception:
                pass
        page.wait_for_timeout(80)
        model = page.evaluate(EXTRACT_JS)
        browser.close()
    return model


def _draw_box(slide, item: dict[str, Any]) -> None:
    x, y, w, h = item["x"] * SCALE, item["y"] * SCALE, item["w"] * SCALE, item["h"] * SCALE
    if w <= 0.5 or h <= 0.5:
        return
    radius_px = float(item.get("radius") or 0)
    radius_pt = radius_px * SCALE
    min_dim = max(1.0, min(w, h))

    if radius_pt >= 1.5:
        shp = slide.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECTANGLE, x, y, w, h)
        shp.Adjustments[1] = min(0.5, radius_pt / min_dim)
    else:
        shp = slide.Shapes.AddShape(MSO_SHAPE_RECTANGLE, x, y, w, h)

    fill = item.get("fill")
    grad = item.get("grad")
    if grad:
        shp.Fill.TwoColorGradient(1, 1)  # msoGradientHorizontal
        shp.Fill.GradientStops(1).Color.RGB = _c_ole(grad["c1"])
        shp.Fill.GradientStops(2).Color.RGB = _c_ole(grad["c2"])
    elif fill:
        shp.Fill.Solid()
        shp.Fill.ForeColor.RGB = _c_ole(fill)
        if fill["a"] < 0.99:
            shp.Fill.Transparency = max(0.0, min(0.95, 1.0 - fill["a"]))
    else:
        shp.Fill.Visible = MSO_FALSE

    border = item.get("border")
    if border:
        shp.Line.Visible = MSO_TRUE
        shp.Line.ForeColor.RGB = _c_ole(border["color"])
        shp.Line.Weight = max(0.5, border["width"] * SCALE)
    else:
        shp.Line.Visible = MSO_FALSE
    disable_shadow(shp)

    # Single-side accent borders (e.g. CSS border-left highlight)
    la = item.get("leftAccent")
    if la:
        bw = max(1.5, la["width"] * SCALE)
        bar = slide.Shapes.AddShape(MSO_SHAPE_RECTANGLE, x, y, bw, h)
        bar.Fill.Solid()
        bar.Fill.ForeColor.RGB = _c_ole(la["color"])
        bar.Line.Visible = MSO_FALSE
        disable_shadow(bar)

    ta = item.get("topAccent")
    if ta:
        bh = max(1.5, ta["width"] * SCALE)
        bar = slide.Shapes.AddShape(MSO_SHAPE_RECTANGLE, x, y, w, bh)
        bar.Fill.Solid()
        bar.Fill.ForeColor.RGB = _c_ole(ta["color"])
        bar.Line.Visible = MSO_FALSE
        disable_shadow(bar)

    ba = item.get("bottomAccent")
    if ba:
        bh = max(1.5, ba["width"] * SCALE)
        bar = slide.Shapes.AddShape(MSO_SHAPE_RECTANGLE, x, y + h - bh, w, bh)
        bar.Fill.Solid()
        bar.Fill.ForeColor.RGB = _c_ole(ba["color"])
        bar.Line.Visible = MSO_FALSE
        disable_shadow(bar)


def _draw_text(slide, item: dict[str, Any], *, force_bold: bool = True) -> None:
    x, y, w, h = item["x"] * SCALE, item["y"] * SCALE, item["w"] * SCALE, item["h"] * SCALE
    # Add slight horizontal slack (+4pt) to prevent PowerPoint font metric early wrapping
    tb = slide.Shapes.AddTextbox(MSO_TEXT_ORIENTATION_HORIZONTAL, x - 1, y - 1, w + 6, h + 4)
    tf = tb.TextFrame
    tf.WordWrap = MSO_TRUE
    tf.MarginLeft = 1
    tf.MarginRight = 1
    tf.MarginTop = 0
    tf.MarginBottom = 0
    tf.VerticalAnchor = MSO_ANCHOR_TOP

    runs = item["runs"]
    full_text = "".join(r["text"] for r in runs)
    tr = tf.TextRange
    tr.Text = full_text

    align = _align_const(item.get("align", "left"))
    ls = float(item.get("lineSpacing", 1.2))
    for p_idx in range(1, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(p_idx)
        p.ParagraphFormat.Alignment = align
        p.ParagraphFormat.SpaceWithin = ls

    cursor = 1
    for r in runs:
        length = len(r["text"])
        if length > 0 and r["text"] != "\r":
            seg = tr.Characters(cursor, length)
            seg.Font.Name = DEFAULT_FONT
            seg.Font.NameFarEast = DEFAULT_FONT
            seg.Font.Size = max(7.0, round(r["fontSize"] * SCALE, 1))
            seg.Font.Bold = MSO_TRUE if (force_bold or r["bold"]) else MSO_FALSE
            seg.Font.Color.RGB = _c_ole(r["color"])
        cursor += length


def _draw_table(slide, item: dict[str, Any], *, force_bold: bool = True) -> None:
    rows = item["rows"]
    if not rows:
        return
    n_rows = len(rows)
    n_cols = len(rows[0]["cells"])
    col_widths = [max(20.0, w * SCALE) for w in item["colWidths"]]
    if len(col_widths) != n_cols:
        col_widths = [(item["w"] * SCALE) / n_cols] * n_cols

    x, y = item["x"] * SCALE, item["y"] * SCALE
    total_w = sum(col_widths)
    total_h = sum(max(16.0, r["height"] * SCALE) for r in rows)
    tbl_shape = slide.Shapes.AddTable(n_rows, n_cols, x, y, total_w, total_h)
    table = tbl_shape.table if hasattr(tbl_shape, "table") else tbl_shape.Table

    for c_idx, cw in enumerate(col_widths, start=1):
        table.Columns(c_idx).Width = cw

    for r_idx, row in enumerate(rows, start=1):
        table.Rows(r_idx).Height = max(16.0, row["height"] * SCALE)
        for c_idx, cell_data in enumerate(row["cells"][:n_cols], start=1):
            cell = table.Cell(r_idx, c_idx)
            shp = cell.Shape
            shp.Fill.Solid()
            shp.Fill.ForeColor.RGB = _c_ole(cell_data["bg"])
            tf = shp.TextFrame
            tf.MarginLeft = 6
            tf.MarginRight = 6
            tf.MarginTop = 3
            tf.MarginBottom = 3
            tr = tf.TextRange
            tr.Text = cell_data["text"]
            for p_idx in range(1, tr.Paragraphs().Count + 1):
                p = tr.Paragraphs(p_idx)
                p.ParagraphFormat.Alignment = _align_const(cell_data["align"])
                p.ParagraphFormat.SpaceWithin = 1.15
                set_dual_font(
                    p.Font,
                    size=max(7.5, round(cell_data["fontSize"] * SCALE, 1)),
                    bold=(force_bold or cell_data["bold"]),
                    color_hex="#{:02X}{:02X}{:02X}".format(
                        int(cell_data["color"]["r"]),
                        int(cell_data["color"]["g"]),
                        int(cell_data["color"]["b"]),
                    ),
                )
            b_ole = _c_ole(cell_data["borderColor"])
            for b_idx in (1, 2, 3, 4):
                b = cell.Borders(b_idx)
                b.ForeColor.RGB = b_ole
                b.Weight = 0.75


def _draw_svg(slide, item: dict[str, Any]) -> None:
    x, y, w, h = item["x"] * SCALE, item["y"] * SCALE, item["w"] * SCALE, item["h"] * SCALE
    svg_text = item["svg"]
    key = hashlib.md5(svg_text.encode("utf-8")).hexdigest()[:12]
    svg_path = Path(tempfile.gettempdir()) / f"html2ppt_svg_{key}.svg"
    if not svg_path.exists():
        svg_path.write_text(svg_text, encoding="utf-8")
    slide.Shapes.AddPicture(
        str(svg_path), LinkToFile=MSO_FALSE, SaveWithDocument=MSO_TRUE, Left=x, Top=y, Width=w, Height=h
    )


def html_to_ppt(
    html_path: Path,
    *,
    out_pptx: Path | None = None,
    preview_png: Path | None = None,
    active_slide: bool = False,
    keep_open: bool = False,
    force_bold: bool = True,
) -> None:
    """Convert an HTML slide into native PowerPoint elements via Edge + COM."""
    t0 = time.perf_counter()
    model = extract_html_model(html_path)
    t_extract = time.perf_counter()

    app = connect_ppt(visible=True)
    app.StartNewUndoEntry()

    created_pres = False
    if active_slide and app.Presentations.Count > 0:
        pres = app.ActivePresentation
        slide = app.ActiveWindow.View.Slide
    else:
        pres = create_widescreen_presentation(app, with_window=True)
        slide = pres.Slides.Add(1, PP_LAYOUT_BLANK)
        created_pres = True

    slide.FollowMasterBackground = MSO_FALSE
    slide.Background.Fill.Solid()
    slide.Background.Fill.ForeColor.RGB = _c_ole(model["bg"])

    for item in model["items"]:
        kind = item["kind"]
        if kind == "box":
            _draw_box(slide, item)
        elif kind == "table":
            _draw_table(slide, item, force_bold=force_bold)
        elif kind == "svg":
            _draw_svg(slide, item)
        elif kind == "text":
            _draw_text(slide, item, force_bold=force_bold)

    t_draw = time.perf_counter()

    if preview_png:
        export_slide_png(slide, preview_png)
    if out_pptx:
        out_pptx.parent.mkdir(parents=True, exist_ok=True)
        pres.SaveAs(str(out_pptx.resolve()))

    if created_pres and not keep_open:
        pres.Close()
        if app.Presentations.Count == 0:
            app.Quit()

    t_end = time.perf_counter()
    print(
        f"Converted {len(model['items'])} elements | "
        f"Extract={t_extract - t0:.2f}s, DrawCOM={t_draw - t_extract:.2f}s, "
        f"Save/Export={t_end - t_draw:.2f}s, Total={t_end - t0:.2f}s"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert 1280x720 HTML to native PowerPoint.")
    parser.add_argument("html", type=Path, help="Input HTML file (1280x720 layout)")
    parser.add_argument("--out", type=Path, default=None, help="Output .pptx path")
    parser.add_argument("--png", type=Path, default=None, help="Optional PNG preview output")
    parser.add_argument("--active", action="store_true", help="Draw directly onto active PowerPoint slide")
    parser.add_argument("--keep-open", action="store_true", help="Keep PowerPoint window open after creation")
    parser.add_argument("--preserve-weight", action="store_true", help="Keep original CSS font-weight instead of forcing all text bold")
    args = parser.parse_args()
    html_to_ppt(
        args.html,
        out_pptx=args.out,
        preview_png=args.png,
        active_slide=args.active,
        keep_open=args.keep_open,
        force_bold=not args.preserve_weight,
    )


if __name__ == "__main__":
    main()
