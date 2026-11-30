"""Reusable Windows COM building blocks (v2.0) for fast live PowerPoint creation."""

from __future__ import annotations

import hashlib
import tempfile
import urllib.parse
import urllib.request
from pathlib import Path
import win32com.client as win32

# MS Office / PowerPoint COM constants
MSO_SHAPE_RECTANGLE = 1
MSO_SHAPE_ROUNDED_RECTANGLE = 5
MSO_SHAPE_OVAL = 9
MSO_SHAPE_RIGHT_ARROW = 33
MSO_SHAPE_STRIPED_RIGHT_ARROW = 49
MSO_SHAPE_NOTCHED_RIGHT_ARROW = 50
MSO_TEXT_ORIENTATION_HORIZONTAL = 1
MSO_SEND_TO_BACK = 1
MSO_ANCHOR_TOP = 1
MSO_ANCHOR_MIDDLE = 3
MSO_TRUE = -1
MSO_FALSE = 0
MSO_ALIGN_MIDDLES = 4
PP_AUTO_SIZE_SHAPE_TO_FIT_TEXT = 1
PP_LAYOUT_BLANK = 12
PP_ALIGN_LEFT = 1
PP_ALIGN_CENTER = 2
PP_ALIGN_RIGHT = 3

# Standard 16:9 PowerPoint canvas dimensions in points (13.333 x 7.5 in)
SLIDE_W = 960.0
SLIDE_H = 540.0

DEFAULT_FONT = "微软雅黑"

# Built-in offline vector SVG icons (zero network delay)
BUILTIN_SVGS: dict[str, str] = {
    "clock": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="9.5"/><polyline points="12 7 12 12 15.5 14"/></svg>'
    ),
    "star": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="{c}">'
        '<path d="M12 2.5l2.9 5.9 6.5.9-4.7 4.6 1.1 6.5L12 17.3l-5.8 3.1 1.1-6.5-4.7-4.6 6.5-.9z"/></svg>'
    ),
    "table": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">'
        '<rect x="3" y="4" width="18" height="16" rx="2.5"/>'
        '<line x1="3" y1="10" x2="21" y2="10"/>'
        '<line x1="9.5" y1="10" x2="9.5" y2="20"/>'
        '<line x1="15.5" y1="10" x2="15.5" y2="20"/></svg>'
    ),
    "lightbulb": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M9 18h6M10 21h4M12 3a6 6 0 0 0-3.8 10.6c.7.6 1.2 1.5 1.3 2.4h5c.1-.9.6-1.8 1.3-2.4A6 6 0 0 0 12 3z"/></svg>'
    ),
    "chevron": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round">'
        '<polyline points="9 6 15 12 9 18"/></svg>'
    ),
    "check": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="9.5"/><polyline points="8.5 12.5 11 15 16 9.5"/></svg>'
    ),
    "warning": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M10.3 3.9L1.8 18.2A2 2 0 0 0 3.5 21h17a2 2 0 0 0 1.7-2.8L13.7 3.9a2 2 0 0 0-3.4 0z"/>'
        '<line x1="12" y1="9.5" x2="12" y2="13.5"/><circle cx="12" cy="17" r="0.8" fill="{c}"/></svg>'
    ),
    "chart": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">'
        '<line x1="4" y1="20" x2="20" y2="20"/>'
        '<rect x="6" y="12" width="3" height="8" rx="1"/>'
        '<rect x="11" y="7" width="3" height="13" rx="1"/>'
        '<rect x="16" y="4" width="3" height="16" rx="1"/></svg>'
    ),
    "trend": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">'
        '<polyline points="3 17 9 11 13 15 21 7"/><polyline points="15 7 21 7 21 13"/></svg>'
    ),
    "users": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="9" cy="8" r="3.5"/><path d="M3 19.5c0-3 2.7-5 6-5s6 2 6 5"/>'
        '<circle cx="16.5" cy="9" r="2.5"/><path d="M16.5 14.5c2.4.2 4.5 1.8 4.5 4.5"/></svg>'
    ),
    "target": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.5" fill="{c}"/></svg>'
    ),
    "layers": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">'
        '<polygon points="12 3 21 8 12 13 3 8 12 3"/>'
        '<polyline points="3 12.5 12 17.5 21 12.5"/><polyline points="3 17 12 22 21 17"/></svg>'
    ),
    "doc": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/>'
        '<polyline points="14 3 14 9 20 9"/><line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="14" y2="17"/></svg>'
    ),
    "shield": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M12 3l8 3.5v5.5c0 4.8-3.4 8.7-8 10-4.6-1.3-8-5.2-8-10V6.5L12 3z"/>'
        '<polyline points="9 12 11 14 15.5 9.5"/></svg>'
    ),
    "info": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="9.5"/><line x1="12" y1="11" x2="12" y2="16"/>'
        '<circle cx="12" cy="8" r="0.8" fill="{c}"/></svg>'
    ),
    "arrow_right": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="{c}" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round">'
        '<line x1="4" y1="12" x2="19" y2="12"/><polyline points="13 6 19 12 13 18"/></svg>'
    ),
}


def rgb_to_ole(r: int, g: int, b: int) -> int:
    """Convert 0-255 RGB values to PowerPoint OLE BGR integer color."""
    return r + (g << 8) + (b << 16)


def hex_to_ole(hex_color: str) -> int:
    """Convert '#RRGGBB' or 'RRGGBB' hex string to PowerPoint OLE BGR color."""
    h = hex_color.lstrip("#")
    return rgb_to_ole(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def disable_shadow(shape) -> None:
    """Disable default PowerPoint drop shadow on an auto-shape."""
    try:
        shape.Shadow.Visible = MSO_FALSE
    except Exception:
        shape.Shadow.Type = 0


def connect_ppt(visible: bool = True):
    """Attach to a running PowerPoint instance or start a new one."""
    try:
        app = win32.GetActiveObject("PowerPoint.Application")
    except Exception:
        app = win32.Dispatch("PowerPoint.Application")
    app.Visible = MSO_TRUE if visible else MSO_FALSE
    return app


def create_widescreen_presentation(app, with_window: bool = True):
    """Create a blank 16:9 (960 x 540 pt) presentation."""
    pres = app.Presentations.Add(WithWindow=MSO_TRUE if with_window else MSO_FALSE)
    pres.PageSetup.SlideWidth = SLIDE_W
    pres.PageSetup.SlideHeight = SLIDE_H
    return pres


def set_dual_font(
    font_obj,
    size: float = 13,
    bold: bool = True,
    color_hex: str = "#1E293B",
    name: str = DEFAULT_FONT,
) -> None:
    """Set both Latin and FarEast fonts so Chinese never falls back to DengXian (bold by default)."""
    font_obj.Name = name
    font_obj.NameFarEast = name
    font_obj.Size = size
    font_obj.Bold = MSO_TRUE if bold else MSO_FALSE
    font_obj.Color.RGB = hex_to_ole(color_hex)


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    *,
    font_size: float = 13,
    bold: bool = True,
    color_hex: str = "#1E293B",
    align: int = PP_ALIGN_LEFT,
    line_spacing: float = 1.2,
    space_after: float = 4,
    anchor: int = MSO_ANCHOR_TOP,
    font_name: str = DEFAULT_FONT,
):
    """Add a cleanly formatted horizontal textbox with dual fonts."""
    tb = slide.Shapes.AddTextbox(MSO_TEXT_ORIENTATION_HORIZONTAL, left, top, width, height)
    tf = tb.TextFrame
    tf.WordWrap = MSO_TRUE
    tf.MarginLeft = 2
    tf.MarginRight = 2
    tf.MarginTop = 2
    tf.MarginBottom = 2
    tf.VerticalAnchor = anchor
    tr = tf.TextRange
    tr.Text = text
    for i in range(1, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(i)
        p.ParagraphFormat.Alignment = align
        p.ParagraphFormat.SpaceWithin = line_spacing
        p.ParagraphFormat.SpaceAfter = space_after
        set_dual_font(p.Font, size=font_size, bold=bold, color_hex=color_hex, name=font_name)
    return tb


def add_card_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    bg_hex: str = "#FFFFFF",
    border_hex: str | None = "#D5DFE8",
    border_weight: float = 1.0,
    radius: float = 0.04,
):
    """Draw a flat modern card container (rounded or sharp rectangle) without shadow."""
    shape_type = MSO_SHAPE_ROUNDED_RECTANGLE if radius > 0 else MSO_SHAPE_RECTANGLE
    card = slide.Shapes.AddShape(shape_type, left, top, width, height)
    if radius > 0:
        card.Adjustments[1] = radius
    card.Fill.Solid()
    card.Fill.ForeColor.RGB = hex_to_ole(bg_hex)
    if border_hex:
        card.Line.Visible = MSO_TRUE
        card.Line.ForeColor.RGB = hex_to_ole(border_hex)
        card.Line.Weight = border_weight
    else:
        card.Line.Visible = MSO_FALSE
    disable_shadow(card)
    return card


def add_pill_badge(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    *,
    bg_hex: str = "#007FB4",
    border_hex: str | None = None,
    text_hex: str = "#FFFFFF",
    font_size: float = 10.5,
    bold: bool = True,
    align: int = PP_ALIGN_CENTER,
    margin_left: float = 10,
    margin_right: float = 10,
):
    """Draw a fully rounded pill badge (Adjustments[1] = 0.5)."""
    pill = slide.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECTANGLE, left, top, width, height)
    pill.Adjustments[1] = 0.5
    pill.Fill.Solid()
    pill.Fill.ForeColor.RGB = hex_to_ole(bg_hex)
    if border_hex:
        pill.Line.Visible = MSO_TRUE
        pill.Line.ForeColor.RGB = hex_to_ole(border_hex)
        pill.Line.Weight = 1.0
    else:
        pill.Line.Visible = MSO_FALSE
    disable_shadow(pill)

    tf = pill.TextFrame
    tf.WordWrap = MSO_TRUE
    tf.VerticalAnchor = MSO_ANCHOR_MIDDLE
    tf.MarginLeft = margin_left
    tf.MarginRight = margin_right
    tf.MarginTop = 2
    tf.MarginBottom = 2
    tr = tf.TextRange
    tr.Text = text
    tr.ParagraphFormat.Alignment = align
    set_dual_font(tr.Font, size=font_size, bold=bold, color_hex=text_hex)
    return pill


def add_header_banner(
    slide,
    title: str,
    *,
    badge_text: str = "",
    bg_hex: str = "#1F5378",
    accent_hex: str = "#5FA7D7",
    badge_bg_hex: str = "#007FB4",
    left: float = 28,
    top: float = 16,
    width: float = 904,
    height: float = 46,
) -> None:
    """Draw a top banner with a left accent stripe, left-aligned title, and optional pill."""
    accent_w = 7.0
    accent = slide.Shapes.AddShape(MSO_SHAPE_RECTANGLE, left, top, accent_w, height)
    accent.Fill.Solid()
    accent.Fill.ForeColor.RGB = hex_to_ole(accent_hex)
    accent.Line.Visible = MSO_FALSE
    disable_shadow(accent)

    bar = slide.Shapes.AddShape(
        MSO_SHAPE_RECTANGLE, left + accent_w, top, width - accent_w, height
    )
    bar.Fill.Solid()
    bar.Fill.ForeColor.RGB = hex_to_ole(bg_hex)
    bar.Line.Visible = MSO_FALSE
    disable_shadow(bar)

    tf = bar.TextFrame
    tf.VerticalAnchor = MSO_ANCHOR_MIDDLE
    tf.MarginLeft = 18
    tf.MarginRight = 200 if badge_text else 18
    tr = tf.TextRange
    tr.Text = title
    tr.ParagraphFormat.Alignment = PP_ALIGN_LEFT
    set_dual_font(tr.Font, size=19.5, bold=True, color_hex="#FFFFFF")

    if badge_text:
        pill_w = min(210.0, max(130.0, len(badge_text) * 11.5 + 24))
        add_pill_badge(
            slide,
            left + width - pill_w - 14,
            top + (height - 26) / 2,
            pill_w,
            26,
            badge_text,
            bg_hex=badge_bg_hex,
            border_hex=accent_hex,
            font_size=10.5,
        )


def add_left_accent_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    accent_hex: str,
    title: str,
    bullets: list[str],
    *,
    line_w: float = 12.0,
    card_bg_hex: str = "#F8FAFC",
    border_hex: str = "#D7E0EA",
    title_hex: str = "#1F5378",
    body_hex: str = "#2D3748",
    title_size: float = 16,
    body_size: float = 12.5,
    body_bold: bool = True,
    font_name: str = DEFAULT_FONT,
):
    """Draw a CSS left-border rounded card using capsule + rectangle overlay and group them."""
    shp_line = slide.Shapes.AddShape(
        MSO_SHAPE_ROUNDED_RECTANGLE, left, top, line_w, height
    )
    shp_line.Adjustments[1] = 0.5
    shp_line.Fill.Solid()
    shp_line.Fill.ForeColor.RGB = hex_to_ole(accent_hex)
    shp_line.Line.Visible = MSO_FALSE
    disable_shadow(shp_line)
    shp_line.ZOrder(MSO_SEND_TO_BACK)

    card_left = left + (line_w / 3.0)
    card_width = width - (line_w / 3.0)
    shp_card = slide.Shapes.AddShape(
        MSO_SHAPE_RECTANGLE, card_left, top, card_width, height
    )
    shp_card.Fill.Solid()
    shp_card.Fill.ForeColor.RGB = hex_to_ole(card_bg_hex)
    shp_card.Line.Visible = MSO_TRUE
    shp_card.Line.ForeColor.RGB = hex_to_ole(border_hex)
    shp_card.Line.Weight = 1.0
    disable_shadow(shp_card)

    tf = shp_card.TextFrame
    tf.WordWrap = MSO_TRUE
    tf.MarginLeft = 18
    tf.MarginRight = 16
    tf.MarginTop = 14
    tf.MarginBottom = 12
    tf.VerticalAnchor = MSO_ANCHOR_TOP

    tr = tf.TextRange
    tr.Text = title + ("\r" + "\r".join(f"\u2022  {b}" for b in bullets) if bullets else "")

    p_title = tr.Paragraphs(1)
    p_title.ParagraphFormat.Alignment = PP_ALIGN_LEFT
    p_title.ParagraphFormat.SpaceWithin = 1.2
    p_title.ParagraphFormat.SpaceAfter = 8
    set_dual_font(p_title.Font, size=title_size, bold=True, color_hex=title_hex, name=font_name)

    for i in range(2, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(i)
        p.ParagraphFormat.Alignment = PP_ALIGN_LEFT
        p.ParagraphFormat.SpaceWithin = 1.2
        p.ParagraphFormat.SpaceAfter = 6
        set_dual_font(p.Font, size=body_size, bold=body_bold, color_hex=body_hex, name=font_name)

    return slide.Shapes.Range([shp_line.Name, shp_card.Name]).Group()


def add_styled_table(
    slide,
    left: float,
    top: float,
    col_widths: list[float],
    headers: list[str],
    rows: list[list[str]],
    *,
    style: str = "modern",
    header_height: float = 28.0,
    row_height: float = 26.0,
    header_bg_hex: str = "#007FB4",
    header_fg_hex: str | None = None,
    row_odd_hex: str = "#F8FBFD",
    row_even_hex: str = "#EEF4F9",
    border_hex: str = "#FFFFFF",
    rule_hex: str = "#1E293B",
    top_weight: float = 1.0,
    header_rule_weight: float = 0.5,
    bottom_weight: float = 1.0,
    inner_dash: bool = True,
    inner_dash_weight: float = 0.25,
    inner_dash_hex: str = "#000000",
    col_aligns: list[int] | None = None,
    highlight_cols: dict[int, tuple[str, str, str, bool]] | None = None,
    font_size: float = 11.5,
    header_font_size: float = 12.0,
    body_bold: bool = True,
):
    """Build a native PowerPoint table via COM with clean borders and dual fonts.

    style:
      - "modern" (default): solid colored header + subtle zebra rows + crisp cell borders.
      - "three_line": academic 3-line table (No Style/No Grid base so zero white gaps;
        1.0pt top/bottom rules, 0.5pt header bottom rule, 0.25pt dashed inner row dividers by default).
    highlight_cols maps 0-based column index -> (odd_bg_hex, even_bg_hex, text_hex, bold).
    """
    n_rows = 1 + len(rows)
    n_cols = len(headers)
    total_w = sum(col_widths)
    total_h = header_height + row_height * len(rows)
    is_three = style == "three_line"

    tbl_shape = slide.Shapes.AddTable(n_rows, n_cols, left, top, total_w, total_h)
    table = tbl_shape.table if hasattr(tbl_shape, "table") else tbl_shape.Table
    # Strip PowerPoint's default table theme ('Medium Style 2') which injects 1pt white cell borders
    try:
        table.ApplyStyle("{2D5ABB26-0587-4C30-8999-92F81FD0307C}", True)  # No Style, No Grid
        table.FirstRow = MSO_FALSE
        table.HorizBanding = MSO_FALSE
        table.VertBanding = MSO_FALSE
    except Exception:
        pass

    for idx, w in enumerate(col_widths, start=1):
        table.Columns(idx).Width = w

    aligns = col_aligns or ([PP_ALIGN_CENTER] * n_cols if is_three else [PP_ALIGN_LEFT] * n_cols)
    border_ole = hex_to_ole(border_hex)
    rule_ole = hex_to_ole(rule_hex)
    dash_ole = hex_to_ole(inner_dash_hex)

    def _hide_border(b) -> None:
        try:
            b.Transparency = 1.0
        except Exception:
            pass
        try:
            b.Visible = MSO_FALSE
        except Exception:
            pass

    def _set_border(b, color_ole: int, weight: float, dashed: bool = False) -> None:
        try:
            b.Visible = MSO_TRUE
        except Exception:
            pass
        try:
            b.Transparency = 0.0
        except Exception:
            pass
        b.ForeColor.RGB = color_ole
        b.Weight = weight
        try:
            b.DashStyle = 4 if dashed else 1  # 4=msoLineDash, 1=msoLineSolid
        except Exception:
            pass

    def _style_cell(
        cell,
        text: str,
        bg_hex: str,
        fg_hex: str,
        size: float,
        bold: bool,
        align: int,
        row_num: int,
    ) -> None:
        shp = cell.Shape
        shp.Fill.Solid()
        shp.Fill.ForeColor.RGB = hex_to_ole(bg_hex)
        tf = shp.TextFrame
        tf.VerticalAnchor = MSO_ANCHOR_MIDDLE
        tf.MarginLeft = 8
        tf.MarginRight = 8
        tf.MarginTop = 3
        tf.MarginBottom = 3
        tr = tf.TextRange
        tr.Text = text
        for p_idx in range(1, tr.Paragraphs().Count + 1):
            p = tr.Paragraphs(p_idx)
            p.ParagraphFormat.Alignment = align
            p.ParagraphFormat.SpaceWithin = 1.15
            set_dual_font(p.Font, size=size, bold=bold, color_hex=fg_hex)

        if is_three:
            # 1=top, 2=left, 3=bottom, 4=right
            # Note: Row(r).TopBorder is the SAME shared edge as Row(r-1).BottomBorder,
            # so only touch Borders(1) on row 1 — never overwrite previous row's bottom rule/dash!
            _hide_border(cell.Borders(2))
            _hide_border(cell.Borders(4))
            if row_num == 1:
                _set_border(cell.Borders(1), rule_ole, top_weight)
                _set_border(cell.Borders(3), rule_ole, header_rule_weight)
            elif row_num == n_rows:
                _set_border(cell.Borders(3), rule_ole, bottom_weight)
            else:
                if inner_dash:
                    _set_border(cell.Borders(3), dash_ole, inner_dash_weight, dashed=True)
                else:
                    _hide_border(cell.Borders(3))
        else:
            for b_idx in (1, 2, 3, 4):
                _set_border(cell.Borders(b_idx), border_ole, 1.0)

    eff_header_bg = "#F1F5F9" if (is_three and header_bg_hex == "#007FB4") else header_bg_hex
    eff_header_fg = header_fg_hex or ("#1E293B" if is_three else "#FFFFFF")
    eff_odd = "#FFFFFF" if (is_three and row_odd_hex == "#F8FBFD") else row_odd_hex
    eff_even = "#F4F8FD" if (is_three and row_even_hex == "#EEF4F9") else row_even_hex

    table.Rows(1).Height = header_height
    for c_idx, h_text in enumerate(headers):
        _style_cell(
            table.Cell(1, c_idx + 1), h_text, eff_header_bg, eff_header_fg,
            header_font_size, True, aligns[c_idx], row_num=1,
        )

    for r_idx, row in enumerate(rows, start=2):
        table.Rows(r_idx).Height = row_height
        is_odd = (r_idx % 2 == 0)
        for c_idx, val in enumerate(row):
            if highlight_cols and c_idx in highlight_cols:
                odd_bg, even_bg, fg_hex, is_bold = highlight_cols[c_idx]
                bg_hex = odd_bg if is_odd else even_bg
            else:
                bg_hex = eff_odd if is_odd else eff_even
                fg_hex = "#1E293B"
                is_bold = body_bold
            _style_cell(
                table.Cell(r_idx, c_idx + 1), val, bg_hex, fg_hex,
                font_size, is_bold, aligns[c_idx], row_num=r_idx,
            )

    return tbl_shape


def add_timeline(
    slide,
    left: float,
    top: float,
    width: float,
    nodes: list[tuple[str, str]],
    *,
    rail_hex: str = "#CBE2F0",
    node_hex: str = "#007FB4",
    highlight_idx: int | None = None,
    highlight_hex: str = "#F59E0B",
) -> None:
    """Draw a horizontal milestone timeline with circular nodes and labels."""
    count = len(nodes)
    if count == 0:
        return
    rail_y = top + 20
    pad_x = 46.0
    span_w = max(80.0, width - pad_x * 2)
    rail = slide.Shapes.AddShape(MSO_SHAPE_RECTANGLE, left + pad_x, rail_y, span_w, 4)
    rail.Fill.Solid()
    rail.Fill.ForeColor.RGB = hex_to_ole(rail_hex)
    rail.Line.Visible = MSO_FALSE
    disable_shadow(rail)

    step = span_w / max(1, count - 1)
    for idx, (year_label, desc_label) in enumerate(nodes):
        cx = left + pad_x + (step * idx if count > 1 else span_w / 2)
        is_hi = highlight_idx == idx
        color = highlight_hex if is_hi else node_hex
        dia = 18.0 if is_hi else 14.0
        dot = slide.Shapes.AddShape(
            MSO_SHAPE_OVAL, cx - dia / 2, rail_y + 2 - dia / 2, dia, dia
        )
        dot.Fill.Solid()
        dot.Fill.ForeColor.RGB = hex_to_ole(color)
        dot.Line.Visible = MSO_TRUE
        dot.Line.ForeColor.RGB = hex_to_ole("#FFFFFF")
        dot.Line.Weight = 2.0
        disable_shadow(dot)

        add_textbox(
            slide,
            cx - 56,
            top - 6,
            112,
            22,
            year_label,
            font_size=12.5 if is_hi else 11.5,
            bold=True,
            color_hex=color if is_hi else "#1F5378",
            align=PP_ALIGN_CENTER,
        )
        add_textbox(
            slide,
            cx - 64,
            rail_y + 14,
            128,
            34,
            desc_label,
            font_size=10.5,
            bold=True,
            color_hex="#92400E" if is_hi else "#334155",
            align=PP_ALIGN_CENTER,
        )


def _recolor_svg(svg_text: str, color_hex: str) -> str:
    """Inject or replace color in downloaded SVG text so icons match the slide palette."""
    clean_hex = "#" + color_hex.lstrip("#")
    if "currentColor" in svg_text:
        return svg_text.replace("currentColor", clean_hex)
    if "<svg " in svg_text and 'fill="' not in svg_text.split(">", 1)[0]:
        return svg_text.replace("<svg ", f'<svg fill="{clean_hex}" ', 1)
    return svg_text


def fetch_icon_svg(
    name: str,
    color_hex: str = "#007FB4",
    *,
    timeout: float = 2.5,
    custom_url: str | None = None,
) -> Path:
    """Resolve an SVG icon with local cache, fast multi-CDN fallback, and safe timeout.

    Order:
    1. Cached file in %TEMP%
    2. Explicit custom_url (if provided, e.g. Office CDN URL) with strict timeout
    3. Built-in offline SVGs (instant, 0ms) if name matches
    4. Fast CDN mirrors (jsDelivr FA6 Solid -> Lucide -> Tabler -> Bootstrap Icons)
    5. Office CDN / Iconify (strict short timeout, skip quickly if blocked/slow)
    6. Fallback to built-in 'star' / 'info' icon so slide generation never crashes.
    """
    clean_hex = "#" + color_hex.lstrip("#")
    hex_tag = clean_hex.lstrip("#")
    slug = name.strip().lower().replace("_", "-")

    cache_key = hashlib.md5(f"{custom_url or slug}:{clean_hex}".encode("utf-8")).hexdigest()[:12]
    cache_path = Path(tempfile.gettempdir()) / f"ppt_icon_{slug}_{hex_tag}_{cache_key}.svg"
    if cache_path.exists():
        return cache_path

    def _try_fetch(url: str) -> str | None:
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read().decode("utf-8", errors="ignore")
                if "<svg" in raw:
                    return _recolor_svg(raw, clean_hex)
        except Exception:
            return None
        return None

    if custom_url:
        svg = _try_fetch(custom_url)
        if svg:
            cache_path.write_text(svg, encoding="utf-8")
            return cache_path

    if name in BUILTIN_SVGS:
        return _write_builtin_svg(name, clean_hex)

    candidates = [
        f"https://cdn.jsdelivr.net/npm/@fortawesome/fontawesome-free@6/svgs/solid/{slug}.svg",
        f"https://cdn.jsdelivr.net/npm/lucide-static@latest/icons/{slug}.svg",
        f"https://cdn.jsdelivr.net/npm/@tabler/icons@latest/icons/outline/{slug}.svg",
        f"https://cdn.jsdelivr.net/npm/bootstrap-icons@latest/icons/{slug}.svg",
        f"https://cdn.hubblecontent.osi.office.net/icons/publish/icons_{slug}/{slug}.svg",
        f"https://api.iconify.design/fa6-solid:{slug}.svg?color={urllib.parse.quote(clean_hex, safe='')}",
    ]
    for url in candidates:
        svg = _try_fetch(url)
        if svg:
            cache_path.write_text(svg, encoding="utf-8")
            return cache_path

    # Ultimate safe fallback: never abort slide creation over an icon
    return _write_builtin_svg("info", clean_hex)


def _write_builtin_svg(name: str, color_hex: str) -> Path:
    """Write a built-in SVG icon to %TEMP% cache."""
    clean_hex = "#" + color_hex.lstrip("#")
    svg_text = BUILTIN_SVGS[name].format(c=clean_hex)
    cache_path = Path(tempfile.gettempdir()) / f"ppt_builtin_{name}_{clean_hex.lstrip('#')}.svg"
    if not cache_path.exists():
        cache_path.write_text(svg_text, encoding="utf-8")
    return cache_path


def add_svg_icon(
    slide,
    name: str,
    left: float,
    top: float,
    size: float = 20.0,
    color_hex: str = "#007FB4",
    *,
    timeout: float = 2.5,
    custom_url: str | None = None,
):
    """Insert a colorized SVG vector icon (built-in or multi-CDN with safe fallback)."""
    svg_path = fetch_icon_svg(name, color_hex=color_hex, timeout=timeout, custom_url=custom_url)
    return slide.Shapes.AddPicture(
        str(svg_path), LinkToFile=MSO_FALSE, SaveWithDocument=MSO_TRUE, Left=left, Top=top, Width=size, Height=size
    )


def set_slide_bg(slide, bg_hex: str) -> None:
    """Set a clean solid background color on a slide (useful for dark covers/closings)."""
    slide.FollowMasterBackground = MSO_FALSE
    bg_fill = slide.Background.Fill
    bg_fill.Solid()
    bg_fill.ForeColor.RGB = hex_to_ole(bg_hex)


def add_hairline(
    slide,
    left: float,
    top: float,
    width: float,
    *,
    color_hex: str = "#E2E8F0",
    weight: float = 0.75,
):
    """Draw a subtle 1px-style horizontal divider for container-free grouping."""
    line = slide.Shapes.AddLine(left, top, left + width, top)
    line.Line.ForeColor.RGB = hex_to_ole(color_hex)
    line.Line.Weight = weight
    disable_shadow(line)
    return line


def add_tinted_band(
    slide,
    top: float,
    height: float,
    *,
    bg_hex: str = "#F1F5F9",
    left: float = 0.0,
    width: float = SLIDE_W,
):
    """Draw a full-bleed subtle horizontal band (no border, no shadow, no rounding)."""
    band = slide.Shapes.AddShape(MSO_SHAPE_RECTANGLE, left, top, width, height)
    band.Fill.Solid()
    band.Fill.ForeColor.RGB = hex_to_ole(bg_hex)
    band.Line.Visible = MSO_FALSE
    disable_shadow(band)
    return band


def add_clean_header(
    slide,
    title: str,
    *,
    num_label: str = "",
    subtitle: str = "",
    num_hex: str = "#007FB4",
    title_hex: str = "#1E293B",
    sub_hex: str = "#475569",
    title_size: float = 26.0,
    sub_size: float = 15.0,
    left: float = 36.0,
    top: float = 26.0,
    width: float = 888.0,
    font_name: str = DEFAULT_FONT,
) -> None:
    """Draw a frameless editorial header with unified single-textbox baseline (zero WPS/PPT drift)."""
    full_title = f"{num_label}  {title}" if num_label else title
    tb = slide.Shapes.AddTextbox(MSO_TEXT_ORIENTATION_HORIZONTAL, left, top, width, 40)
    tf = tb.TextFrame
    tf.WordWrap = MSO_TRUE
    tf.MarginLeft = 0
    tf.MarginRight = 0
    tf.MarginTop = 0
    tf.MarginBottom = 0
    tf.VerticalAnchor = MSO_ANCHOR_MIDDLE
    tr = tf.TextRange
    tr.Text = full_title
    tr.ParagraphFormat.Alignment = PP_ALIGN_LEFT
    set_dual_font(tr.Font, size=title_size, bold=True, color_hex=title_hex, name=font_name)
    if num_label:
        num_seg = tr.Characters(1, len(num_label))
        set_dual_font(num_seg.Font, size=title_size, bold=True, color_hex=num_hex, name=font_name)

    if subtitle:
        add_textbox(
            slide, left, top + 46, width, 28, subtitle.rstrip("。"),
            font_size=sub_size, bold=True, color_hex=sub_hex, font_name=font_name,
        )


_ICON_FALLBACK_GLYPHS: dict[str, str] = {
    "clock": "时", "star": "★", "table": "表", "lightbulb": "智",
    "chevron": "›", "check": "✓", "warning": "!", "chart": "数",
    "trend": "↗", "users": "众", "target": "◎", "layers": "层",
    "doc": "文", "shield": "安", "info": "i", "arrow_right": "→",
}
_SANDBOX_WARNED = False


def add_icon_badge(
    slide,
    name: str,
    left: float,
    top: float,
    *,
    box_size: float = 26.0,
    color_hex: str = "#1A73E8",
    bg_hex: str | None = None,
    bg_transparency: float = 0.88,
    radius: float = 0.24,
    icon_ratio: float = 0.58,
    fallback_char: str | None = None,
    timeout: float = 2.5,
    custom_url: str | None = None,
):
    """Draw a rounded translucent backdrop badge with a centered SVG icon (auto-falls back safely in sandbox)."""
    global _SANDBOX_WARNED
    badge = slide.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECTANGLE, left, top, box_size, box_size)
    badge.Adjustments[1] = radius
    badge.Fill.Solid()
    badge.Fill.ForeColor.RGB = hex_to_ole(bg_hex or color_hex)
    badge.Fill.Transparency = bg_transparency
    badge.Line.Visible = MSO_FALSE
    disable_shadow(badge)

    icon_size = round(box_size * icon_ratio, 2)
    pad = (box_size - icon_size) / 2.0
    try:
        icon = add_svg_icon(
            slide, name, left + pad, top + pad, size=icon_size,
            color_hex=color_hex, timeout=timeout, custom_url=custom_url,
        )
        return slide.Shapes.Range([badge.Name, icon.Name]).Group()
    except Exception:
        if not _SANDBOX_WARNED:
            print("[ppt_live_helpers] AddPicture failed (likely Low-Integrity sandbox); using text badge fallback. Run elevated for SVG icons.")
            _SANDBOX_WARNED = True
        glyph = fallback_char or _ICON_FALLBACK_GLYPHS.get(name.strip().lower(), "●")
        tf = badge.TextFrame
        tf.VerticalAnchor = MSO_ANCHOR_MIDDLE
        tf.MarginLeft = 0
        tf.MarginRight = 0
        tf.MarginTop = 0
        tf.MarginBottom = 0
        tr = tf.TextRange
        tr.Text = glyph
        tr.ParagraphFormat.Alignment = PP_ALIGN_CENTER
        set_dual_font(tr.Font, size=max(10.0, round(box_size * 0.48, 1)), bold=True, color_hex=color_hex)
        return badge


def add_icon_heading(
    slide,
    left: float,
    top: float,
    width: float,
    icon_name: str,
    title: str,
    desc: str = "",
    *,
    title_size: float = 16.0,
    desc_size: float = 13.0,
    icon_box_size: float | None = None,
    color_hex: str = "#1A73E8",
    bg_hex: str | None = None,
    bg_transparency: float = 0.88,
    title_hex: str = "#1E293B",
    desc_hex: str = "#475569",
    gap_x: float = 10.0,
    desc_gap: float = 4.0,
    desc_height: float = 44.0,
    align_desc_with_title: bool = False,
    font_name: str = DEFAULT_FONT,
):
    """Draw a translucent icon badge sized to the real rendered text height and natively Align(msoAlignMiddles)."""
    # Step 1: Create textbox first and let PowerPoint measure its true rendered single-line height
    est_box = icon_box_size or round(title_size * 1.35, 1)
    tb = slide.Shapes.AddTextbox(
        MSO_TEXT_ORIENTATION_HORIZONTAL,
        left + est_box + gap_x,
        top,
        max(40.0, width - est_box - gap_x),
        est_box,
    )
    tf = tb.TextFrame
    tf.WordWrap = MSO_FALSE
    tf.MarginLeft = 0
    tf.MarginRight = 0
    tf.MarginTop = 0
    tf.MarginBottom = 0
    tf.VerticalAnchor = MSO_ANCHOR_MIDDLE
    tf.AutoSize = PP_AUTO_SIZE_SHAPE_TO_FIT_TEXT
    tr = tf.TextRange
    tr.Text = title.rstrip("。")
    tr.ParagraphFormat.Alignment = PP_ALIGN_LEFT
    set_dual_font(tr.Font, size=title_size, bold=True, color_hex=title_hex, name=font_name)

    # Step 2: Size rounded-square badge to 1.4x of the zero-margin measured text height (unless overridden)
    real_h = float(tb.Height)
    box_s = icon_box_size or round(real_h * 1.4, 1)
    title_x = left + box_s + gap_x
    tb.Left = title_x
    # Restore wrapping if title exceeds available width
    max_title_w = max(40.0, width - box_s - gap_x)
    if float(tb.Width) > max_title_w:
        tf.WordWrap = MSO_TRUE
        tb.Width = max_title_w

    badge = add_icon_badge(
        slide, icon_name, left, top,
        box_size=box_s, color_hex=color_hex, bg_hex=bg_hex, bg_transparency=bg_transparency,
    )

    # Step 3: Native PowerPoint vertical-middle alignment (exact equivalent of Selection.ShapeRange.Align msoAlignMiddles)
    slide.Shapes.Range([badge.Name, tb.Name]).Align(MSO_ALIGN_MIDDLES, MSO_FALSE)
    row_bottom = max(float(badge.Top) + float(badge.Height), float(tb.Top) + float(tb.Height))

    if desc:
        desc_x = title_x if align_desc_with_title else left
        desc_w = max(40.0, width - (desc_x - left))
        tb_d = slide.Shapes.AddTextbox(
            MSO_TEXT_ORIENTATION_HORIZONTAL, desc_x, row_bottom + desc_gap, desc_w, desc_height
        )
        tfd = tb_d.TextFrame
        tfd.WordWrap = MSO_TRUE
        tfd.MarginLeft = 0
        tfd.MarginRight = 0
        tfd.MarginTop = 0
        tfd.MarginBottom = 0
        tfd.VerticalAnchor = MSO_ANCHOR_TOP
        trd = tfd.TextRange
        trd.Text = desc.rstrip("。")
        trd.ParagraphFormat.Alignment = PP_ALIGN_LEFT
        trd.ParagraphFormat.SpaceWithin = 1.28
        set_dual_font(trd.Font, size=desc_size, bold=True, color_hex=desc_hex, name=font_name)
    return badge, tb


def add_bullet_heading(
    slide,
    left: float,
    top: float,
    width: float,
    title: str,
    desc: str = "",
    *,
    bullet_char: str = "●",
    bullet_hex: str = "#007FB4",
    title_hex: str = "#1E293B",
    desc_hex: str = "#475569",
    title_size: float = 16.0,
    desc_size: float = 13.0,
    desc_height: float = 54.0,
    indent_pt: float = 15.0,
    title_desc_gap: float = 3.5,
    font_name: str = DEFAULT_FONT,
):
    """Draw bullet heading + tight description in ONE textbox with exact shared hanging indent.

    Guarantees:
      1. Tight intra-group spacing (title_desc_gap ~3.5pt) vs generous inter-item spacing (18-22pt).
      2. Exact left-edge alignment between heading text (after bullet) and description lines below.
      3. Identical baseline in PowerPoint and WPS.
    """
    clean_title = title.rstrip("。")
    clean_desc = desc.rstrip("。")
    total_h = (24.0 + desc_height) if clean_desc else 26.0

    tb = slide.Shapes.AddTextbox(MSO_TEXT_ORIENTATION_HORIZONTAL, left, top, width, total_h)
    tf = tb.TextFrame
    tf.WordWrap = MSO_TRUE
    tf.MarginLeft = 0
    tf.MarginRight = 0
    tf.MarginTop = 0
    tf.MarginBottom = 0
    tf.VerticalAnchor = MSO_ANCHOR_TOP

    # Use TabStop + TextFrame2 LeftIndent/FirstLineIndent so p1 ('●\tTitle') AND all lines of p2 align at exact indent_pt
    tf.Ruler.TabStops.Add(1, indent_pt)  # 1 = ppTabStopLeft
    tr = tf.TextRange
    tr.Text = f"{bullet_char}\t{clean_title}\r{clean_desc}" if clean_desc else f"{bullet_char}\t{clean_title}"

    p1 = tr.Paragraphs(1)
    p1.ParagraphFormat.Alignment = PP_ALIGN_LEFT
    p1.ParagraphFormat.SpaceWithin = 1.15
    p1.ParagraphFormat.SpaceAfter = title_desc_gap if clean_desc else 0
    set_dual_font(p1.Font, size=title_size, bold=True, color_hex=title_hex, name=font_name)
    b_seg = p1.Characters(1, len(bullet_char))
    set_dual_font(b_seg.Font, size=max(10.0, title_size - 3.5), bold=True, color_hex=bullet_hex, name=font_name)

    tf2 = tb.TextFrame2
    tf2.TextRange.Paragraphs.Item(1).ParagraphFormat.LeftIndent = indent_pt
    tf2.TextRange.Paragraphs.Item(1).ParagraphFormat.FirstLineIndent = -indent_pt

    if clean_desc and tr.Paragraphs().Count >= 2:
        p2 = tr.Paragraphs(2)
        p2.ParagraphFormat.Alignment = PP_ALIGN_LEFT
        p2.ParagraphFormat.SpaceWithin = 1.28
        p2.ParagraphFormat.SpaceAfter = 0
        set_dual_font(p2.Font, size=desc_size, bold=True, color_hex=desc_hex, name=font_name)
        tf2.TextRange.Paragraphs.Item(2).ParagraphFormat.LeftIndent = indent_pt
        tf2.TextRange.Paragraphs.Item(2).ParagraphFormat.FirstLineIndent = 0

    return tb


def add_takeaway_pill(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    *,
    bg_hex: str = "#0F4C81",
    text_hex: str = "#FFFFFF",
    font_size: float = 16.0,
    align: int = PP_ALIGN_CENTER,
    radius: float = 0.25,
    font_name: str = DEFAULT_FONT,
):
    """Draw a flat, high-contrast conclusion bar (tier 2 hierarchy: font_size >= subtitle, default 16pt)."""
    shp = slide.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECTANGLE, left, top, width, height)
    shp.Adjustments[1] = radius
    shp.Fill.Solid()
    shp.Fill.ForeColor.RGB = hex_to_ole(bg_hex)
    shp.Line.Visible = MSO_FALSE
    disable_shadow(shp)

    tf = shp.TextFrame
    tf.WordWrap = MSO_TRUE
    tf.VerticalAnchor = MSO_ANCHOR_MIDDLE
    tf.MarginLeft = 18
    tf.MarginRight = 18
    tf.MarginTop = 4
    tf.MarginBottom = 4
    tr = tf.TextRange
    tr.Text = text.rstrip("。")
    tr.ParagraphFormat.Alignment = align
    set_dual_font(tr.Font, size=font_size, bold=True, color_hex=text_hex, name=font_name)
    return shp


def _style_chart_font2(f2, size: float, color_hex: str, font_name: str = DEFAULT_FONT) -> None:
    """Safely style PowerPoint COM Font2 objects (ChartTitle / DataLabels TextFrame2)."""
    f2.Name = font_name
    f2.NameFarEast = font_name
    f2.Size = size
    f2.Bold = MSO_TRUE
    f2.Fill.Visible = MSO_TRUE
    f2.Fill.Solid()
    f2.Fill.ForeColor.RGB = hex_to_ole(color_hex)


def _normalize_excel_numfmt(fmt: str) -> str:
    """Prevent Chinese Windows Excel from turning '$' into '¥' in chart data labels."""
    if fmt.startswith("$") and not fmt.startswith("[$$-409]"):
        return "[$$-409]" + fmt[1:]
    return fmt


def _apply_bar_gradient(
    fill,
    color_hex: str,
    *,
    angle: float = 270.0,
    fade_transparency: float = 0.83,
) -> None:
    """Apply a sleek bottom-transparent-to-top-solid linear gradient on a native chart bar/series."""
    fill.TwoColorGradient(1, 1)  # msoGradientHorizontal (sets linear gradient mode)
    fill.GradientAngle = angle   # 270°: bottom->top (column); 0°: left->right (bar)
    while fill.GradientStops.Count > 2:
        fill.GradientStops.Delete(fill.GradientStops.Count)
    ole = hex_to_ole(color_hex)
    s1 = fill.GradientStops(1)
    s1.Position = 0.0
    s1.Color.RGB = ole
    s1.Transparency = fade_transparency
    s2 = fill.GradientStops(2)
    s2.Position = 1.0
    s2.Color.RGB = ole
    s2.Transparency = 0.0


def _nice_axis_bounds(max_val: float, max_gridlines: int = 5) -> tuple[float, float]:
    """Compute a clean human-friendly (max_scale, major_unit) with headroom and <= max_gridlines."""
    import math
    if max_val <= 0:
        return (10.0, 2.0)
    target = max_val * 1.12  # ~12% headroom so top data label never collides with title
    raw_step = target / max(2, max_gridlines)
    mag = 10.0 ** math.floor(math.log10(raw_step))
    norm = raw_step / mag
    for nice in (1.0, 2.0, 2.5, 5.0, 10.0):
        if norm <= nice:
            step = nice * mag
            break
    else:
        step = 10.0 * mag
    top_val = math.ceil(target / step) * step
    return (round(top_val, 6), round(step, 6))


def add_native_chart(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    categories: list[str],
    series_data: list[tuple[str, list[float]]],
    *,
    chart_type: str = "column",
    title: str = "",
    palette: list[str] | None = None,
    highlight_point_idx: int | None = None,
    highlight_hex: str = "#F59E0B",
    bar_gradient: bool = True,
    fade_transparency: float = 0.83,
    gap_width: int = 120,
    grid_dashed: bool = True,
    major_unit: float | None = None,
    max_gridlines: int = 5,
    number_format: str = "",
    min_scale: float | None = None,
    max_scale: float | None = None,
    pin_zero: bool = True,
    show_legend: bool | None = None,
    show_values: bool = True,
    font_name: str = DEFAULT_FONT,
):
    """Insert a clean, natively editable PowerPoint chart via COM (safe on Chinese Office).

    Note: PowerPoint COM's AddChart2 requires a windowed presentation (with_window=True).
    chart_type: "column" | "bar" | "line" | "line_markers"
    series_data: [(series_name, [v1, v2, ...]), ...]
    bar_gradient: True applies bottom-transparent (83%) to top-solid linear gradient (0° for horizontal bars).
    highlight_point_idx: 0-based (supports negative index like -1 for last bar) on single-series charts.
    """
    type_map = {
        "column": 51,        # xlColumnClustered
        "bar": 57,           # xlBarClustered
        "line": 4,           # xlLine
        "line_markers": 65,  # xlLineMarkers
    }
    xl_type = type_map.get(chart_type, 51)
    colors = palette or ["#1A73E8", "#0F766E", "#6366F1", "#D97706", "#DC2626"]

    chart_shape = slide.Shapes.AddChart2(-1, xl_type, left, top, width, height)
    chart = chart_shape.Chart
    cd = chart.ChartData
    cd.Activate()
    wb = cd.Workbook
    ws = wb.Worksheets(1)

    ws.Range("A1:Z50").ClearContents()
    # Critical: keep A1 blank and Column A formatted as text '@' so numeric years stay category labels
    ws.Range("A1").Value = None
    for s_idx, (s_name, _) in enumerate(series_data, start=2):
        ws.Cells(1, s_idx).Value = s_name
    for r_idx, cat in enumerate(categories, start=2):
        ws.Cells(r_idx, 1).NumberFormat = "@"
        ws.Cells(r_idx, 1).Value = str(cat)
        for s_idx, (_, vals) in enumerate(series_data, start=2):
            ws.Cells(r_idx, s_idx).Value = vals[r_idx - 2]

    last_col_letter = chr(ord("A") + len(series_data))
    last_row = 1 + len(categories)
    data_range = f"A1:{last_col_letter}{last_row}"
    try:
        if ws.ListObjects.Count >= 1:
            ws.ListObjects(1).Resize(ws.Range(data_range))
    except Exception:
        pass
    chart.SetSourceData(f"'{ws.Name}'!$A$1:${last_col_letter}${last_row}")
    try:
        chart.Refresh()
    except Exception:
        pass

    try:
        # Clean flat canvas
        chart.ChartArea.Format.Fill.Solid()
        chart.ChartArea.Format.Fill.ForeColor.RGB = hex_to_ole("#FFFFFF")
        chart.ChartArea.Format.Line.Visible = MSO_FALSE
        chart.PlotArea.Format.Fill.Visible = MSO_FALSE

        if title:
            chart.HasTitle = True
            chart.ChartTitle.Text = title
            _style_chart_font2(chart.ChartTitle.Format.TextFrame2.TextRange.Font, 13.5, "#1E293B", font_name)
        else:
            chart.HasTitle = False

        legend_on = (len(series_data) > 1) if show_legend is None else show_legend
        chart.HasLegend = legend_on
        if legend_on:
            chart.Legend.Position = -4107  # xlLegendPositionBottom
            chart.Legend.Font.Name = font_name
            chart.Legend.Font.Size = 10.5
            chart.Legend.Font.Bold = MSO_TRUE
            chart.Legend.Font.Color = hex_to_ole("#475569")

        eff_fmt = _normalize_excel_numfmt(number_format) if number_format else ""
        hi_idx = None
        if highlight_point_idx is not None and len(categories) > 0:
            hi_idx = highlight_point_idx if highlight_point_idx >= 0 else len(categories) + highlight_point_idx

        grad_angle = 0.0 if chart_type == "bar" else 270.0
        if chart_type in ("column", "bar"):
            try:
                chart.ChartGroups(1).GapWidth = gap_width
            except Exception:
                pass

        for s_i in range(1, len(series_data) + 1):
            ser = chart.SeriesCollection(s_i)
            base_hex = colors[(s_i - 1) % len(colors)]
            if chart_type in ("line", "line_markers"):
                ser.Format.Line.ForeColor.RGB = hex_to_ole(base_hex)
                ser.Format.Line.Weight = 2.5
            else:
                if bar_gradient:
                    _apply_bar_gradient(
                        ser.Format.Fill, base_hex, angle=grad_angle, fade_transparency=fade_transparency
                    )
                else:
                    ser.Format.Fill.Solid()
                    ser.Format.Fill.ForeColor.RGB = hex_to_ole(base_hex)
                ser.Format.Line.Visible = MSO_FALSE
                if len(series_data) == 1 and hi_idx is not None and 0 <= hi_idx < ser.Points().Count:
                    pt = ser.Points(hi_idx + 1)
                    if bar_gradient:
                        _apply_bar_gradient(
                            pt.Format.Fill, highlight_hex, angle=grad_angle, fade_transparency=fade_transparency
                        )
                    else:
                        pt.Format.Fill.Solid()
                        pt.Format.Fill.ForeColor.RGB = hex_to_ole(highlight_hex)
                    pt.Format.Line.Visible = MSO_FALSE

            if show_values:
                ser.HasDataLabels = True
                dl = ser.DataLabels()
                dl.ShowValue = True
                if eff_fmt:
                    dl.NumberFormat = eff_fmt
                _style_chart_font2(dl.Format.TextFrame2.TextRange.Font, 11.0, "#1E293B", font_name)

        # Clean axes & subtle dashed gridlines (pin Y-axis to 0 for non-negative data + <= 5 gridlines)
        val_ax = chart.Axes(2)
        all_vals = [float(v) for _, vals in series_data for v in vals]
        if min_scale is not None:
            val_ax.MinimumScale = min_scale
        elif pin_zero and all_vals and min(all_vals) >= 0:
            val_ax.MinimumScale = 0

        if max_scale is not None:
            val_ax.MaximumScale = max_scale
            if major_unit is not None:
                val_ax.MajorUnit = major_unit
            else:
                mn = float(min_scale) if min_scale is not None else (0.0 if (pin_zero and all_vals and min(all_vals) >= 0) else 0.0)
                _, auto_unit = _nice_axis_bounds(max(1e-6, (max_scale - mn) / 1.12), max_gridlines=max_gridlines)
                # Ensure exact divisibility or <= max_gridlines
                while (max_scale - mn) / auto_unit > max_gridlines:
                    auto_unit *= 2.0
                val_ax.MajorUnit = auto_unit
        elif all_vals and min(all_vals) >= 0:
            nice_max, nice_unit = _nice_axis_bounds(max(all_vals), max_gridlines=max_gridlines)
            val_ax.MaximumScale = nice_max
            val_ax.MajorUnit = major_unit if major_unit is not None else nice_unit
        elif major_unit is not None:
            val_ax.MajorUnit = major_unit
        val_ax.HasMajorGridlines = True
        val_ax.MajorGridlines.Format.Line.ForeColor.RGB = hex_to_ole("#CBD5E1" if grid_dashed else "#E2E8F0")
        val_ax.MajorGridlines.Format.Line.Weight = 0.5 if grid_dashed else 0.75
        if grid_dashed:
            try:
                val_ax.MajorGridlines.Format.Line.DashStyle = 4  # msoLineDash
            except Exception:
                pass
        val_ax.Format.Line.Visible = MSO_FALSE
        val_ax.TickLabels.Font.Name = font_name
        val_ax.TickLabels.Font.Size = 10.5
        val_ax.TickLabels.Font.Bold = MSO_TRUE
        val_ax.TickLabels.Font.Color = hex_to_ole("#64748B")

        cat_ax = chart.Axes(1)
        cat_ax.Format.Line.ForeColor.RGB = hex_to_ole("#CBD5E1")
        cat_ax.TickLabels.Font.Name = font_name
        cat_ax.TickLabels.Font.Size = 11.5
        cat_ax.TickLabels.Font.Bold = MSO_TRUE
        cat_ax.TickLabels.Font.Color = hex_to_ole("#1E293B")
    finally:
        try:
            wb.Close(True)
        except Exception:
            pass

    return chart_shape


def add_gradient_arrow(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    color_hex: str = "#1A73E8",
    style: str = "notched",
    rotation: float = 0.0,
    tail_transparency: float = 0.80,
    head_transparency: float = 0.0,
    label: str = "",
    label_hex: str = "#FFFFFF",
    label_size: float = 12.0,
    font_name: str = DEFAULT_FONT,
):
    """Draw a sleek tail-transparent-to-head-solid gradient arrow (supports notched/striped/solid).

    style: "notched" (燕尾箭头, default) | "striped" (虚尾箭头) | "solid" (标准右箭头)
    rotation: clockwise degrees (e.g. 0=right, 90=down, 180=left, -35=up-right, 35=down-right)
    """
    style_map = {
        "notched": MSO_SHAPE_NOTCHED_RIGHT_ARROW,
        "striped": MSO_SHAPE_STRIPED_RIGHT_ARROW,
        "solid": MSO_SHAPE_RIGHT_ARROW,
    }
    shp = slide.Shapes.AddShape(style_map.get(style, MSO_SHAPE_NOTCHED_RIGHT_ARROW), left, top, width, height)
    shp.Fill.TwoColorGradient(1, 1)
    shp.Fill.GradientAngle = 0.0  # Left (tail) -> Right (head); rotates with shape
    while shp.Fill.GradientStops.Count > 2:
        shp.Fill.GradientStops.Delete(shp.Fill.GradientStops.Count)
    ole = hex_to_ole(color_hex)
    s1 = shp.Fill.GradientStops(1)
    s1.Position = 0.0
    s1.Color.RGB = ole
    s1.Transparency = tail_transparency
    s2 = shp.Fill.GradientStops(2)
    s2.Position = 1.0
    s2.Color.RGB = ole
    s2.Transparency = head_transparency
    shp.Line.Visible = MSO_FALSE
    disable_shadow(shp)
    if rotation:
        shp.Rotation = rotation

    if label:
        tf = shp.TextFrame
        tf.VerticalAnchor = MSO_ANCHOR_MIDDLE
        tf.MarginLeft = 4
        tf.MarginRight = 4
        tr = tf.TextRange
        tr.Text = label
        tr.ParagraphFormat.Alignment = PP_ALIGN_CENTER
        set_dual_font(tr.Font, size=label_size, bold=True, color_hex=label_hex, name=font_name)
    return shp


def add_gradient_beam(
    slide,
    x1: float,
    y1_top: float,
    y1_bot: float,
    x2: float,
    y2_top: float,
    y2_bot: float,
    *,
    color_hex: str = "#5BA3EB",
    fade_from: str = "left",
    min_transparency: float = 0.55,
    max_transparency: float = 0.96,
    send_to_back: bool = True,
):
    """Draw a translucent trapezoid light beam connecting two vertical spans (e.g. panel -> zoom circle).

    fade_from: "left" (left faded -> right richer) | "right" (right faded -> left richer)
    """
    # msoEditingAuto = 0, msoSegmentLine = 0
    fb = slide.Shapes.BuildFreeform(0, x1, y1_top)
    fb.AddNodes(0, 0, x2, y2_top)
    fb.AddNodes(0, 0, x2, y2_bot)
    fb.AddNodes(0, 0, x1, y1_bot)
    fb.AddNodes(0, 0, x1, y1_top)
    beam = fb.ConvertToShape()

    beam.Fill.TwoColorGradient(1, 1)
    beam.Fill.GradientAngle = 0.0 if fade_from == "left" else 180.0
    while beam.Fill.GradientStops.Count > 2:
        beam.Fill.GradientStops.Delete(beam.Fill.GradientStops.Count)
    ole = hex_to_ole(color_hex)
    s1 = beam.Fill.GradientStops(1)
    s1.Position = 0.0
    s1.Color.RGB = ole
    s1.Transparency = max_transparency
    s2 = beam.Fill.GradientStops(2)
    s2.Position = 1.0
    s2.Color.RGB = ole
    s2.Transparency = min_transparency
    beam.Line.Visible = MSO_FALSE
    disable_shadow(beam)
    if send_to_back:
        beam.ZOrder(MSO_SEND_TO_BACK)
    return beam


def save_presentation_safe(pres, out_path: Path) -> Path:
    """Save presentation; if target file is locked by PowerPoint, fall back to '<stem>_new.pptx'."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        pres.SaveAs(str(out_path.resolve()))
        return out_path
    except Exception:
        fallback = out_path.with_name(f"{out_path.stem}_new{out_path.suffix}")
        pres.SaveAs(str(fallback.resolve()))
        return fallback


def export_slide_png(slide, out_path: Path, width: int = 1280, height: int = 720) -> Path:
    """Export a single slide to PNG using PowerPoint's native render engine (~0.24s)."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    slide.Export(str(out_path), "PNG", width, height)
    return out_path
