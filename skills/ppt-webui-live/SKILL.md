---
name: ppt-webui-live
description: >-
  Fast PowerPoint creation, slide screenshot reconstruction, template style
  extraction, and Web-UI-to-PPT automation using Windows PowerPoint COM
  (pywin32), single-slide python-pptx, or MS Office PowerPoint VBA. Defaults to
  ZCode-inspired frameless editorial style (while strictly preserving uploaded
  templates first), with crisp Web-UI card style as an option. Use whenever the
  user asks to create, beautify, modify, extract style from, or convert
  PowerPoint slides, translate HTML/Tailwind UI into PPT, rebuild slide
  screenshots as native editable PPTX, or generate PowerPoint VBA.
---

# PowerPoint Web-UI & Live COM Skill (v2.4 Editorial-Default & Sandbox-Safe)

This skill enforces a **sub-minute**, human-in-the-loop workflow using pre-tested PowerPoint COM building blocks in [scripts/ppt_live_helpers.py](./scripts/ppt_live_helpers.py) and instant template extraction in [scripts/extract_template_style.py](./scripts/extract_template_style.py).

## 0. Speed Rules (Mandatory — Do Not Waste Turns)

1. **Reuse `ppt_live_helpers.py` directly**: Add `<SKILL_DIR>/scripts` to `sys.path` and import the tested building blocks (`connect_ppt`, `create_widescreen_presentation`, `save_presentation_safe`, `set_slide_bg`, `add_header_banner`, `add_clean_header`, `add_icon_badge`, `add_icon_heading`, `add_bullet_heading`, `add_takeaway_pill`, `add_left_accent_card`, `add_card_box`, `add_pill_badge`, `add_hairline`, `add_tinted_band`, `add_styled_table`, `add_native_chart`, `add_gradient_arrow`, `add_gradient_beam`, `add_timeline`, `add_svg_icon`, `add_textbox`, `export_slide_png`). **Never** rewrite 500+ lines of raw COM boilerplate or bare `AddChart2` Excel code from scratch.
   - **Signature reminder**: `add_tinted_band(slide, top, height, *, bg_hex=..., left=0.0, width=SLIDE_W)` takes **2 positional geometry args (`top, height`)**, not 4.
2. **Do not read historical sample scripts**: Do not inspect unrelated old scripts in the workspace before building. Start coding the slide immediately after reading the input image, template report, or text.
3. **Use `add_icon_badge` / `add_icon_heading` directly (never probe icon URLs manually)**: Handles 16 built-in offline SVGs at 0ms, fast CDN mirrors (`2.5s` timeout, `%TEMP%` cache), and automatic sandbox text-badge fallback if `AddPicture` is blocked by a Low-Integrity sandbox. **Never** run separate network test commands first.
4. **No slow multi-round visual QA loops**: The user's own eyes and mouse in PowerPoint are faster than multi-pass AI polish loops.
   - When drawing live into an open PowerPoint window, let the user inspect/tweak immediately (`Ctrl+Z` is always supported).
   - Export at most **1 quick PNG check** (`export_slide_png`, ~0.24s) for dense/chart slides only to catch severe clipping, overflow, or data errors — **never** run a multi-turn visual-judge loop unless explicitly requested.

```python
import sys
from pathlib import Path
# Replace <SKILL_DIR> with the parent folder of this SKILL.md
sys.path.insert(0, str(Path(r"<SKILL_DIR>") / "scripts"))
from ppt_live_helpers import (
    PP_LAYOUT_BLANK, PP_ALIGN_LEFT, PP_ALIGN_CENTER, PP_ALIGN_RIGHT,
    connect_ppt, create_widescreen_presentation, save_presentation_safe,
    set_slide_bg, add_header_banner, add_clean_header, add_icon_badge,
    add_icon_heading, add_bullet_heading, add_takeaway_pill, add_card_box,
    add_pill_badge, add_left_accent_card, add_hairline, add_tinted_band,
    add_styled_table, add_native_chart, add_gradient_arrow, add_gradient_beam,
    add_timeline, add_svg_icon, add_textbox, export_slide_png,
)
```

---

## 1. Strict Style & Template Priority (NEVER Override a User Template)

Always resolve design inputs in this **non-negotiable priority order**:

1. **Priority 1 — User `.pptx` Template (Highest Priority, Overrides Default Editorial Style)**:
   - Whenever the user supplies or references a `.pptx` template / corporate / hospital deck, run `extract_template_style.py` first (`<0.5s`) and **strictly preserve its palette, fonts, canvas dimensions, and visual language**:
     ```powershell
     python "<SKILL_DIR>\scripts\extract_template_style.py" "path\to\template.pptx"
     ```
   - **NEVER overwrite a user-provided template's look with the default `editorial` style** unless the user explicitly asks for a full redesign.
   - Never overwrite the original `.pptx` in place unless explicitly asked; output a new `<stem>_updated.pptx`.
2. **Priority 2 — User-Specified Colors or Style**:
   - If the user gives 1–2 colors or a style cue (e.g. "主色 `#0F4C81`" / "深红政务风" / "用横幅卡片风"), lock strictly to those choices.
3. **Priority 3 — Pre-Flight Template Check (1-Line Question When Appropriate)**:
   - If the user asks for a **formal work/hospital/defense/company deck** without attaching a template AND did NOT say "自由发挥 / 直接做 / 随便发挥", ask **one single line** before coding: *"需要套用你自己的 `.pptx` 模板或指定主题色吗？没有的话我就直接按默认 Editorial 无框风开始。"*
   - If the user already said "自由发挥 / 直接做", or already gave a template/color/screenshot, **skip asking and build immediately**.
4. **Priority 4 — Default Fallback (When Nothing Specified)**:
   - Pick **1 topic-appropriate primary color + 1 accent color** on a clean neutral background and use **Preset A (`editorial`)** below.

---

## 2. Visual Style Presets & Hard Canvas Guardrails

### Preset A (Default): Frameless Editorial Style (`editorial`)
Magazine / keynote-grade clean design (used by default when no user template overrides it):
- **Color-Agnostic (No Fixed Palette)**: Never lock to purple/amber or any preset hue. Optional **dark-light contrast** (dark cover/closing + pure-white `#FFFFFF` content slides, or all-light / all-dark) is purely a brightness rhythm.
- **Container-Free Grouping First**: Use `add_clean_header` (single-textbox baseline-aligned number + title + 1-line takeaway), `add_bullet_heading`, `add_icon_heading`, `add_hairline` (1px subtle dividers), and `add_tinted_band` (full-bleed soft tint strip) — avoid boxing every paragraph in bordered cards.
- **Anti-AI-Slop Guardrails (in `editorial` mode)**:
  - **No** heavy top `add_header_banner` bars, **no** decorative title underlines, **no** left-edge accent stripes on cards.
  - Keep card-grid slides to **≤ 1 in 5** content slides and never on consecutive slides.
- **Visual Focal Point & Native Diagrams**: Every content slide has ONE clear focal point (`add_native_chart`, native mechanism/flowchart diagram with `add_gradient_arrow` / `add_gradient_beam`, academic 3-line table, or oversized stat) — avoid all-text slides.

### Preset B (Optional): Crisp Web-UI Card Style (`webui`)
Use when the user explicitly asks for **"Web-UI 卡片风 / 顶部横幅风 / 左侧色条卡片"** or when reconstructing a card-heavy screenshot:
- Freely use `add_header_banner`, `add_left_accent_card`, `add_card_box`, `add_pill_badge`, `add_styled_table`, `add_native_chart`, `add_timeline`, `add_icon_badge`.

### Hard Canvas & Layout Guardrails (Mandatory — Prevents Overflow & Empty Cards)
- **Canvas Safe Zone (`16:9` = `960 × 540 pt`)**:
  - Standard outer margin: **`36 pt`** left and right → safe content X range is **`36 .. 924 pt`**, full content width is **`888 pt`**.
  - **HARD MATH CHECK**: Every card, table, chart, banner, and `add_takeaway_pill` MUST satisfy **`left >= 28`** and **`left + width <= 932`** (prefer `left = 36, width = 888`). **Never** let any element touch or overflow the right edge `960 pt`!
  - Multi-column widths MUST add up inside `888 pt`, e.g.:
    - 2 columns: `w = 432, gap = 24` (`36 + 432 + 24 + 432 = 924`)
    - 3 columns: `w = 282, gap = 21` (`36 + 282*3 + 21*2 = 924`)
    - 4 columns: `w = 207, gap = 20` (`36 + 207*4 + 20*3 = 924`)
- **No Half-Empty Giant Cards or Dead White Bands**: Size every card to fit its real text; never leave >40% empty void at the bottom of a card or >120pt unexplained blank gaps between sections.
- **Visual-First & High Signal-to-Noise (能用图就不用字)**:
  - `add_native_chart`: defaults to 270° bottom-transparent-to-top-solid gradient bars, `0.5pt` dashed horizontal gridlines (auto-coarsened to `≤ 5` lines), and Y-axis pinned to `0` for non-negative data (`pin_zero=True`).
  - `add_styled_table(..., style="three_line")`: strips default PowerPoint white cell borders, draws `1.0pt` top/bottom rules, `0.5pt` header rule, and crisp `#000000` `0.25pt` dashed inner row dividers.
- **Projection-Grade Hierarchy & Proximity (内紧外松 + 结论权重第二)**:
  - **Size ladder**: Cover title `40–56pt` > Slide title `24–28pt` > **Takeaway bar `add_takeaway_pill` (`16pt`, strictly ≥ subtitle, height `46–48pt`)** ≥ Top subtitle `15pt` > Body `13–15pt` > Captions/sources `≥ 10.5–12pt` (KPI callouts `28–56pt`).
  - **Proximity**: Tight heading-to-description gap (`3–5pt`, automatic in `add_bullet_heading`), generous inter-item spacing (`≥ 18–22pt`).
- **Icon Badge Standard**: Always use `add_icon_badge` / `add_icon_heading` (12% translucent rounded backdrop sized to `1.4×` measured zero-margin text height, natively centered with `Align(msoAlignMiddles)`). Prefer vertical stacking (badge on top → title → body) inside feature cards.

---

## 3. Execution Modes

1. **Live COM Direct Edit (Default on Windows)**:
   - Always use `connect_ppt(visible=True)` + `create_widescreen_presentation(app, with_window=True)` (PowerPoint COM rejects `Visible=False` on restricted machines and always requires a window for `AddChart2`).
   - Use `app.StartNewUndoEntry()` so the user can revert with `Ctrl+Z`, and save with `save_presentation_safe(pres, out_path)`.
2. **Single-Slide `python-pptx` Offline Build (Only if COM is unavailable)**:
   - Build a standalone 16:9 (`13.333 x 7.5` in) `.pptx`. Always include `<a:ea typeface="微软雅黑"/>` (or extracted template font) and `shape.shadow.inherit = False`.
3. **Pure VBA Code Mode (When the User Explicitly Requests VBA)**:
   - Read [references/vba_rules.md](./references/vba_rules.md) and output complete, copy-paste-ready MS PowerPoint VBA strictly following all rules (`NameFarEast`, `Bold = msoTrue`, `ByVal`, `ChrW(8226)`, `Adjustments.Item(1) = 0.5`, `End Sub`).

---

## 4. Core Workflows

- **Workflow A (HTML -> Native PPT)**: Design a `1280x720` HTML layout, then convert natively with `python "<SKILL_DIR>\scripts\html_to_ppt.py" slide.html --out out.pptx` (or `--active`). Never flatten the whole slide into a bitmap.
- **Workflow B (Screenshot -> Native Editable Slide)**: Crop dense regions with `Pillow` once if needed, then rebuild as native editable 16:9 shapes.
- **Workflow C (Text / Outline -> Multi-Slide Deck)**: Alternate slide types across consecutive slides (Cover → KPI/Overview → Diagram/Comparison → Native Chart → 3-Line Table → Closing) in one Python COM script pass.
- **Workflow D (Template-Matched Deck)**: Run `extract_template_style.py` on the uploaded `.pptx` first and strictly follow its palette, fonts, and layout style.

---

## 5. Non-Negotiable Technical, Copy & Typography Standards

- **All Text Bold by Default (User Preference)**: Every text element (titles, subtitles, body, bullets, tables, charts, timelines, badges, captions) MUST be bold (`bold=True` / `.Font.Bold = msoTrue`) unless explicitly told otherwise. Differentiate hierarchy via **size and color**.
- **No Trailing Periods (User Copy Habit)**: Do **NOT** put trailing `。` or `.` at the end of bullets, short paragraphs, subtitles, or takeaway bars.
- **Cross-App Baseline Alignment (PowerPoint + WPS Zero Drift)**:
  - Always use `add_clean_header()` (single textbox, uniform font size, colored prefix) — never split `01` and title into separate boxes.
  - Always use `add_bullet_heading()` (single textbox + `TabStop` + `TextFrame2` hanging indent) — never separate bullet, title, and description boxes.
  - Always use `add_icon_heading()` (`1.4×` measured height badge + native `Align(msoAlignMiddles)`) — never manually guess icon `y` offsets.
- **Dual Font Binding**: Always set both `.Font.Name` and `.Font.NameFarEast` (`微软雅黑` or extracted template font).
- **No Unwanted Shadows**: Call `disable_shadow(shape)` on all flat shapes/cards/takeaway bars.

---

## 6. Sandbox & Restricted-Machine Troubleshooting (单位机 / DSH 排错)

- **`Shapes.AddPicture` fails with "导入此文件时出错" while the SVG/PNG file exists**:
  - **Root cause**: Windows sandbox (e.g. DeepSeek Harness) runs with a **Low Integrity Token**, stamping files written to `%TEMP%` with `Mandatory Label\Low` (`icacls`). PowerPoint (Medium Integrity) refuses to import Low-Integrity files. **Unrelated to Office version or activation.**
  - **Fix**: Run the PPT build script in **elevated / non-sandbox mode** for full SVG icons. (If stuck in sandbox, `add_icon_badge` automatically degrades to clean text-glyph badges without crashing.)
- **Headless COM fails (`Visible=False` / `with_window=False`)**: Always launch with `visible=True` and `with_window=True`.
- **Windows GBK Console & PowerShell Quoting**: Write multi-line build logic to a `.py` file and execute `python build.py`; avoid printing exotic Unicode emojis to Windows GBK stdout.
- **Leftover Untitled Windows**: If a previous run failed midway, close any leftover unsaved blank presentation before saving (or rely on `save_presentation_safe`).
