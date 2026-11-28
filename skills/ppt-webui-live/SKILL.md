---
name: ppt-webui-live
description: >-
  Fast PowerPoint creation, slide screenshot reconstruction, template style
  extraction, and Web-UI-to-PPT automation using Windows PowerPoint COM
  (pywin32), single-slide python-pptx, or MS Office PowerPoint VBA. Supports
  both crisp Web-UI card style (default) and ZCode-inspired frameless editorial
  style. Use whenever the user asks to create, beautify, modify, extract style
  from, or convert PowerPoint slides, translate HTML/Tailwind UI into PPT,
  rebuild slide screenshots as native editable PPTX, or generate PowerPoint VBA.
---

# PowerPoint Web-UI & Live COM Skill (v2.3 Precision-Aligned)

This skill enforces a **sub-minute**, human-in-the-loop workflow using pre-tested PowerPoint COM building blocks in [scripts/ppt_live_helpers.py](./scripts/ppt_live_helpers.py) and instant template extraction in [scripts/extract_template_style.py](./scripts/extract_template_style.py).

## 0. Speed Rules (Mandatory — Do Not Waste Turns)

1. **Reuse `ppt_live_helpers.py` directly**: Add `<SKILL_DIR>/scripts` to `sys.path` and import the tested building blocks (`connect_ppt`, `create_widescreen_presentation`, `save_presentation_safe`, `set_slide_bg`, `add_header_banner`, `add_clean_header`, `add_icon_badge`, `add_icon_heading`, `add_bullet_heading`, `add_takeaway_pill`, `add_left_accent_card`, `add_card_box`, `add_pill_badge`, `add_hairline`, `add_tinted_band`, `add_styled_table`, `add_native_chart`, `add_gradient_arrow`, `add_gradient_beam`, `add_timeline`, `add_svg_icon`, `add_textbox`, `export_slide_png`). **Never** rewrite 500+ lines of raw COM boilerplate or bare `AddChart2` Excel code from scratch.
2. **Do not read historical sample scripts**: Do not inspect unrelated old scripts in the workspace (e.g. `build_slide49.py`, `live_ppt_demo.py`) before building. Start coding the slide immediately after reading the input image, template report, or text.
3. **Use `add_svg_icon` directly (never probe icon URLs manually)**: `add_svg_icon(slide, name, left, top, size, color_hex)` handles built-in offline icons (`clock`, `star`, `table`, `lightbulb`, `chevron`, `check`, `warning`, `chart`, `trend`, `users`, `target`, `layers`, `doc`, `shield`, `info`, `arrow_right`) at 0ms, and automatically resolves other names via fast CDN mirrors (`2.5s` timeout, auto-recolor, `%TEMP%` cache, safe offline fallback). **Never** run separate network test commands first.
4. **No slow multi-round visual QA loops**: The user's own eyes and mouse in PowerPoint are faster than multi-pass AI polish loops.
   - When drawing live into an open PowerPoint window, skip extra polish loops and let the user inspect/tweak immediately (`Ctrl+Z` is always supported).
   - When building offline/headless files, export at most **1 quick PNG check** (`export_slide_png`, ~0.24s) for dense slides only to catch severe clipping, data errors, or overlap — **never** run a multi-turn visual-judge loop unless explicitly requested.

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

## 1. Color & Template Input (User-First, Zero Over-Engineering)

Do **not** invent complex multi-color systems when the user already has a color preference or a template. Resolve palette in this exact priority order:

1. **User-Uploaded PPT Template (Auto-Extract in <0.5s)**:
   Whenever the user provides a `.pptx` template or reference deck ("用这个模板的风格/配色"), run the extractor first and reuse its exact `PALETTE`, font, and canvas dimensions:
   ```powershell
   python "<SKILL_DIR>\scripts\extract_template_style.py" "path\to\template.pptx"
   ```
   - Never overwrite the user's original `.pptx` unless explicitly asked; output a new `<stem>_updated.pptx` (or create a backup first).
2. **User-Specified Color Slot**:
   If the user gives 1–2 colors or a vibe (e.g. "主色 `#0F4C81`" / "深红政务风" / "学术蓝青"), lock strictly to those colors and derive only clean light tints/borders from them.
3. **Default Fallback (When Unspecified)**:
   Pick **1 topic-appropriate primary color + 1 accent color** on a clean neutral background (avoid rainbow multi-color clutter).

---

## 2. Visual Style Options & Zero-Latency Aesthetic Baseline

Choose the visual preset based on the user's intent (zero extra runtime cost — applied directly in the first build pass):

### Preset A (Default): Crisp Web-UI Card Style (`webui`)
Best for daily business reports, policy/data briefings, and rapid slide reconstruction where clean structure beats cluttered Word-style slides.
- Freely use the fast UI building blocks: `add_header_banner`, `add_left_accent_card`, `add_card_box`, `add_pill_badge`, `add_styled_table`, `add_native_chart`, `add_timeline`, `add_svg_icon`.
- Let AI play to its strength: crisp alignment, clear visual containers, clean badges, and high scanability.

### Preset B (Optional): ZCode-Style Frameless Editorial (`editorial`)
Use when the user asks for **"高级感 / 去 AI 味 / 极简无框 / 发布会风 / ZCode 风格"** (layout reference: `神经网络入门.pptx`):
- **Color-Agnostic (No Fixed Palette)**: Never lock to purple/amber or any preset hue. Actual colors always follow Section 1 (user template → user-specified colors → topic-matched palette). Optional **dark-light contrast** (dark cover/closing + light content slides, or all-light / all-dark) is purely a brightness rhythm, never a color restriction.
- **Container-Free Grouping First**: Organize content via alignment, generous whitespace, `add_clean_header` (single-textbox baseline-aligned number + title + 1-line takeaway), `add_bullet_heading`, `add_hairline` (1px subtle dividers), and `add_tinted_band` (full-bleed soft tint strip) — instead of boxing every paragraph in bordered cards.
- **Strict Anti-AI-Slop Guardrails (in `editorial` mode only)**:
  - **No** top header banners, **no** decorative title underlines, **no** left-edge accent stripes on cards.
  - Keep card-grid slides to **≤ 1 in 5** content slides and never on consecutive slides.
- **Visual Focal Point & Native Diagrams**: Every content slide has ONE clear focal point (`add_native_chart`, native mechanism/flowchart diagram like a Graphical Abstract, numbered step chain, academic 3-line table, or oversized stat) — avoid all-text bullet slides.

### Shared Zero-Latency Aesthetic Baseline (Both Presets)
Always apply these lightweight rules on the first pass so the user rarely needs to drag boxes afterward:
- **Visual-First & High Signal-to-Noise (能用图就不用字)**: Favor native diagrams, mechanism flows, native charts (`add_native_chart` — defaults to sleek 270° bottom-transparent-to-top-solid gradient bars + dashed horizontal gridlines; set `bar_gradient=False` / `grid_dashed=False` if needed), and clean 3-line tables (`add_styled_table(..., style="three_line")` — strips all default white cell borders, uses `1.0pt` top/bottom rules, `0.5pt` header rule, and `0.25pt` dashed inner dividers by default).
- **Projection-Grade Hierarchy & Proximity (内紧外松 + 结论权重第二)**:
  - **Size ladder**: Cover title `40–56pt` > Slide title `24–28pt` > **Takeaway conclusion bar `add_takeaway_pill` (`16pt`, strictly ≥ subtitle size, height `46–48pt`)** ≥ Top subtitle `15pt` > Body `13–15pt` > Captions/sources `≥ 10.5–12pt` (oversized KPI callouts `32–56pt`).
  - **Proximity (内紧外松)**: Keep heading-to-own-description gap tight (`3–5pt`, automatic in `add_bullet_heading` & `add_icon_heading`), and keep distinct items clearly separated (`≥ 18–22pt`). Never let intra-group spacing equal inter-group spacing.
- **Icon Badge Standard (默认浅色半透明圆角底框)**:
  - Always place icons inside a soft translucent rounded-square backdrop (`add_icon_badge` / `add_icon_heading`, 12% accent tint) rather than placing tiny bare SVG icons beside large text.
  - For feature/strategy cards, prefer **vertical stacking** (icon badge on top → title → subtitle → divider → body, like modern web cards); when placing an icon horizontally beside a heading or KPI, ALWAYS use `add_icon_heading()` so the badge scales proportionally (`~1.4×` font size) and locks its vertical center to the text.
- **No Monotonous Layouts**: In multi-slide decks, never repeat the exact same grid layout on two consecutive slides; alternate naturally across Cover → KPI/Summary → Comparison/Native Table → Native Chart → Process/Timeline/Mechanism Diagram → Takeaway/Closing.
- **Breathing Room & Contrast**: Keep clean outer margins (`≥ 28–36pt`), consistent inner padding, strong text-to-background contrast, and concise phrasing that fits its box without clipping.

---

## 3. Execution Modes

1. **Live COM Direct Edit (Default on Windows)**:
   - Use `connect_ppt()` + `app.StartNewUndoEntry()` so the user can revert with `Ctrl+Z`.
   - If the user has a presentation open and wants to edit the current page, use `app.ActiveWindow.View.Slide`; if creating a new output file, call `create_widescreen_presentation(app)`, build slides, save via `save_presentation_safe(pres, out_path)`, and leave visible if interactive.
2. **Single-Slide `python-pptx` Offline Build (Only if COM is unavailable)**:
   - Build a standalone 16:9 (`13.333 x 7.5` in) `.pptx`. Always include `<a:ea typeface="微软雅黑"/>` (or extracted template font) and `shape.shadow.inherit = False`.
3. **Pure VBA Code Mode (When the User Explicitly Requests VBA)**:
   - Read [references/vba_rules.md](./references/vba_rules.md) and output complete, copy-paste-ready MS PowerPoint VBA strictly following all rules (`NameFarEast`, `Bold = msoTrue`, `ByVal`, `ChrW(8226)`, `Adjustments.Item(1) = 0.5`, `End Sub`).

---

## 4. Core Workflows

### Workflow A: High-Aesthetic Web UI -> Native PPT
1. Design a crisp `1280x720` HTML + Tailwind/CSS layout (`demo.html`) matching the chosen preset (`webui` or `editorial`) and let the user preview/approve the style freely.
2. Convert the approved HTML directly into native editable PowerPoint shapes, tables, mixed-style text, and inline SVG icons using [scripts/html_to_ppt.py](./scripts/html_to_ppt.py):
   ```powershell
   python "<SKILL_DIR>\scripts\html_to_ppt.py" slide.html --out out.pptx --png preview.png
   # Or draw straight onto the currently open PowerPoint slide:
   python "<SKILL_DIR>\scripts\html_to_ppt.py" slide.html --active
   ```
   Never flatten the whole slide into a bitmap.

### Workflow B: Screenshot -> Native Editable & Beautified Slide
1. If the screenshot contains small/dense text, crop dense regions with `Pillow` once so every word and number is transcribed accurately.
2. Rebuild as native editable 16:9 shapes in the selected preset (`webui` by default, or `editorial` if requested). Write speaker notes into `slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text` if present.

### Workflow C: Text / Outline -> Multi-Slide Deck
1. Structure the text into varied slide types (Cover → Summary/KPI → Two-Column/Diagram/Native Table → Native Chart → Process/Timeline → Takeaway/Closing).
2. Generate all slides in one Python COM script pass.

### Workflow D: Template-Matched Deck (Upload `.pptx` Template)
1. Run `extract_template_style.py` on the uploaded `.pptx` to get exact canvas size, palette, fonts, and layout mode.
2. Match the extracted palette & typography directly in the new slides (or preserve/clone the template's native slides via `python-pptx` if the user wants strict master inheritance).

---

## 5. Non-Negotiable Technical, Copy & Typography Standards

- **All Text Bold by Default (User Preference)**: Every text element on the slide — titles, subtitles, body, bullets, tables, charts, timelines, badges, and captions — MUST be bold (`bold=True` / `font.bold = True` / `.Font.Bold = msoTrue` / CSS `font-weight: 700`) unless the user explicitly asks for unbolded text. Differentiate hierarchy via **size and color** (`text_dark` vs `text_muted` vs `primary`/`accent`).
- **No Trailing Periods (User Copy Habit)**: Do **NOT** put trailing Chinese/English periods (`。` / `.`) at the end of slide bullet points, short paragraphs, subtitles, or takeaway bars. Keep copy crisp and display-oriented.
- **Cross-App Baseline Alignment (PowerPoint + WPS Zero Drift)**:
  - **Never** split a section number (`01`) and title (`缘起`) into two separate top-aligned textboxes with different font sizes — always put them in **ONE textbox at the same font size** and recolor the prefix with `Characters()` (handled automatically by `add_clean_header`).
  - **Never** place an independent `OVAL` dot manually beside a top-aligned heading textbox, and **never** split a bullet heading and its description into separate misaligned boxes — use `add_bullet_heading()` (single textbox with shared hanging indent so heading text and description lines align on the exact same vertical guide).
  - **Never** manually eyeball `y` offsets for an icon beside a heading — use `add_icon_heading()` (translucent rounded badge center-locked to `MSO_ANCHOR_MIDDLE` text).
- **Dual Font Binding**: Always set both `.Font.Name` and `.Font.NameFarEast` (`微软雅黑` or extracted template font).
- **Paragraph & Bullets**: Set `.ParagraphFormat.Alignment`, `SpaceWithin = 1.2`, `SpaceAfter = 6`, and Unicode `\u2022  ` (`ChrW(8226)` in VBA).
- **No Unwanted Shadows**: Call `disable_shadow(shape)` on all flat UI shapes/cards/takeaway bars.
- **CSS Left-Accent Card (when used in `webui` mode)**: `msoShapeRoundedRectangle` (`Adjustments[1] = 0.5`, sent to back) + `msoShapeRectangle` at `cLeft + lineW / 3`, grouped via `.Group()` (handled automatically by `add_left_accent_card`).
