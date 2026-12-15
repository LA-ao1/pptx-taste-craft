---
name: pptx-taste-craft
description: Create or redesign natively editable PowerPoint (.pptx) decks from scratch or via SVG round-trip for PowerPoint/WPS, using built-in 14-style assets (126 SVG icons, 84 SVG frames) and optional Nano Banana 3 visuals. Use for editable slides, reports, or courseware.
metadata:
  version: "4.5.1"
  license: "MIT"
---

# PPTX Taste Craft (v4.5)

Compose natively editable `.pptx` decks from scratch with drawing primitives, driven by a declared design brief. Keep `<SKILL_DIR>` self-contained for local `.pptx` output (no web-CSS deck layers).

## Design Contract

Two rule tiers — keep them distinct:
- **Lint-enforced** (geometry, overlap, off-canvas, type floors, filled-block budget, unfilled placeholders): verified by `lint_pptx.py --strict`.
- **Design discipline** (whitespace, one thesis per page, structural variety, ornament restraint): verified visually at Gate B.

Exact tokens, palettes, copy budgets, and font portability live in [references/taste-design-system.md](./references/taste-design-system.md) and `slide_kit.TOKENS`.

1. **Thesis-first composition.** Derive every page's geometry from its own single thesis; split any slide carrying two theses. Give consecutive pages distinct structural signatures.
2. **Color & contrast.** Pick **1** WCAG-verified palette from `slide_kit.PALETTES`; reserve `SEMANTIC_PAIRS` for 3–4 parallel categories.
3. **Mode-locked scale & copy.** Honor the chosen `presenting` / `reading` type floors and copy budgets; move extended narrative into `sk.add_notes(...)` rather than shrinking below the floor.
4. **Restrained ornament & data honesty.** Include eyebrows, badges, pills, icons, or section numbers only when they carry navigation or semantic grouping. Never fabricate illustrative numbers to justify a chart on qualitative topics, and prefer typographic/split layouts over tables for simple 2–3 item comparisons.
5. **Safe zone & brief unity.** Keep body text inside `TOKENS["text_safe_margin_x_in"]` (artwork/accent bars may bleed to `0.0 in`) and unify varied layouts through one brief (grid, spacing unit, one recurring motif).

## Workflow

### Phase 0 — Pre-flight
```powershell
python "<SKILL_DIR>/scripts/check_env.py"
```
**Done when:** exits `0` (packages, renderer, and fonts verified). Follow any printed `[HINT]` to switch interpreters.

### Phase 1 — Clarify (unknowns only)
Ask once for anything unspecified:
- **Mode:** live projection (`presenting`) vs shareable document (`reading`)
- **Style & length:** propose 2–3 presets from [references/nano-banana-assets.md](./references/nano-banana-assets.md) (or accept a custom style / reference image) and target page count
- **Visuals (3 tiers):** `built-in library + Nano Banana 3` (bespoke backdrops + 84 SVG frames + 126 icons) \| `built-in offline library only` (zero AI generation — uses the 84 SVG frames + 126 local icons + native charts) \| `pure typography & native charts` (no frames/icons)

### Phase 2 — Design Brief & Page Plan
Write a short internal brief **before** any slide code locking: **Grid**, **Type scale** (3–4 sizes), **Spacing unit**, **One motif**, **Color roles**, **Visual tier** (`restrained` / `balanced` default / `rich`), **Data & table budget** (charts only for real/user-supplied quantitative data; tables reserved for ≥ 4 items or multi-attribute matrices, max 1–2 per deck unless data-heavy), and **Page rhythm** (light ↔ dark, dense ↔ breathing, `<= 2` consecutive text-only content slides in `balanced`/`rich`).

Write a one-line plan per slide:
```text
P04 | job: 让读者看到节气是被"测"出来的 | dominant: 横向时间轴 | support: 4 个节点短句 | cut: 装饰编号 | signature: 横轴+等距节点
P06 | job: 用视觉大片引出核心主张   | dominant: NB3氛围底图 | support: 左侧大标题   | cut: 卡片框   | signature: 全铺底图+左遮罩 | safe:left55
```
For full-bleed slides (`cover` / `divider` / `thesis`), add `safe:<left55|right55|bottom45|top45>` to align image prompt, `add_scrim`, and text placement.
**Done when:** every slide has a distinct `signature` from its immediate neighbors.

### Phase 3 — Assets & Charts
- **Native charts first (real data only):** use `sk.add_native_chart(...)` only when quantitative series are provided or grounded in source material; express qualitative trends via timelines, split layouts, or big-type callouts instead of synthetic percentages. Reserve 300-DPI Matplotlib PNGs for complex diagrams (polar, dual-axis, maps); pass a static `.ttf/.ttc` via `FontProperties(fname=...)` (no Variable Fonts on Windows). On textured backdrops, export transparently (`fig.patch.set_alpha(0)`, `ax.patch.set_alpha(0)`, `savefig(..., dpi=300, transparent=True, bbox_inches="tight")`).
- **Built-in 14-style library first (offline-ready):**
  - **84 vector SVG text frames (`assets/style_library/text_frames/<preset>/`):** prioritize these for decorative text boxes via `il, it, iw, ih = sk.add_svg_frame(s, svg_path, x, y, w, h, stretch=True, backdrop_color=pal.card)` — stretch freely to match the layout and place native text inside `(il, it, iw, ih)`.
  - **126 native vector SVG icons (`assets/style_library/icons/<preset>/icon_01..09.svg`):** place via `sk.add_svg_icon(s, svg_path, x, y, size=0.48, color=pal.primary)` — compiled directly into native PowerPoint DrawingML vector shapes (`<a:custGeom>`), crisp at any zoom and recolorable (legacy raster sheets remain in `asset_sheets/<preset>.jpg`).
- **Canonical SVG diagrams & round-trip editing:**
  - Use `sk.add_svg_diagram(s, svg_source, l, t, w, h, palette=pal)` (backed by `scripts/svg_engine.py`) to compile custom vector diagrams/flowcharts (`<rect>`, `<circle>`, `<path>`, `<text>`) directly into native DrawingML shapes and editable textboxes.
  - To edit specific slides of an existing `.pptx` template without disturbing its masters or untouched slides, use `scripts/roundtrip_pptx.py export deck.pptx --out-dir ./svg_pages` and `apply deck.pptx --svg-dir ./svg_pages --slides 2,4 --out patched.pptx`.
- **Bespoke AI visuals (Nano Banana 3):** when generating custom backdrops, heroes, or theme-specific frames via `image-generator`, follow [references/nano-banana-assets.md](./references/nano-banana-assets.md) (Style Reference, prompt templates, `validate_assets.py`, `add_scrim`, `blend_artwork.py`, concurrency & fallback). If no image is needed, compose a clean typography/chart page with zero empty cavities.

### Phase 4 — Compose Slides from Primitives
Read [references/composition-playbook.md](./references/composition-playbook.md) for scale contrast and negative-space principles, and [references/api-signatures.md](./references/api-signatures.md) for full primitive signatures. Build each page in order: **skeleton (`sk.Grid()`) → text hierarchy (`estimate_text_height_in`) → optional ornament → contrast & fit check**.

```python
import sys; sys.path.insert(0, r"<SKILL_DIR>\scripts")
import slide_kit as sk

pal = sk.get_palette("chinese_editorial")
prs = sk.new_presentation(palette=pal, mode="presenting")
g = sk.Grid()
s = sk.add_slide(prs)                    # use_title_layout=False when omitting set_page_title
sk.set_slide_bg(s, pal.canvas)
sk.set_page_title(s, 0.65, 0.5, 8.0, 0.6, "标题", pal, size_pt=28)
x, w = g.span(1, 6)
sk.add_textbox(s, x, 2.0, w, 1.2, "正文", font_name=pal.font_body, size_pt=18, color=pal.ink_body, palette=pal)
sk.add_notes(s, "演讲备注")
```
Use `sk.add_table(...)` (never raw `slide.shapes.add_table`) to preserve `<a:ea>` CJK + Latin font bindings.

### Phase 5 — Gate A: Static Lint (mandatory)
```powershell
python "<SKILL_DIR>/scripts/lint_pptx.py" "path/to/deck.pptx" --strict --strict-boxes --mode <reading|presenting>
```
**Done when:** exits `0` with **0 errors** in the deck's build mode, and box-count / density / pacing warnings are reviewed.

### Phase 6 — Gate B: Rendered Visual Audit (mandatory)
```powershell
python "<SKILL_DIR>/scripts/export_slides.py" "path/to/deck.pptx" "path/to/preview" --width 1600 --contact-sheet 3x2
```
Inspect rendered PNGs via `read_file` (≤ 8 pages: `slide_XX.png` in batches ≤ 4; > 8 pages: contact sheets first, then full-res for cover, closing, and flagged pages).
**Done when:** every page satisfies its brief job with zero visual defects (fix in one pass, re-lint, re-export).

### Phase 7 — Deliver
Report the `.pptx` path, page count, key brief choices, and font-embedding caveat if any non-OS font was used ([references/taste-design-system.md](./references/taste-design-system.md) §4).
