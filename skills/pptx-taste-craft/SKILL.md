---
name: pptx-taste-craft
description: Create or redesign natively editable PowerPoint (.pptx) decks from scratch or via SVG round-trip. Use for editable slides, reports, or courseware.
metadata:
  version: "4.5.1"
  license: "MIT"
---

# PPTX Taste Craft (v4.5)

Compose natively editable `.pptx` decks with drawing primitives, driven by a declared design brief. Keep `<SKILL_DIR>` self-contained for local `.pptx` output.

## Design Contract

Two rule tiers — keep them distinct:
- **Lint-enforced** (geometry, overlap, off-canvas, type floors, filled-block budget, unfilled placeholders): verified by `lint_pptx.py --strict`.
- **Design discipline** (whitespace, one thesis per page, structural variety, ornament restraint): verified visually at Gate B.

Exact tokens, palettes, copy budgets, and font portability live in [references/taste-design-system.md](./references/taste-design-system.md) and `slide_kit.TOKENS`.

1. **Thesis-first composition.** Derive every page's geometry from its own single thesis; split any slide carrying two theses. Give consecutive pages distinct structural signatures.
2. **Color, contrast & unified background.** Pick **1** WCAG-verified palette from `slide_kit.PALETTES` and lock **1** deck-wide background surface (light or dark, matching the preset/brief) and cohesive texture across every slide (cover, content, dividers, and closing); reserve `SEMANTIC_PAIRS` for 3–4 parallel categories.
3. **Mode-locked scale & copy.** Honor the chosen `presenting` / `reading` type floors and copy budgets; move extended narrative into `sk.add_notes(...)` rather than shrinking below the floor.
4. **Restrained ornament & data honesty.** Include eyebrows, badges, pills, icons, or section numbers only when they carry navigation or semantic grouping. Ground charts in real quantitative data and express qualitative trends via timelines, split layouts, or display type; reserve tables for ≥ 4 items or multi-attribute matrices (max 1–2 per deck unless data-heavy) and use typographic/split layouts for 2–3 item comparisons.
5. **Safe zone & brief unity.** Keep body text inside `TOKENS["text_safe_margin_x_in"]` (artwork/accent bars may bleed to `0.0 in`) and unify varied layouts through one brief (locked background surface & texture, grid, spacing unit, one recurring motif).

## Routes

- **From scratch (default):** follow Phases 0–7 below.
- **Edit existing `.pptx` (round-trip):** run `scripts/roundtrip_pptx.py export deck.pptx --out-dir ./svg_pages`, edit target `slide_XX.svg`, then `apply deck.pptx --svg-dir ./svg_pages --slides 2,4 --out patched.pptx` (preserves masters and untouched slides), then verify with Gate A and Gate B.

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
- **Visuals (3 tiers):** `built-in library + Nano Banana 3` \| `built-in offline library only` (14 16:9 backdrops + 84 SVG frames + 126 SVG icons + native charts) \| `pure typography & native charts`

### Phase 2 — Design Brief & Page Plan
Lock an internal brief **before** any slide code: **Grid**, **Type scale** (3–4 sizes), **Spacing unit**, **One motif**, **Color roles & unified background** (one locked light/dark surface and cohesive texture across every slide), **Visual tier** (`restrained` / `balanced` default / `rich`), **Data & table budget** (per Contract #4), and **Page rhythm** (dense ↔ breathing, full-bleed ↔ structured, `<= 2` consecutive text-only content slides in `balanced`/`rich` — create rhythm via composition and density rather than flipping background polarity).

Write a one-line plan per slide:
```text
P04 | job: 让读者看到节气是被"测"出来的 | dominant: 横向时间轴 | support: 4 个节点短句 | cut: 装饰编号 | signature: 横轴+等距节点
P06 | job: 用视觉大片引出核心主张   | dominant: NB3氛围底图 | support: 左侧大标题   | cut: 卡片框   | signature: 全铺底图+左遮罩 | safe:left55
```
For full-bleed slides (`cover` / `divider` / `thesis`), add `safe:<left55|right55|bottom45|top45>` to align image prompt, `add_scrim`, and text placement.
**Done when:** every slide has a distinct `signature` from its immediate neighbors.

### Phase 3 — Assets & Charts
- **Charts:** use `sk.add_native_chart(...)` for standard series; reserve 300-DPI transparent Matplotlib PNGs (static `.ttf/.ttc` fonts) for complex diagrams (polar, dual-axis, maps).
- **Built-in 14-style library (`assets/style_library/`):**
  - **14 generic 16:9 backdrops (`assets/style_library/backdrops/<preset>.jpg`):** ready-to-use, text-free 1920×1080 surface backdrops (with provenance in `SOURCES.json`) for deck-wide background unity; place via `bg = sk.add_picture_cover(s, backdrop_path, 0.0, 0.0, 13.333, 7.5, to_back=True)` + `sk.add_scrim(..., opacity="auto", after_shape=bg, ...)`.
  - **84 SVG text frames (`assets/style_library/text_frames/<preset>/`):** place via `il, it, iw, ih = sk.add_svg_frame(s, svg_path, x, y, w, h, stretch=True, backdrop_color=pal.card)` and put native text inside `(il, it, iw, ih)`.
  - **126 SVG icons (`assets/style_library/icons/<preset>/icon_01..09.svg`):** place via `sk.add_svg_icon(s, svg_path, x, y, size=0.48, color=pal.primary)` as native recolorable DrawingML shapes.
- **Custom SVG diagrams:** compile `<rect>`, `<circle>`, `<path>`, `<text>` into native DrawingML shapes and editable textboxes via `sk.add_svg_diagram(s, svg_source, l, t, w, h, palette=pal)`.
- **Bespoke AI visuals (Nano Banana 3):** follow [references/nano-banana-assets.md](./references/nano-banana-assets.md) for custom backdrops/heroes; otherwise compose a clean typography/chart page with zero empty cavities.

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
Use `sk.add_table(...)` (instead of raw `slide.shapes.add_table`) to preserve `<a:ea>` CJK + Latin font bindings.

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
**Done when:** every page satisfies its brief job, maintains one unified background style across the deck, and has zero visual defects (fix in one pass, re-lint, re-export).

### Phase 7 — Deliver
Report the `.pptx` path, page count, key brief choices, and font-embedding caveat if any non-OS font was used ([references/taste-design-system.md](./references/taste-design-system.md) §4).
