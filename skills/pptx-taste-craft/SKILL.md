---
name: pptx-taste-craft
description: Create natively editable local PowerPoint (.pptx) decks composed from scratch for PowerPoint or WPS, optionally integrating Antigravity's built-in Nano Banana 3 (image-generator) for transparent RGBA visual assets and atmospheric backdrops. Use when building, designing, or redesigning slides, reports, or courseware that must stay editable.
metadata:
  version: "4.5.0"
  license: "MIT"
---

# PPTX Taste Craft (v4.5)

Build natively editable `.pptx` decks where **every page is composed from scratch**
with drawing primitives, driven by content and a declared design brief.

> **Path convention:** `<SKILL_DIR>` is the directory containing this `SKILL.md`.
> **Conflict guard:** keep this skill self-contained for local `.pptx` creation. Do
> not layer web-CSS deck skills or another PPT pipeline onto the same build.

---

## 0. The one rule

**Design each page from its own thesis.** Before writing any page code:

- Derive every coordinate and visual hierarchy directly from this page's content and job.
- Give adjacent pages distinct structural geometry so the deck reads as custom-composed rather than templated.

The toolkit gives you primitives. You give the deck its form.

---

## 1. Non-negotiable guardrails

Two kinds of rule live here, and they are not the same:

- **Lint-enforced** (geometry, text/table/chart/picture overlap, off-canvas, type
  floors, filled-block budget, unfilled title placeholders): `lint_pptx.py` reports
  these and exits non-zero under `--strict`.
- **Design discipline** (whitespace targets, palette choice, one-thesis-per-page,
  signature variety, ornament restraint): **not** machine-checked. You verify these
  yourself at Gate B. Do not claim the linter proves them.

Numeric limits and exact token values live in `slide_kit.TOKENS` and [references/taste-design-system.md](./references/taste-design-system.md).

1. **Color restraint & WCAG.**
   Pick **1** verified palette from `slide_kit.PALETTES` (all pairs pass WCAG AA `>= 4.5:1`). Use `palette.canvas` / `palette.dark_bg` as page backgrounds, and `palette.primary` + `palette.accent` on standard pages; use `SEMANTIC_PAIRS` only to separate 3–4 genuinely parallel categories.

2. **One thesis per page.**
   Every page carries a single idea the reader must leave with, maintaining generous whitespace per mode ([references/taste-design-system.md](./references/taste-design-system.md)). Split content across two pages whenever a single slide carries two theses.

3. **Mode-appropriate type scale & copy budget.**
   Honor the `reading` / `presenting` body/caption floors and copy budgets in [references/taste-design-system.md](./references/taste-design-system.md) (`presenting`: aim `<= 120–160` CJK chars / `<= 55` words per slide; push full narrative to `sk.add_notes(...)`). When copy exceeds its box or budget, tighten the wording or split the slide rather than shrinking below the floor.

4. **Ornament restraint.**
   Eyebrows, badges, pills, `01/02/03` numbers and counts are optional; include them only when they carry genuine chapter navigation, sequence, or compact metadata.

5. **Consistency comes from the brief.**
   Reusing a small set of declared values (grid, margins, type scale, spacing unit, one motif) unifies pages that differ in layout.

6. **Text safe zone.**
   Keep body text within `TOKENS["text_safe_margin_x_in"]` (`0.55 in`) of the left/right edges; artwork and accent bars may bleed to `0.0 in`.

7. **Two gates.** Static lint (`--strict`) and a rendered visual audit are both mandatory. See §6.

---

## 2. Workflow

### Phase 0 — Environment pre-flight

```powershell
python "<SKILL_DIR>/scripts/check_env.py"
```

Confirms `python-pptx`/`PIL`/`matplotlib`/`lxml`/`win32com`, a real PowerPoint (or
WPS/LibreOffice) renderer, font portability, and WCAG contrast for all palettes.
If the active interpreter lacks packages, follow the printed `[HINT]` to switch
interpreters — never hardcode a personal path into the skill.

**Font portability:** see [references/taste-design-system.md](./references/taste-design-system.md) §4; if non-OS fonts are used, remind the user to embed fonts or export a companion PDF.

### Phase 1 — Clarify (only what's genuinely unknown)

Three essentials, if the user hasn't said:
- **Delivery mode:** live projection (`presenting`) vs shareable document (`reading`)
- **Audience & tone:** visual style & palette family (propose 2–3 presets from [references/nano-banana-assets.md](./references/nano-banana-assets.md) or accept any custom style/reference image), approximate page count
- **Visual assets:** generate bespoke art, or pure typography / native charts

### Phase 2 — Design brief (this replaces the layout roster)

Write a short internal brief **before** any page code. It is the deck's constitution:

| Slot | What to lock |
| :-- | :-- |
| **Grid** | The underlying columns and margins you will honour on every page |
| **Type scale** | 3–4 sizes (display / body / caption) and where each is used |
| **Spacing unit** | One base unit (e.g. `0.24 in`) that all gaps are multiples of |
| **Motif** | **One** recurring visual device (a hairline, a seal, a corner rule) reused per page-role |
| **Color roles** | Which palette slot plays which role (canvas, primary, accent, muted) |
| **Visual tier** | `restrained` (2–4 assets/10 slides) \| `balanced` (default, 4–7) \| `rich` (6–10) |
| **Page rhythm** | The alternation of dense ↔ breathing pages, light ↔ dark; avoid `> 2` consecutive text-only content slides (`balanced`/`rich` tiers) |

Then write a **one-line page plan per slide** — *not* an archetype ID:

```
P04 | job: 让读者看到节气是被"测"出来的 | dominant: 横向时间轴 | support: 4 个节点短句 | cut: 装饰编号 | signature: 横轴+等距节点
P05 | job: 让读者理解 15° 的来历     | dominant: 圆形黄经图 | support: 右侧 3 条说明 | cut: 页眉     | signature: 左图右文
P06 | job: 用视觉大片引出核心主张   | dominant: NB3氛围底图 | support: 左侧大标题   | cut: 卡片框   | signature: 全铺底图+左遮罩 | safe:left55
```

For full-bleed visual slides (`cover` / `divider` / `thesis`), add `safe:<left55|right55|bottom45|top45>` so the image prompt, `add_scrim` direction, and native text placement share one source of truth.

`signature` is the page's structural fingerprint. **No two consecutive pages may
share a signature.** Non-adjacent reuse is fine on decks > 12 pages.

### Phase 3 — Assets & charts

- **Native charts first** — `sk.add_native_chart(...)` keeps data editable inside
  PowerPoint/WPS. Reserve 300-DPI Matplotlib PNGs for genuinely complex diagrams
  (polar, dual-axis, annotated maps). Pass a static `.ttf/.ttc` via
  `FontProperties(fname=...)`; never feed a Variable Font to Matplotlib on Windows.
  **Transparent export on textured backdrops:** whenever a Matplotlib figure is placed
  over a textured or generated backdrop, set `fig.patch.set_alpha(0)`, `ax.patch.set_alpha(0)`,
  and `fig.savefig(..., dpi=300, transparent=True, bbox_inches="tight")` so no opaque plot box shows.
- **Built-in Style Library & Nano Banana 3 visuals:** All 14 style presets ship with curated reference cards (`assets/style_library/style_refs/<preset>.jpg`), 3×3 reusable icon sheets (`assets/style_library/asset_sheets/<preset>.jpg`, 126 icons total), and **84 transparent hollow vector SVG text frames** (`assets/style_library/text_frames/<preset>/<preset>_frame_01..06.svg`).
  - **Prioritize built-in SVG text frames:** when placing decorative text boxes, **prefer the built-in 84 SVG frames first** via `il, it, iw, ih = sk.add_svg_frame(s, svg_path, x, y, w, h, stretch=True, backdrop_color=pal.card)` — freely stretch/adjust them to match the page layout and fill native editable text inside `(il, it, iw, ih)`. You may still generate bespoke frames via Nano Banana 3 when a custom theme requires it.
  - Slice ready-made transparent RGBA icons locally with `scripts/slice_asset_sheet.py`, and pass `asset_sheets/<preset>.jpg` (or `style_refs/<preset>.jpg`) directly as the Style Reference when invoking Antigravity's built-in `image-generator` subagent (Nano Banana 3) for bespoke backdrops, heroes, or custom frames following [references/nano-banana-assets.md](./references/nano-banana-assets.md) (obey the brief's `visual_tier`, `<= 3` concurrent calls, max 2 retries before fallback):
  - **Style-matched backgrounds (encouraged across all slides):** generate high-impact backdrops for `cover`/`divider`/`thesis` and subtle low-noise JPEG (q88) textured backgrounds for logic/content pages; validate with `scripts/validate_assets.py --expect-opaque --aspect 16:9`, place via `bg = sk.add_picture_cover(..., to_back=True)`, and guard readability with `sk.add_scrim(..., opacity="auto", after_shape=bg, ...)` (`direction="full"` on logic pages).
  - **Transparent RGBA styled text frames & 3D icons:** validate icons with `--expect-rgba --autocrop` (`sk.add_picture_fit(...)`) and hollow styled frames with `--expect-rgba --kind styled_frame`; place frames via `il, it, iw, ih = sk.add_styled_frame(..., backdrop_color=pal.card)` and fill native editable text inside `(il, it, iw, ih)`.
  - **Opaque paper-background illustrations:** blend to canvas with `scripts/blend_artwork.py` (default color-match is for light paper-background art only; use `--no-color-match` for dark/full-bleed).
  - If no image generation is needed or available, **do not leave cavities** — compose a page that needs no image (typography, native chart, diagram, or user-supplied photo).

### Phase 4 — Compose each page from primitives

Start every page the same way, then diverge:

1. **Skeleton first.** Place the dominant element and decide its geometry. Use
   `sk.Grid()` for column maths (it cannot drift past the frame) — never copy another
   page's coordinates.
2. **Then the text hierarchy.** One display line, one body voice, one caption voice.
   Size the box from `sk.estimate_text_height_in(text, pt, width_in, line_spacing)`
   before you commit to it.
3. **Then ornament — or nothing.** Add a rule, seal or number only if §1.4 says yes.
4. **Then contrast & overflow sanity.** Re-check that text stays inside its box and
   off the artwork.

Useful entry points (full list in [references/api-signatures.md](./references/api-signatures.md)):

```python
import sys; sys.path.insert(0, r"<SKILL_DIR>\scripts")
import slide_kit as sk

pal = sk.get_palette("chinese_editorial")
prs = sk.new_presentation(palette=pal, mode="presenting")   # mode is inherited by every slide

g = sk.Grid()                             # 12 cols, 0.65 -> 12.68, gutter 0.16
s = sk.add_slide(prs)                     # Title-Only layout (Outline View works)
sk.set_slide_bg(s, pal.canvas)            # dark page? use pal.dark_bg + cream_light text
sk.set_page_title(s, 0.65, 0.5, 8.0, 0.6, "标题", pal, size_pt=28)
x, w = g.span(1, 6)
sk.add_textbox(s, x, 2.0, w, 1.2, "正文", font_name=pal.font_body,
               size_pt=18, color=pal.ink_body, palette=pal)
sk.add_hairline(s, 0.65, 1.6, 3.0, 0.02, pal.accent)
sk.add_notes(s, "演讲备注")
```

> If a page omits `set_page_title` (cover, full-bleed, divider), pass `add_slide(prs, use_title_layout=False)` so no empty title placeholder remains.
> Always use `sk.add_table(...)` rather than python-pptx's raw `add_table` so CJK + Latin `<a:ea>` font bindings and palette styling are preserved.
> Full primitive signatures (`add_rect`, `add_textbox`, `add_chrome`, `add_native_chart`, `add_table`, etc.) live in [references/api-signatures.md](./references/api-signatures.md).

[references/composition-playbook.md](./references/composition-playbook.md) holds
the **composition principles** — scale contrast, negative space, motif recurrence,
and the "three questions before every page". Read it instead of looking for a layout.

### Phase 5 — Gate A: static lint (mandatory)

```powershell
python "<SKILL_DIR>/scripts/lint_pptx.py" "path/to/deck.pptx" --strict --strict-boxes --mode <reading|presenting>
```

Pass the **same mode the deck was built in**.

Must report **0 errors** (no overflow, no text/picture/table/chart overlap, no
distorted crops, no off-canvas shapes). Review box-count warnings: if a page turns
into a wall of rectangles, redesign it.

> Estimation margin: static em-width maths carries roughly `±15%` on dense mixed
> CJK/ASCII. Orphan-wrap hints stay `[WARN]` — resolve them in the visual audit.

### Phase 6 — Gate B: rendered visual audit

```powershell
python "<SKILL_DIR>/scripts/export_slides.py" "path/to/deck.pptx" "path/to/preview" --width 1600 --contact-sheet 3x2
```

- **≤ 8 pages:** inspect `slide_XX.png` in batches of **≤ 4**.
- **> 8 pages:** inspect the stitched contact sheets first, then full-res for the
  cover, the closing, and any flagged page.
- Judge against the brief: does each page read as *designed for its job*, or does
  it look like a reused skeleton? Fix defects in one pass, re-lint, re-export.

### Phase 7 — Deliver

Report the file path, page count, the brief's key choices, and the font-embedding
caveat if any non-OS font was used.

---

## Files in this skill

- **Design toolkit (primitives only):** [scripts/slide_kit.py](./scripts/slide_kit.py) —
  `TOKENS`, `PALETTES`, `SEMANTIC_PAIRS`, `new_presentation`, `add_slide`,
  `set_page_title`, drawing/text/chart/picture primitives, colour helpers.
- **Composition principles:** [references/composition-playbook.md](./references/composition-playbook.md)
- **Design system, palettes, numeric tokens, QA checklist:**
  [references/taste-design-system.md](./references/taste-design-system.md)
- **Primitive signatures & CLI flags:** [references/api-signatures.md](./references/api-signatures.md)
- **Pre-flight checker:** [scripts/check_env.py](./scripts/check_env.py)
- **Static linter:** [scripts/lint_pptx.py](./scripts/lint_pptx.py)
- **Slide exporter (PNG + contact sheets):** [scripts/export_slides.py](./scripts/export_slides.py)
- **Nano Banana 3 visual asset pipeline & prompts:** [references/nano-banana-assets.md](./references/nano-banana-assets.md)
- **Built-in 14-style reference, icon & SVG frame library:** `assets/style_library/` (`style_refs/`, `asset_sheets/`, `text_frames/`)
- **3×3 asset sheet RGBA icon slicer:** [scripts/slice_asset_sheet.py](./scripts/slice_asset_sheet.py)
- **2×3 text frame SVG vectorizer:** [scripts/vectorize_text_frames.py](./scripts/vectorize_text_frames.py)
- **RGBA/backdrop asset validator & autocrop:** [scripts/validate_assets.py](./scripts/validate_assets.py)
- **Artwork canvas blending:** [scripts/blend_artwork.py](./scripts/blend_artwork.py)
- **Regression tests:** [scripts/test_regression.py](./scripts/test_regression.py)
