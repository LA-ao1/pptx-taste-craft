# Nano Banana 3 Visual Assets Pipeline (v4.5)

Use Antigravity's built-in `image-generator` subagent (powered by Nano Banana 3, zero external API key required) to generate cohesive visual assets for `pptx-taste-craft`.

## 1. Visual Tiers (`visual_tier`) & Style Reference

1. **Declare `visual_tier` in Phase 2 brief** (for ~10 slides; scale proportionally):
   - **`restrained`** (academic / formal executive): **2–4** generated assets (cover + divider backdrops, minimal icons).
   - **`balanced`** *(default)*: **4–7** generated assets (cover/closing backdrops + 1–2 subtle textured content backdrops + 1–2 transparent styled frames or 3D icons, reused across sections).
   - **`rich`** (courseware / launch keynote / creative): **6–10** generated assets (section-varied backdrops, multiple styled frames, rich illustrations).
2. **Style Reference first (Built-in Style Library or one-way contamination rule):**
   - **For the 14 built-in presets (zero cold start):** Every preset ships with a curated 16:9 visual reference (`<SKILL_DIR>/assets/style_library/style_refs/<preset>.jpg`) and a text-free 3×3 reusable icon sheet (`<SKILL_DIR>/assets/style_library/asset_sheets/<preset>.jpg`). Pass `asset_sheets/<preset>.jpg` (preferred, zero demo text) — or `style_refs/<preset>.jpg` (explicitly noting *"match style/texture/palette only, do not copy demo text"*) — as the single Style Reference to `image-generator`.
   - **Reusable local backdrops, icons & SVG text frames first (14 16:9 backdrops + 126 icons + 84 vector SVG frames):**
     - **Generic 16:9 backdrops (prioritize built-in library for content slides):** Every preset includes a clean, text-free 1920×1080 JPEG backdrop at `<SKILL_DIR>/assets/style_library/backdrops/<preset>.jpg` (open-licensed sources tracked in `backdrops/SOURCES.json`). Reuse it across all content slides to keep the deck background unified, and reserve Template B for bespoke cover/transition hero backdrops.
     - **Text frames (prioritize built-in SVGs):** Every preset includes 6 transparent hollow vector text frames at `<SKILL_DIR>/assets/style_library/text_frames/<preset>/<preset>_frame_01.svg .. 06.svg`. Place and **freely stretch/adjust** them to match any page layout via `il, it, iw, ih = sk.add_svg_frame(s, svg_path, x, y, w, h, stretch=True, backdrop_color=pal.card)`, then fill native editable text inside `(il, it, iw, ih)`. Generate bespoke frames with Template C only when the slide genuinely needs a custom theme frame not covered by the 6 built-in variants.
     - **Icons:** Before generating generic icons/ornaments with `image-generator`, check `asset_sheets/<preset>.jpg` and slice matching cells (`1..9`, row-major) into transparent RGBA PNGs locally via `python "<SKILL_DIR>/scripts/slice_asset_sheet.py" <preset> --index <1..9> --out icon.png` (edge-connected background removal preserves enclosed fills and works on both light and dark sheets).
   - **For custom styles outside the 14 presets:** Generate and validate the hardest RGBA foreground subject (or styled frame) **first**, then pass its absolute path as the single Style Reference to all subsequent calls. Never use an opaque backdrop as style reference for a transparent foreground.
3. **Traceable prompt log (`prompts/assets_prompts.json`):** Record `visual_tier`, `style_anchor`, `style_ref_path`, `style_ref_sha256`, per-asset `prompt`, `attempts`, `fallback_used`, and `output`. Regenerating `style_ref_path` invalidates downstream assets.

## 2. Style Presets (14 Community-Vetted Styles + Custom)

Pick **one** preset per deck (or propose 2–3 in Phase 1). Custom user styles or reference images override these directly.

| Preset ID | Recommended `palette` (Surface) | CJK Display / Body Font | English `style_anchor` (paste into prompts) | Backdrop & Hollow Styled Frame Texture | Best For |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `handdrawn_notebook` | `chinese_editorial` / `swiss_minimal` (Light) | `楷体` or `微软雅黑` Bold / `微软雅黑` | `Warm off-white rough paper sketch-note style, organic charcoal ink pen outlines, soft pastel blue/yellow/coral highlighter washes, charming handmade editorial clarity` | Subtle cream grid/paper grain backdrop; hand-drawn sticky-note or pen-outline hollow frames | Class talks, book shares, workshops |
| `keynote_glass_3d` | `modern_charcoal` / `executive_slate` (Light/Dark) | `微软雅黑` Bold / `微软雅黑` | `Apple Keynote minimalist 3D studio render, frosted translucent glass and brushed aluminum forms, soft volumetric rim lighting, refined high-contrast sheen` | Smooth studio light-mist or dark-slate gradient backdrop; thin frosted-glass rim hollow frames | Product launches, AI/tech pitches |
| `executive_minimal` | `executive_slate` (Light) | `微软雅黑` Bold / `微软雅黑` | `Ultra-clean modern consulting aesthetic, refined matte architectural surfaces, crisp hairline geometry, restrained slate and steel accents, abundant calm negative space` | Faint matte light-gray architectural backdrop; hairline metallic-accent hollow frames | Strategy decks, quarterly reviews |
| `editorial_swiss` | `swiss_minimal` (Light) | `华文中宋` (fallback `宋体`) / `微软雅黑` | `High-end editorial print magazine aesthetic, refined matte art-book paper grain, subtle halftone accents, balanced modernist geometry, intellectual monochrome and muted earth tones` | Matte art-paper backdrop; crisp asymmetric editorial hairline hollow frames | Brand proposals, luxury, design talks |
| `oriental_ink` | `chinese_editorial` (Light/Dark) | `华文中宋` (fallback `宋体`) / `微软雅黑` | `Contemporary Chinese editorial ink-and-wash aesthetic, warm Xuan paper texture, delicate ink brushwork and feibai dry-brush strokes, subtle vermilion seal and antique gold accents` | Warm Xuan paper grain or dark ink-gold wash backdrop; fine ink-line + corner-seal hollow frames | Humanities, culture, literature |
| `academic_clean` | `academic_editorial` (Light) | `华文中宋` (fallback `宋体`) / `微软雅黑` | `Clean scientific publication aesthetic, crisp vector-inspired 3D schematic forms, neutral cool-white laboratory lighting, high clarity and geometric precision` | Ultra-clean pale stone/white backdrop; minimal thin academic border frames | Thesis defense, lab seminars, papers |
| `warm_paper_flat` | `forest_stone` / `chinese_editorial` (Light) | `华文中宋` (fallback `宋体`) / `微软雅黑` | `Warm tactile cut-paper and retro flat editorial illustration, gentle layered paper shadows, organic earth and cream tones, friendly storytelling warmth` | Soft cream textured paper backdrop; layered cut-paper edge hollow frames | Storytelling, training, NGO talks |
| `dark_cyber_dash` | `modern_charcoal` (**Dark**) | `微软雅黑` Bold / `微软雅黑` | `Sleek dark engineering dashboard aesthetic, deep charcoal carbon surface, subtle cyan and amber micro-glow accents, precision wireframe 3D geometry` | Deep charcoal subtle micro-grid backdrop; thin neon-rimmed HUD hollow frames | Dev conferences, architecture, data |
| `claymorphism_3d` | `chinese_editorial` / `swiss_minimal` (Light) | `微软雅黑` Bold / `微软雅黑` | `Playful yet polished 3D claymorphism render, smooth matte extruded rounded clay forms, soft pastel mint/coral/peach/amber accents, gentle studio ambient occlusion lighting` | Soft warm off-white studio gradient backdrop; puffy matte-clay rounded hollow frames | Education, SaaS onboarding, explainers |
| `isometric_tech` | `executive_slate` / `academic_editorial` (Light) | `微软雅黑` Bold / `微软雅黑` | `Crisp 3D isometric technical illustration, clean architectural vector-3D surfaces, soft ambient occlusion shadows, cool slate and steel-blue precision accents` | Subtle pale cool-gray isometric dot-grid backdrop; crisp technical corner-bracket hollow frames | Cloud architecture, pipelines, systems |
| `chalkboard_lecture` | `forest_stone` / `modern_charcoal` (**Dark**) | `楷体` or `微软雅黑` Bold / `微软雅黑` | `Classroom matte slate chalkboard aesthetic, textured dark charcoal-green board surface, delicate white and pastel chalk-dust line sketches, warm instructional charm` | Matte dark slate-green/charcoal chalkboard backdrop; hand-drawn white/pastel chalk hollow frames | Lectures, tutorials, math/science classes |
| `blueprint_engineering` | `executive_slate` (**Dark**) | `微软雅黑` Bold / `微软雅黑` | `Technical architectural blueprint aesthetic, deep cobalt-navy matte drafting paper, ultra-crisp white and pale-cyan wireframe lines, subtle precision grid and drafting ticks` | Deep navy blueprint paper with faint coordinate grid; fine white drafting-rule + tick-mark hollow frames | Engineering, hardware, system design |
| `bauhaus_geometric` | `swiss_minimal` (Light) | `微软雅黑` Bold / `微软雅黑` | `Bauhaus modernist geometric poster aesthetic, bold flat primary forms (circles, triangles, diagonals), matte off-white art paper, striking vermilion, deep cobalt, mustard and charcoal accents` | Warm off-white matte poster paper backdrop; crisp geometric color-corner hollow frames | Portfolios, creative pitches, art direction |
| `neo_pop_bento` | `chinese_editorial` / `swiss_minimal` (Light) | `微软雅黑` Bold / `微软雅黑` | `Vibrant Digital Neo-Pop and Bento UI aesthetic, tactile soft-edged organic shapes, energetic coral, mint and sunny-yellow highlights on clean neutral cream surfaces` | Soft neutral cream/light-gray matte backdrop; playful rounded modular Bento hollow frames | Marketing, startup pitches, youth events |

> **CJK font matching:** Check `scripts/check_env.py` output before building; if a serif preset specifies `华文中宋` and it is absent on the machine, fall back to OS built-in `宋体` (never leave serif presets falling back to generic sans-serif). Pass the chosen CJK font explicitly via `font_name=pal.font_display` / `pal.font_body` (or override the palette field) so `<a:ea>` binds cleanly.
> **Unified deck background (mandatory):** Lock **one** surface polarity (Light or Dark) and one matching background material/texture for the **entire** deck before generating backdrops or composing slides. Keep cover, content, transition, and closing slides on that same surface—pair cover/transition backdrops with a subtle textured content backdrop (Template B) in the same tone, and align `dark=True/False` on `add_chrome`, `add_table`, `add_native_chart`, plus `backdrop_color` (`pal.dark_card` on Dark, `pal.card` on Light). For dark-surface presets (`dark_cyber_dash`, `chalkboard_lecture`, `blueprint_engineering`), keep every slide on `pal.dark_bg` + `pal.cream_light` / `pal.cream_muted` text and dark scrim (`pal.dark_bg`) so contrast stays `>= 4.5:1`.
> **Adapting external community prompts:** When pasting any third-party NotebookLM/Midjourney PPT prompt, **strip all text/typography/bullet/layout instructions** (e.g., "bold title at top left", "3 bullet points", "monospaced text") — keep only surface material, lighting, line style, and color mood so native PPT text never collides with baked-in AI text.

## 3. Prompt Templates

**Standard `<negative_constraints>` (append to every image prompt):**
`no text, no letters, no numbers, no words, no typography, no labels, no logos, no watermarks, no UI buttons, no mock bullet points, no distorted geometry`

### Template A — Native 4-Channel Transparent RGBA Icon / Hero (`--expect-rgba --autocrop`)

```text
Generate a single isolated <subject description> on a true 4-channel transparent alpha background (RGBA PNG).
Style: <style_anchor> (anchored to <palette.primary>, <palette.accent>).
Composition: Centered subject with ~10% clean transparent padding on all four sides, nothing clipped at edges, zero solid backdrop, zero floor plane, zero drop shadow extending to borders, zero checkerboard pattern.
Constraints: <negative_constraints>.
```

### Template B — 16:9 Atmospheric or Subtle Content Backdrop (`--expect-opaque --aspect 16:9`)

Save opaque 16:9 backdrops as **JPEG (`quality=88`)** when delivering large decks to keep `.pptx` file size compact.

```text
Create a 16:9 widescreen presentation background image only, matching the lighting and color palette of the attached Style Reference.
Color mood: <palette.dark_bg_hex / palette.canvas_hex + primary + accent>.
Composition: <For cover/divider/thesis: keep safe zone calm and low-contrast for overlaid typography; place focal lighting on the opposite side. For logic/content slides: keep the entire canvas ultra-clean, subtle texture, low contrast, and uncluttered so native text, tables, and charts stay effortlessly readable.>
Constraints: <negative_constraints>, clean edge-to-edge bleed.
```

### Template C — Hollow Transparent RGBA Styled Text Frame (`--expect-rgba --kind styled_frame`)

Generate **outer border/corner ornaments only with a 100% transparent hollow center**, matching the slot aspect ratio (within `<= 12%`). Fill the interior natively via `backdrop_color` + `add_textbox` so text contrast and editability stay 100% deterministic:

```text
Generate a single isolated decorative rectangular frame / border ring on a true 4-channel transparent alpha background (RGBA PNG), matching the attached Style Reference.
Style: <style_anchor> (refined border lines, corner accents, or subtle metallic/ink trim matching <palette.primary> / <palette.accent>).
Composition: Rectangular frame matching <slot aspect ratio, e.g. 4:3 or 16:10> with ~8% clean transparent margin outside the outer border and a 100% transparent, completely empty hollow interior center.
Constraints: <negative_constraints>, zero interior fill, zero baked-in text, zero placeholder lines, zero checkerboard.
```

## 4. Concurrency, QA & Fallback Chain

- **Concurrency cap:** Dispatch `invoke_subagent(TypeName="image-generator", ...)` in batches of **at most 3 concurrent calls**; wait for the current batch to finish before starting the next.
- **Asset QA (non-destructive):**
  - Icons / heroes (`*_clean.png` output, keeps soft glow `alpha > 2` and 4% padding):
    `python "<SKILL_DIR>/scripts/validate_assets.py" <files...> --expect-rgba --autocrop --json`
  - Styled text frames (preserves 8% outer margin and warns on interior clutter):
    `python "<SKILL_DIR>/scripts/validate_assets.py" <files...> --expect-rgba --kind styled_frame --json`
  - Backdrops (`3.5%` relative aspect tolerance + `crop_loss_pct`):
    `python "<SKILL_DIR>/scripts/validate_assets.py" <files...> --expect-opaque --aspect 16:9 --json`
- **Fixed fallback chain (max 2 retries per asset):** Retry up to **2 times** with stronger explicit RGBA/no-text constraints → `scripts/blend_artwork.py` → native `slide_kit` shapes (`add_rect` / `add_hairline`). Record `fallback_used` in `prompts/assets_prompts.json`.
- **Assembly:**
  - **Logic/content slide backdrops:** pair `bg = sk.add_picture_cover(..., to_back=True)` with `sk.add_scrim(s, pal.canvas, opacity="auto", direction="full", after_shape=bg, bg_img=bg_path, text_rect=(0.65, 0.5, 12.0, 6.4), text_color=pal.ink_body)` so clean regions stay transparent (`~0`) while bright/noisy spots auto-guard WCAG 4.5:1.
  - **Styled frames:** `il, it, iw, ih = sk.add_styled_frame(s, frame_path, x, y, w, h, backdrop_color=pal.card)` (auto-detects the transparent hole and places a native `pal.card` fill behind the border), then fill text inside `(il, it, iw, ih)`.
