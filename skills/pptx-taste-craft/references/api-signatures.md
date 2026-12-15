# Slide Kit API Reference (v4.5)

The toolkit is a set of **primitives**, not layouts. Compose pages by calling these.
Read this instead of loading `slide_kit.py` source.

---

## 1. Bootstrap, palettes, tokens

```python
import sys
sys.path.insert(0, r"<SKILL_DIR>\scripts")
import slide_kit as sk

pal = sk.get_palette("chinese_editorial")
# chinese_editorial | swiss_minimal | executive_slate | academic_editorial | modern_charcoal | forest_stone

prs = sk.new_presentation(palette=pal, mode="presenting", container_style="rule")
# mode: "reading" | "presenting"        container_style: "rule" | "open" | "tint" | "boxed"
```

**`Palette` fields** (RGB): `canvas, card, tint, dark_bg, dark_card, closing_bg,
primary, primary_bg, accent, accent_text, accent_bg, ink_dark, ink_body, ink_muted,
hairline, cream_light, cream_muted, gold`.
Hex fields: `canvas_hex, dark_bg_hex, closing_bg_hex`. Fonts: `font_display,
font_body, font_quote, font_latin_display, font_latin_body, font_num`.

**`sk.TOKENS`** keys: `slide_width_in, slide_height_in, text_safe_margin_x_in,
text_safe_margin_top_in, text_safe_margin_bottom_in, wcag_body_min, wcag_large_min,
box_budget, modes, container_styles, default_container_style, version`.

**`sk.SEMANTIC_PAIRS`** — 4 WCAG pairs `[(fg, bg), ...]`: Jade, Vermilion, Ochre, Slate.
Use only to separate 3–4 parallel categories.

---

## 2. Page lifecycle

```python
s = sk.add_slide(prs)                      # Title-Only layout -> Outline View + a11y
sk.set_slide_bg(s, pal.dark_bg)            # solid page background
sk.set_page_title(s, 0.65, 0.5, 8.0, 0.6, "标题", pal, size_pt=28)   # native title placeholder
sk.add_notes(s, "演讲备注")                 # speaker notes
```

| Signature | Notes |
| :-- | :-- |
| `add_slide(prs, use_title_layout=True)` | New slide; **inherits the deck's mode / container_style**. Pass `use_title_layout=False` if the page will not use `set_page_title` (avoids an empty title placeholder) |
| `set_slide_bg(slide, color)` | `color` is an RGB tuple |
| `set_page_title(slide, l, t, w, h, title, palette, size_pt=25, color=None, align=LEFT, char_space=0.6)` | Writes into `slide.shapes.title` when present (else a textbox) |
| `add_notes(slide, text)` | Speaker notes |
| `add_chrome(slide, page_num, total_slides, eyebrow, title, footer_label, palette, accent=None, accent_text=None, dark=False, right_badge=None, mode=None, container_style=None, title_pt=None)` | Optional standard frame: eyebrow, title, top/bottom hairlines, footer, page number. **Returns the body start Y (in)** — place body content there instead of hard-coding a top, so a 2-line title can never collide. `mode`/`container_style` default to the slide's inherited values; under `"open"` the divider rules are skipped; title size defaults to 28 pt presenting / 25 pt reading and its box height is auto-fitted |

---

## 3. Grid (coordinate maths, not a layout)

```python
g = sk.Grid(cols=12, left=0.65, right=12.68, gutter=0.16)   # defaults
g.col_w                      # 0.8558 in
g.x(3)                       # left edge of 1-based column 3
g.x(0), g.x(13)              # frame left (0.65), frame right (12.68)
g.span(3, 4)                 # (x, width) covering columns 3..6
g.width(4)                   # width of a 4-column span
```

`Grid` only does arithmetic — it decides nothing about your page. It exists so
hand-composed columns cannot drift past the frame.

---

## 4. Drawing primitives (all lengths in inches)

| Function | Purpose |
| :-- | :-- |
| `add_rect(slide, l, t, w, h, fill_color=None, line_color=None, line_pt=0.75, rounded=False, radius=0.06)` | Solid / outlined / rounded rectangle |
| `add_oval(slide, l, t, w, h, fill_color=None, line_color=None, line_pt=1.0)` | Circle / ellipse |
| `add_hairline(slide, l, t, w, h, color)` | 1px-like rule (give `w` **or** `h` a small value) |
| `send_to_back(slide, shape)` / `bring_to_front(slide, shape)` | Z-order |
| `set_alt_text(shape, title="", descr="")` | Accessibility alt text |

---

## 5. Text

| Function | Purpose |
| :-- | :-- |
| `add_textbox(slide, l, t, w, h, text="", font_name="微软雅黑", size_pt=12, color=None, bold=False, italic=False, align=LEFT, valign=TOP, line_spacing=1.28, latin_font=None, char_space=None, margins=(0,0,0,0), palette=None)` | Single-style paragraph |
| `add_rich_paragraphs(slide, l, t, w, h, paragraphs_spec, valign=TOP, margins=(0,0,0,0), palette=None)` | Multiple styled paragraphs |
| `set_run_font(run, font_name, size_pt, color, bold=False, italic=False, latin_font=None, char_space=None, palette=None)` | Style one run (binds `<a:ea>` + `<a:latin>`) |
| `estimate_text_lines(text, font_pt, box_w_in, char_space=0.0)` | **Estimate wrapped line count** before you size a box |
| `estimate_text_height_in(text, font_pt, box_w_in, line_spacing=1.28, char_space=0.0)` | Estimated rendered height (inches) to reserve |
| `char_em_width(ch)` | Per-character advance width in em; shared with `lint_pptx.py` so both estimators agree |
| `wrap_tokens(seg)` | One hard line → wrap units (Latin words whole, CJK per char); shared with `lint_pptx.py` so both estimators wrap identically |
| `add_pill(slide, l, t, w, h, text, bg_color, text_color, font_name="微软雅黑", size_pt=None, latin_font=None, palette=None)` | Rounded label; `size_pt` defaults to 12 pt presenting / 9.5 pt reading |
| `add_seal(slide, l, t, size, line1, line2, fill_color, text_color, font_name="华文中宋", palette=None, min_font_pt=None, mode=None)` | 2-line square seal; `min_font_pt` defaults to 12 pt presenting / 9.5 pt reading |

**Rich paragraph spec** (`paragraphs_spec`):
```python
[{"runs": [run_tuple, ...], "align": PP_ALIGN.LEFT, "line_spacing": 1.30,
  "space_after": 6, "space_before": 0}]
# run_tuple = (text, font_name, size_pt, color[, bold, italic, latin_font, char_space])
```

---

## 6. Images & charts

| Function | Purpose |
| :-- | :-- |
| `add_picture_fit(slide, img_path, box_l, box_t, box_w, box_h, align_x="center", align_y="center", alt_text="Illustration")` | Contain (no crop) inside a box |
| `add_picture_cover(slide, img_path, l, t, w, h, alt_text="Background visual", to_back=True)` | Cover-crop via native crop attrs (0% distortion) |
| `add_scrim(slide, color, opacity=0.72, direction="left", l=0.0, t=0.0, w=None, h=None, alt_text="", above_back=True, after_shape=None, bg_img=None, text_rect=None, text_color=None)` | Directional (`left\|right\|top\|bottom\|full`) decorative RGBA scrim (`name="scrim"`). Pass `opacity="auto"` with `bg_img`, `text_rect`, `text_color` to solve WCAG 4.5:1 opacity; `after_shape` anchors Z-order explicitly |
| `required_scrim_opacity(bg_img, text_rect, text_color, scrim_color, min_contrast=4.5, slide_size_in=None)` | Compute minimum scrim alpha over `bg_img` so `text_color` inside `text_rect` reaches `min_contrast` |
| `detect_frame_inner_rect(img_path, alpha_thresh=32, pad_frac=0.03)` | Scan the central transparent hole of an RGBA styled frame and return normalized `(l, t, r, b)` fractions (or `None`) |
| `add_styled_frame(slide, img_path, box_l, box_t, box_w, box_h, inset_ratio=(0.08,0.08,0.08,0.08), inset=None, max_aspect_diff=0.12, auto_inner=True, align_x="center", align_y="center", alt_text="", backdrop_color=None)` | Place a proportional RGBA styled frame (auto-detecting hollow center when `auto_inner=True`, optionally adding native `backdrop_color` behind border) and return `(inner_l, inner_t, inner_w, inner_h)` |
| `add_svg_frame(slide, svg_path, box_l, box_t, box_w, box_h, stretch=True, dpi=240, inset=None, inset_ratio=(0.08,0.08,0.08,0.08), auto_inner=True, backdrop_color=None, alt_text="")` | Render a built-in `.svg` text frame stretched cleanly to `(box_w, box_h)` (zero distortion) and return `(inner_l, inner_t, inner_w, inner_h)` for native text |
| `add_native_chart(slide, chart_type, categories, series_list, l, t, w, h, palette, series_colors=None, show_legend=True, mode=None, dark=False)` | Editable PowerPoint chart (`mode` inherits from the slide) |
| `add_table(slide, headers, rows, l, t, w, h=None, palette=None, col_widths=None, mode=None, header_pt=None, cell_pt=None, zebra=True, first_col_bold=True, dark=False)` | Editable native table styled to the palette (No-Style-No-Grid + explicit cell fills), with per-cell CJK+LATIN fonts. Header defaults 17.5 pt presenting / 11.5 pt reading, body 16 / 10.8; `col_widths` must sum to `w`; `dark=True` uses the palette's dark surfaces on a dark page |

`chart_type`: `"line" | "column" | "bar"`. `series_list`: `[(name, [values]), ...]`.
Native charts stay fully editable in PowerPoint/WPS; prefer them over PNG charts.

---

## 7. Colour maths

| Function | Purpose |
| :-- | :-- |
| `contrast_ratio(fg, bg)` | WCAG contrast ratio for two RGB tuples |
| `relative_luminance(col)` | WCAG relative luminance |
| `rgb_to_hex(col)` | `(r,g,b)` → `"#RRGGBB"` |
| `verify_all_palettes()` | Returns a **list of failures** (empty list = every palette pair ≥ 4.5:1). It does not raise |

---

## 8. CLIs

- Pre-flight: `python "<SKILL_DIR>/scripts/check_env.py"`
- Slice built-in 3×3 icon sheets: `python "<SKILL_DIR>/scripts/slice_asset_sheet.py" <preset_or_path> --index <1..9> --out icon.png` (or `--all --out-dir <dir>`)
- Vectorize 2×3 text-frame sheets: `python "<SKILL_DIR>/scripts/vectorize_text_frames.py" <input_dir> --out-dir <text_frames_dir>`
- Asset QA / autocrop: `python "<SKILL_DIR>/scripts/validate_assets.py" <files...> --expect-rgba [--autocrop] [--kind auto|icon|styled_frame|backdrop] [--in-place] [--expect-opaque --aspect 16:9 --aspect-tol 0.035] [--json]`
- Artwork blend/downscale: `python "<SKILL_DIR>/scripts/blend_artwork.py" <src> <dst.png> [--bg "#F7F3EB"] [--feather l,t,r,b] [--crop l,t,r,b] [--max-side 2000] [--no-color-match] [--force-color-match]`
- Static lint: `python "<SKILL_DIR>/scripts/lint_pptx.py" <deck.pptx> --strict [--strict-boxes] --mode reading|presenting [--check-alt-text]`
  *(`lint_presentation(path, ..., return_messages=True)` returns the error/warning lists instead of counts.)*
- Export: `python "<SKILL_DIR>/scripts/export_slides.py" <deck.pptx> <out_dir> [--width 1600] [--contact-sheet 3x2] [--renderer auto|powerpoint|wps|libreoffice]`
