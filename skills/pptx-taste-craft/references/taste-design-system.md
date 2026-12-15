# PPTX Design System Reference (v4.5)

Single source of truth for numeric tokens, palettes and QA. Mirrored in
`slide_kit.TOKENS` / `slide_kit.PALETTES` and enforced by `scripts/lint_pptx.py`.
There is **no layout catalog** — see `composition-playbook.md` for how pages are
designed.

---

## 1. Numeric tokens (`slide_kit.TOKENS`)

| Parameter | Reading mode | Presenting mode | Notes |
| :-- | :--: | :--: | :-- |
| **Canvas** | `13.333 × 7.5 in` | `13.333 × 7.5 in` | 16:9 |
| **Text safe margin (L/R)** | `>= 0.55 in` | `>= 0.55 in` | Art & accent bars may bleed to `0.0 in` |
| **Body font size** | `10.5–13.5 pt` (floor `10.0`) | `16.0–20.0 pt` (floor `16.0`) | Left-aligned paragraphs |
| **Labels / captions / footer** | `9.0–10.5 pt` (floor `9.0`) | `12.0–14.0 pt` (floor `12.0`) | Never below the mode floor |
| **Line spacing** | `1.22–1.48×` | `1.28–1.50×` | Display headers `1.05–1.18×` |
| **Whitespace target** | `>= 30%` | `>= 45%` | One thesis per page |
| **Copy budget (body + headings)** | `<= 260` CJK chars / `<= 110` words | `<= 120–160` CJK chars / `<= 55` words | Put full narrative in `sk.add_notes(...)`; `lint_pptx.py` warns above `180` chars in `presenting` mode |
| **Visual pacing (`balanced`/`rich`)** | `<= 2` consecutive text-only slides | `<= 2` consecutive text-only slides | Interleave RGBA art, styled frames, diagrams, charts, or tables |
| **WCAG contrast (text)** | `>= 4.5:1` | `>= 4.5:1` | Enforced across all 6 palettes |

**Alignment:** left-align multi-line body and table cells. Centre only single-line
labels/pills, seals, and short 1–2 line display phrases.

---

## 2. Six WCAG-verified palettes (`>= 4.5:1` on every text pair)

| Palette | Canvas / Tint | Dark | Primary | Accent (bar / text) | Ink dark / body / muted | CJK + Latin font pair |
| :-- | :--: | :--: | :--: | :--: | :--: | :-- |
| `chinese_editorial` | `#F7F3EB` / `#F0E9DC` | `#16222A` | `#2A6351` | `#B83B2A` / `#9A2D1F` | `#232321` / `#3F3E39` / `#59564E` | 华文中宋 + 微软雅黑 / Georgia + Segoe UI |
| `swiss_minimal` | `#F4F3EF` / `#EAE8E1` | `#14171A` | `#1F3A5F` | `#C94134` / `#A62B20` | `#181A1C` / `#3D4247` / `#555A60` | 微软雅黑 / Segoe UI + Georgia |
| `executive_slate` | `#F3F5F7` / `#E8EDF2` | `#182433` | `#22486B` | `#C28326` / `#84550E` | `#1A222B` / `#3D4752` / `#515C68` | 微软雅黑 / Segoe UI + Georgia |
| `academic_editorial` | `#F7F6F2` / `#EDEBE3` | `#1B2631` | `#285268` | `#B05635` / `#913F21` | `#1E2124` / `#40454B` / `#575C63` | 华文中宋 + 微软雅黑 / Cambria + Segoe UI |
| `modern_charcoal` | `#F5F6F8` / `#EBEEF2` | `#11161D` | `#0C5E69` | `#CE6039` / `#9D3F1E` | `#161B22` / `#3D454F` / `#525B66` | 微软雅黑 / Segoe UI |
| `forest_stone` | `#F4F5F0` / `#EAECE4` | `#1B2A23` | `#285742` | `#B3752F` / `#835215` | `#1F2421` / `#404843` / `#555D58` | 华文中宋 + 微软雅黑 / Georgia + Segoe UI |

**Colour discipline:** `primary` + `accent` on standard pages. Use
`slide_kit.SEMANTIC_PAIRS` (4 verified hues) only to distinguish 3–4 genuinely
parallel categories. `accent` is for decorative bars/hairlines; `accent_text` is for
accent-coloured *text*, pills and seals (it is the darker, WCAG-safe variant).

---

## 3. Fill treatments (optional styling hint)

`new_presentation(mode=..., container_style=...)` is inherited by every slide that
`add_slide` creates, and read by `add_chrome` / `add_native_chart` when their own
`mode` / `container_style` argument is omitted. It is a hint, not a page model:

| Value | Meaning |
| :-- | :-- |
| `rule` *(default)* | Hairlines and thin accent bars; no card outlines |
| `open` | Pure whitespace; no dividing hairlines |
| `tint` | Borderless soft colour washes |
| `boxed` | Rounded bordered cards — use sparingly |

Since pages are composed by hand, apply whichever treatment a page's job calls for.

---

## 4. Font portability

OS built-in (`微软雅黑`, `宋体`, `楷体`, `Georgia`, `Segoe UI`) travels safely. Office-bundled
(`华文中宋`) or local fonts (`Noto Serif SC`, `方正兰亭黑`) require the user to embed
fonts ("将字体嵌入文件") or receive a companion PDF. For serif/editorial presets (`oriental_ink`, `academic_clean`, `warm_paper_flat`), if `华文中宋` is unavailable on the host, fall back to OS built-in `宋体` so display headings keep their serif character.

---

## 5. QA checklist

**Gate A — `lint_pptx.py --strict --strict-boxes --mode <reading|presenting>`**
- [ ] `0 error(s)` — no overflow, no text/table/chart/picture overlap, no distorted crop, nothing off-canvas.
- [ ] Box count reviewed (a page that is a wall of rectangles gets redesigned).
- [ ] Mode body/caption floors and speaker notes present.

**Gate B — `export_slides.py --width 1600 --contact-sheet 3x2`**
- [ ] Contact sheets audited first (≤ 4 images per turn); cover, closing and flagged pages at full res.
- [ ] No two consecutive pages share a structural signature.
- [ ] Each page answers its one-line job; ornament is restrained; no orphan characters.
