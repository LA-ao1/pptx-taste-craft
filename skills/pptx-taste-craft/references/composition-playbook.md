# Composition Playbook

How to design a page from scratch. This file gives **principles and constraints**,
never fixed skeletons — the coordinates are yours to derive.

---

## 1. Canvas & grid

- Canvas is `13.333 × 7.5 in` (16:9). Safe text zone: `0.65–12.68 in` horizontally.
  Vertically, body content starts below the title rule (`≥ 1.24 in`; `add_chrome`
  returns the exact Y to use) and ends above the footer rule at `6.96 in`. Bleed art
  may go to the edges.
- Choose **one** grid for the whole deck and keep it. Two work well:
  - **12-column**: content frame `0.65 → 12.68 in` (12.03 wide), gutter `0.16 in`,
    so each column is `0.856 in`. Use `sk.Grid()` — it derives the numbers for you
    (`g.span(3, 4)` → `(x, width)`) and cannot drift past the frame.
  - **Split**: a single division at some fraction (e.g. 5.2 / 6.6) used on every
    image-or-diagram page. Use when pages are mostly "one big thing + text".
- Distinguish two horizontal bounds: the **safe margin** (`0.55 in`, a hard floor no
  text may cross) and the **content frame** (`0.65–12.68 in`, the recommended
  composition area). Compose inside the frame; the margin is only a fallback.
- Set **one spacing unit** (e.g. `0.24 in`). Every gap, indent and margin is a
  multiple of it. This is what makes pages built separately still feel related.
- Alignment does more work than decoration. Put things on the grid and keep them
  there; irregular placement is a deliberate choice, not an accident.

## 2. Scale contrast

A page reads as designed when **one element is clearly bigger than everything
else**. Decide that element first, then make everything else visibly smaller.

- Primary : secondary ratio should be at least **2:1** in area or type size.
- A page where five elements are all medium-sized has no hierarchy and looks flat.
- Big type (display) and big emptiness are the cheapest ways to create scale.

## 3. Negative space

- Empty space is a material, not leftover.
- Reading pages: **≥ 30%** whitespace. Projection pages: **≥ 45%**.
- When a page feels crowded, the answer is almost always *delete*, not *shrink*.
- Asymmetric whitespace (heavy on one side) reads as intentional; cramped
  symmetrical gaps read as an accident.

## 4. Text hierarchy

Three voices per page, no more:

| Voice | Presenting | Reading | Job |
| :-- | :-- | :-- | :-- |
| Display | 28–48 pt | 22–32 pt | The one line the room reads |
| Body | 16–20 pt | 10.5–13.5 pt | The reasoning, ≤ 3 short blocks |
| Caption | 12–14 pt | 9–10.5 pt | Source, unit, attribution |

- Left-align multi-line body. Centre only single-line labels, seals, and short
  display phrases.
- Check fit **before** choosing a box size:
  `sk.estimate_text_lines(text, pt, width_in)` gives a line count and
  `sk.estimate_text_height_in(text, pt, width_in, line_spacing)` gives inches to
  reserve. If it wraps badly, rewrite the sentence shorter — don't shrink type.
- Never let a line end with one or two orphaned characters. Rewrite.

## 5. Motif & rhythm

- Pick **one motif** (a hairline, a seal, a corner bracket, a coloured tick) and
  reuse it by page-role. Recurrence is what makes separately-designed pages belong
  together.
- Plan the **rhythm**: alternate dense and breathing pages, full-bleed and structured compositions, while keeping **one unified background surface and texture** across the entire deck.
  Three dense pages in a row exhaust the audience; three airy pages bore them.
- Vary the page *shape*: full-width, split, off-centre, full-bleed. If two
  consecutive pages have the same silhouette, change one.

## 6. The three questions before every page

1. **What must the reader do or know after this page?** (the page's job, one line)
2. **What is the one dominant element?** (chart, number, image, or sentence)
3. **What can I delete?** (labels, borders, numbers, the eyebrow, half the words)

If you can't answer #1 in one sentence, the page isn't ready to be drawn.

## 7. Page intents (not templates)

Match the *intent*, then design fresh. These describe what the page must
accomplish and the moves available — not where to put anything.

- **Open** — establish subject and tone. Usually one dominant image or one large
  line; the title does most of the work. Resist filling the page.
- **Transition** — reset attention between sections. Usually ≥ 65% empty. One
  number or word, one short line. This is the page most often over-filled.
- **Argue** — one claim, then support. The claim is display type; support is 2–3
  short blocks. Vary between stacked, split and open-timeline *arrangements* so
  consecutive argument pages don't share a silhouette.
- **Show data** — let the chart be the dominant element. Two or three annotations,
  not a paragraph. If the chart is native PowerPoint, keep it editable.
- **Compare** — a table or two parallel columns. Use explicit boundaries only when
  the comparison genuinely needs them.
- **Catalogue** — many similar items. Establish one repeated cell geometry, then
  let image/typography carry the difference. Watch box count.
- **Close** — mirror the opening on the same unified deck background. One line, generous space, calm.

## 8. Common failure modes

- **Template smell**: same chrome, same card grid, same eyebrow on every page.
- **Wall of rectangles**: more than ~6 bordered boxes on one page.
- **Even distribution**: everything the same size, nothing dominant.
- **Shrunk-to-fit**: text below the mode floor because the copy was too long.
- **Decorative numbering**: `01/02/03` on items that aren't sequential.
- **Orphan characters** and punctuation stranded at a line start.
- **Copy-pasted geometry**: a page whose coordinates are another page's, lightly
  relabelled.
