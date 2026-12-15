# -*- coding: utf-8 -*-
"""
Static pre-flight quality gate for .pptx files (v4.0, zero visual tokens).
Aligns thresholds directly with slide_kit.TOKENS.

Accuracy note (estimation margin):
  Text wrapping & orphan detection use average visual em-widths (CJK/Kana=1.0em,
  upper=0.68em, lower=0.54em) without running a real font shaper (no kerning,
  bold expansion, or kinsoku punctuation compression). Expect ~±15% variance on
  long unbroken English tokens or dense mixed CJK/ASCII text. For this reason,
  severe overflow (>1.18x) is an [ERROR], while orphan-wrap hints stay [WARN] to
  guide human/contact-sheet visual review rather than causing false-positive churn.

Usage:
  python lint_pptx.py <deck.pptx> [--strict] [--strict-boxes] [--mode reading|presenting] [--check-alt-text]
"""
import argparse
import io
import os
import sys
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

try:
    from slide_kit import (TOKENS, char_em_width as _sk_char_em_width,  # noqa: E402
                           wrap_tokens as _sk_wrap_tokens)
except Exception:
    _sk_char_em_width = None
    _sk_wrap_tokens = None
    TOKENS = {
        "text_safe_margin_x_in": 0.55,
        "box_budget": {
            "max_boxes_per_slide": 6,
            "heavy_slide_min_boxes": 3,
            "max_heavy_slide_ratio": 0.50,
            "max_consecutive_heavy_slides": 2,
        },
        "modes": {
            "reading": {"body_min_pt": 10.0, "caption_min_pt": 9.0},
            "presenting": {"body_min_pt": 16.0, "caption_min_pt": 12.0},
        },
    }

EMU_PER_INCH = 914400.0
PT_PER_INCH = 72.0


def _is_cjk_or_kana(ch):
    code = ord(ch)
    return (
        0x4E00 <= code <= 0x9FFF
        or 0x3400 <= code <= 0x4DBF
        or 0x3000 <= code <= 0x30FF  # CJK punctuation + Hiragana + Katakana
        or 0xFF00 <= code <= 0xFFEF
        or 0x2000 <= code <= 0x206F
    )


def _is_cjk_ideograph_or_kana(ch):
    code = ord(ch)
    return (0x4E00 <= code <= 0x9FFF) or (0x3040 <= code <= 0x30FF)


def _char_em_width(ch):
    # Share slide_kit's width table so the authored estimate and the lint estimate agree.
    if _sk_char_em_width is not None:
        return _sk_char_em_width(ch)
    if _is_cjk_or_kana(ch):
        return 0.54 if 0x2000 <= ord(ch) <= 0x206F else 1.0
    if ch in " \t":
        return 0.30
    if ch in "ilI1.,;:'|![]()":
        return 0.36
    if ch.isupper() or ch in "MW@#%&":
        return 0.68
    return 0.54


def _wrap_tokens(seg):
    # Same wrap units as slide_kit.estimate_text_lines: Latin words stay whole.
    if _sk_wrap_tokens is not None:
        return _sk_wrap_tokens(seg)
    tokens, buf = [], ""
    for ch in seg:
        if ord(ch) < 128 and ch not in " \t-–—/":
            buf += ch
        else:
            if buf:
                tokens.append(buf)
                buf = ""
            tokens.append(ch)
    if buf:
        tokens.append(buf)
    return tokens


def _has_cjk(text):
    return any(_is_cjk_ideograph_or_kana(c) for c in text)


def _estimate_paragraph_metrics(para, avail_w_pt, default_pt=12.0):
    raw_text = para.text or ""
    if not raw_text.strip():
        return 0, 0, default_pt, 0.0, 0.0

    sizes = []
    for run in para.runs:
        if run.text and run.font.size:
            sizes.append(run.font.size.pt)
    if not sizes and para.font.size:
        sizes.append(para.font.size.pt)
    font_pt = max(sizes) if sizes else default_pt

    extra_spc_pt = 0.0
    for run in para.runs:
        rPr = run._r.find(qn("a:rPr"))
        if rPr is not None and rPr.get("spc"):
            try:
                extra_spc_pt = max(extra_spc_pt, int(rPr.get("spc")) / 100.0)
            except ValueError:
                pass

    total_lines = 0
    last_line_cjk = 0
    max_line_w = 0.0
    for hard_line in raw_text.split("\n"):
        if not hard_line:
            total_lines += 1
            last_line_cjk = 0
            continue
        cur_w = 0.0
        cur_cjk = 0
        lines_in_hard = 1
        for tok in _wrap_tokens(hard_line):
            tw = sum(_char_em_width(c) * font_pt + extra_spc_pt for c in tok)
            tok_cjk = sum(1 for c in tok if _is_cjk_ideograph_or_kana(c))
            if cur_w + tw > avail_w_pt and cur_w > 0:
                max_line_w = max(max_line_w, cur_w)
                if tok in (" ", "\t"):
                    continue          # trailing space is absorbed by the wrap
                lines_in_hard += 1
                cur_w = 0.0
                cur_cjk = 0
                while tw > avail_w_pt:
                    lines_in_hard += 1
                    tw -= avail_w_pt
                    max_line_w = max(max_line_w, avail_w_pt)
                cur_w = tw
                cur_cjk = tok_cjk
            else:
                cur_w += tw
                cur_cjk += tok_cjk
        max_line_w = max(max_line_w, cur_w)
        total_lines += lines_in_hard
        last_line_cjk = cur_cjk if lines_in_hard > 1 else 0

    return total_lines, last_line_cjk, font_pt, min(max_line_w, avail_w_pt), extra_spc_pt


def _rect_overlap_ratio(a, b):
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[2], b[2])
    iy1 = min(a[3], b[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0
    inter = (ix1 - ix0) * (iy1 - iy0)
    area_a = max((a[2] - a[0]) * (a[3] - a[1]), 1e-6)
    area_b = max((b[2] - b[0]) * (b[3] - b[1]), 1e-6)
    return inter / min(area_a, area_b)


def _iter_shapes_with_z(shapes, tx_in=0.0, ty_in=0.0, sx=1.0, sy=1.0, z_counter=None):
    """Yield (z_index, shape, abs_l_in, abs_t_in, w_in, h_in) recursing into Group shapes via <a:xfrm>."""
    if z_counter is None:
        z_counter = [0]
    for sh in shapes:
        raw_l = (sh.left or 0) / EMU_PER_INCH
        raw_t = (sh.top or 0) / EMU_PER_INCH
        raw_w = (sh.width or 0) / EMU_PER_INCH
        raw_h = (sh.height or 0) / EMU_PER_INCH
        l = tx_in + raw_l * sx
        t = ty_in + raw_t * sy
        w = raw_w * sx
        h = raw_h * sy
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            ch_l, ch_t, ch_w, ch_h = raw_l, raw_t, raw_w, raw_h
            try:
                grpSpPr = sh._element.find(qn("p:grpSpPr"))
                xfrm = grpSpPr.find(qn("a:xfrm")) if grpSpPr is not None else None
                if xfrm is not None:
                    chOff = xfrm.find(qn("a:chOff"))
                    chExt = xfrm.find(qn("a:chExt"))
                    if chOff is not None:
                        ch_l = int(chOff.get("x", "0")) / EMU_PER_INCH
                        ch_t = int(chOff.get("y", "0")) / EMU_PER_INCH
                    if chExt is not None:
                        cw_val = int(chExt.get("cx", "0")) / EMU_PER_INCH
                        ch_val = int(chExt.get("cy", "0")) / EMU_PER_INCH
                        if cw_val > 1e-6:
                            ch_w = cw_val
                        if ch_val > 1e-6:
                            ch_h = ch_val
            except Exception:
                pass
            sub_sx = sx * (raw_w / ch_w) if ch_w > 1e-6 and raw_w > 1e-6 else sx
            sub_sy = sy * (raw_h / ch_h) if ch_h > 1e-6 and raw_h > 1e-6 else sy
            sub_tx = l - ch_l * sub_sx
            sub_ty = t - ch_t * sub_sy
            yield from _iter_shapes_with_z(
                sh.shapes, tx_in=sub_tx, ty_in=sub_ty, sx=sub_sx, sy=sub_sy, z_counter=z_counter
            )
        else:
            z = z_counter[0]
            z_counter[0] += 1
            yield (z, sh, l, t, w, h)


def _get_alt_text(shape):
    cNvPr = shape._element.find(".//" + qn("p:cNvPr"))
    if cNvPr is None:
        return ""
    return (cNvPr.get("descr") or cNvPr.get("title") or "").strip()


def _is_container_box(shape, l, t, w, h, sw, sh):
    """Return True for area-bearing rectangular/rounded card boxes (excluding hairlines, pills, seals, and full-bleed bands)."""
    if shape.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
        return False
    try:
        if shape.auto_shape_type not in (MSO_SHAPE.RECTANGLE, MSO_SHAPE.ROUNDED_RECTANGLE):
            return False
    except Exception:
        return False
    if min(w, h) <= 0.10:
        return False
    if w >= sw - 0.5 and h >= sh - 0.5:
        return False
    if h >= sh - 0.2 and (l <= 0.05 or l + w >= sw - 0.05):
        return False
    if w <= 2.70 and h <= 0.46:
        return False
    if w <= 4.50 and h <= 0.38:
        return False
    if w <= 0.85 and h <= 0.85:
        return False
    try:
        fill_solid = shape.fill.type == 1
    except Exception:
        fill_solid = False
    try:
        line_solid = shape.line.fill.type == 1
    except Exception:
        line_solid = False
    # A filled block reads as a card whether or not it has a border, so both count.
    return fill_solid or line_solid


def _lint_text_frame(tf, tag, snippet, w_in, h_in, min_pt_floor, errors, warnings):
    missing_ea = False
    min_pt = 999.0
    for para in tf.paragraphs:
        for run in para.runs:
            if not run.text:
                continue
            if run.font.size:
                min_pt = min(min_pt, run.font.size.pt)
            if _has_cjk(run.text):
                rPr = run._r.find(qn("a:rPr"))
                if rPr is None or rPr.find(qn("a:ea")) is None:
                    missing_ea = True
        if para.font.size:  # paragraph-level size also counts toward the floor
            min_pt = min(min_pt, para.font.size.pt)
    if missing_ea:
        warnings.append(f"[{tag}] CJK text missing explicit <a:ea> font tag: '{snippet}'.")
    if min_pt < min_pt_floor:
        warnings.append(f"[{tag}] Text smaller than mode floor ({min_pt:.1f}pt < {min_pt_floor:.1f}pt): '{snippet}'.")

    ml = (tf.margin_left / EMU_PER_INCH) if tf.margin_left is not None else 0.10
    mr = (tf.margin_right / EMU_PER_INCH) if tf.margin_right is not None else 0.10
    mt = (tf.margin_top / EMU_PER_INCH) if tf.margin_top is not None else 0.05
    mb = (tf.margin_bottom / EMU_PER_INCH) if tf.margin_bottom is not None else 0.05
    inner_w_in = max(w_in - ml - mr, 0.05)
    avail_w_pt = max(inner_w_in * PT_PER_INCH, 12.0)
    avail_h_pt = max((h_in - mt - mb) * PT_PER_INCH, 8.0)

    est_h_pt = 0.0
    rel_el = None
    rel_er = None
    prose_pts = []
    for p_idx, para in enumerate(tf.paragraphs):
        n_lines, trailing_cjk, fpt, used_w_pt, extra_spc_pt = _estimate_paragraph_metrics(para, avail_w_pt)
        if n_lines == 0:
            continue
        p_txt = (para.text or "").strip()
        # Body-prose statistics: multi-line paragraphs only (a single-line block is a
        # label/caption, not body copy), excluding wide-tracked display eyebrows.
        if len(p_txt) >= 14 and n_lines >= 2 and fpt <= 22.0 and extra_spc_pt < 1.0:
            prose_pts.append(fpt)
        p_eff_w_in = min(max(used_w_pt / PT_PER_INCH, 0.05), inner_w_in)
        p_align = para.alignment or PP_ALIGN.LEFT
        if p_align == PP_ALIGN.RIGHT:
            p_l = w_in - mr - p_eff_w_in
        elif p_align == PP_ALIGN.CENTER:
            p_l = ml + max(inner_w_in - p_eff_w_in, 0.0) / 2.0
        else:
            p_l = ml
        p_r = p_l + p_eff_w_in
        rel_el = p_l if rel_el is None else min(rel_el, p_l)
        rel_er = p_r if rel_er is None else max(rel_er, p_r)

        ls = para.line_spacing
        if isinstance(ls, float):
            line_mult = ls
        elif ls is not None:
            line_mult = max(ls.pt / max(fpt, 1.0), 1.0)
        else:
            line_mult = 1.20
        est_h_pt += n_lines * fpt * line_mult
        if para.space_after is not None and p_idx < len(tf.paragraphs) - 1:
            est_h_pt += para.space_after.pt
        if para.space_before is not None and p_idx > 0:
            est_h_pt += para.space_before.pt

        if trailing_cjk in (1, 2) and len(p_txt) >= 12:
            warnings.append(
                f"[{tag}] Possible CJK orphan wrap ({trailing_cjk} char(s) on final line): '{snippet}'."
            )

    ratio = est_h_pt / avail_h_pt
    if ratio > 1.18:
        errors.append(
            f"[{tag}] Likely text overflow (est {est_h_pt:.0f}pt > box {avail_h_pt:.0f}pt, {ratio:.2f}x): '{snippet}'."
        )
    elif ratio > 1.04:
        warnings.append(
            f"[{tag}] Tight vertical text fit (est {est_h_pt:.0f}pt vs box {avail_h_pt:.0f}pt): '{snippet}'."
        )
    if rel_el is None:
        rel_el, rel_er = ml, ml + 0.05
    return rel_el, rel_er, est_h_pt, ml, mr, mt, mb, prose_pts


def _lint_chart(shape, tag, z, l, t, r, b, sw, sh, min_pt_floor, errors, warnings):
    if l < -0.05 or t < -0.05 or r > sw + 0.05 or b > sh + 0.05:
        errors.append(f"[{tag}] Chart #{z} extends outside slide bounds ({l:.2f},{t:.2f}..{r:.2f},{b:.2f}).")
    try:
        ch = shape.chart
        font_pts = []
        if ch.has_legend and ch.legend and ch.legend.font and ch.legend.font.size:
            font_pts.append(("legend", ch.legend.font.size.pt))
        for ax_name, ax_attr in (("category_axis", "category_axis"), ("value_axis", "value_axis")):
            try:
                ax = getattr(ch, ax_attr)
                if ax and ax.tick_labels and ax.tick_labels.font and ax.tick_labels.font.size:
                    font_pts.append((ax_name, ax.tick_labels.font.size.pt))
            except Exception:
                pass
        for part_name, pt_val in font_pts:
            if pt_val < min_pt_floor:
                warnings.append(f"[{tag}] Chart #{z} {part_name} font smaller than mode floor ({pt_val:.1f}pt < {min_pt_floor:.1f}pt).")
    except Exception:
        pass


def _detect_slide_surface_polarity(slide, sw, sh):
    """Classify a slide's effective background surface as 'dark' or 'light'."""
    def _luma(r, g, b):
        return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0

    # 1. Bottom-most full-bleed picture or solid backdrop rect (>=85% slide area)
    for _, shape, l, t, w, h in _iter_shapes_with_z(slide.shapes):
        if w < sw * 0.85 or h < sh * 0.85:
            continue
        if (shape.name or "").strip().lower() == "scrim":
            continue
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                with Image.open(io.BytesIO(shape.image.blob)) as im:
                    rgb = im.convert("RGB").resize((32, 18))
                    raw = rgb.tobytes()
                    n_px = max(len(raw) // 3, 1)
                    avg_l = sum(
                        _luma(raw[i], raw[i + 1], raw[i + 2])
                        for i in range(0, len(raw), 3)
                    ) / n_px
                    return "dark" if avg_l < 0.40 else "light"
            except Exception:
                pass
        else:
            try:
                if shape.fill.type == 1 and shape.fill.fore_color and shape.fill.fore_color.rgb:
                    c = shape.fill.fore_color.rgb
                    return "dark" if _luma(c[0], c[1], c[2]) < 0.40 else "light"
            except Exception:
                pass

    # 2. Native slide background solid fill
    try:
        bg_fill = slide.background.fill
        if bg_fill.type == 1 and bg_fill.fore_color and bg_fill.fore_color.rgb:
            c = bg_fill.fore_color.rgb
            return "dark" if _luma(c[0], c[1], c[2]) < 0.40 else "light"
    except Exception:
        pass
    return "light"


def lint_presentation(pptx_path, mode="reading", check_alt_text=False, strict_boxes=False,
                      return_messages=False):
    prs = Presentation(pptx_path)
    sw = prs.slide_width / EMU_PER_INCH
    sh = prs.slide_height / EMU_PER_INCH
    mode_cfg = TOKENS["modes"].get(mode, TOKENS["modes"]["reading"])
    min_pt_floor = mode_cfg["caption_min_pt"] - 0.1
    body_min_floor = mode_cfg["body_min_pt"] - 0.1
    safe_margin_x = TOKENS["text_safe_margin_x_in"]
    bb = TOKENS.get("box_budget", {
        "max_boxes_per_slide": 6,
        "heavy_slide_min_boxes": 3,
        "max_heavy_slide_ratio": 0.50,
        "max_consecutive_heavy_slides": 2,
    })

    errors = []
    warnings = []
    slide_box_counts = []
    slide_text_only_flags = []
    slide_surface_polarities = []
    box_target = errors if strict_boxes else warnings

    for s_idx, slide in enumerate(prs.slides, 1):
        tag = f"Slide {s_idx:02d}"
        slide_surface_polarities.append(_detect_slide_surface_polarity(slide, sw, sh))
        text_boxes = []     # (z, el, et, er, eb, snippet)
        text_box_meta = []  # (z, l, t, r, b, et, eb, est_h_pt, avail_h_pt, snippet)
        pictures = []       # (z, l, t, r, b, alt_or_idx)
        opaque_shapes = []  # (z, l, t, r, b) solid-filled shapes/tables that can occlude earlier text
        card_containers = []  # (z, l, t, r, b) solid-filled card boxes (>=1.5x1.5 in) checked for internal cavities
        data_frames = []    # (z, l, t, r, b, kind_label) tables & charts checked for mutual/textbox overlap
        slide_prose_pts = []
        slide_boxes = 0
        slide_visible_chars = 0
        has_visual_anchor = False

        has_notes = False
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
                has_notes = True
        except Exception:
            pass
        if not has_notes:
            warnings.append(f"[{tag}] Missing speaker notes.")

        for z, shape, l, t, w, h in _iter_shapes_with_z(slide.shapes):
            r = l + w
            b = t + h

            # 1. Pictures: crop-aware distortion + off-canvas + alt-text + Z-order capture
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                if l < -0.05 or t < -0.05 or r > sw + 0.05 or b > sh + 0.05:
                    errors.append(f"[{tag}] Picture #{z} extends outside slide bounds ({l:.2f},{t:.2f}..{r:.2f},{b:.2f}).")
                try:
                    with Image.open(io.BytesIO(shape.image.blob)) as im:
                        cl = float(shape.crop_left or 0.0)
                        cr = float(shape.crop_right or 0.0)
                        ct = float(shape.crop_top or 0.0)
                        cb = float(shape.crop_bottom or 0.0)
                        vis_w = im.size[0] * max(1.0 - cl - cr, 0.01)
                        vis_h = im.size[1] * max(1.0 - ct - cb, 0.01)
                        nat_ratio = vis_w / max(vis_h, 1.0)
                    ren_ratio = w / max(h, 1e-6)
                    diff = abs(nat_ratio - ren_ratio) / max(nat_ratio, 1e-6)
                    if diff > 0.035:
                        errors.append(
                            f"[{tag}] Picture #{z} aspect distortion {diff*100:.1f}% "
                            f"(visible_natural={nat_ratio:.2f}, rendered={ren_ratio:.2f})."
                        )
                except Exception:
                    pass
                shape_name = (getattr(shape, "name", "") or "").lower()
                is_decorative_pic = shape_name in ("scrim", "styled_frame")
                is_full_bleed = (w >= sw * 0.90 and h >= sh * 0.90)
                if shape_name != "scrim" and not is_full_bleed:
                    has_visual_anchor = True
                alt = _get_alt_text(shape)
                if check_alt_text and not alt and not is_decorative_pic:
                    warnings.append(f"[{tag}] Picture #{z} missing accessibility alt text.")
                pictures.append((z, l, t, r, b, alt or (shape_name if is_decorative_pic else f"pic#{z}")))
                continue

            # 2. Native Tables (GraphicFrame)
            if shape.has_table:
                if l < -0.02 or t < -0.02 or r > sw + 0.02 or b > sh + 0.02:
                    errors.append(f"[{tag}] Table #{z} extends outside slide bounds.")
                tbl = shape.table
                for ri, row in enumerate(tbl.rows):
                    rh_in = (row.height or 0) / EMU_PER_INCH or (h / max(len(tbl.rows), 1))
                    for ci, cell in enumerate(row.cells):
                        cw_in = (tbl.columns[ci].width or 0) / EMU_PER_INCH or (w / max(len(tbl.columns), 1))
                        txt = (cell.text_frame.text or "").strip()
                        if txt:
                            _, _, _, _, _, _, _, c_pts = _lint_text_frame(
                                cell.text_frame, f"{tag} T[{ri},{ci}]", txt.replace("\n", " ")[:20],
                                cw_in, rh_in, min_pt_floor, errors, warnings
                            )
                            slide_prose_pts.extend(c_pts)
                data_frames.append((z, l, t, r, b, f"Table#{z}"))
                opaque_shapes.append((z, l, t, r, b))
                continue

            # 3. Native Charts (GraphicFrame)
            if getattr(shape, "has_chart", False):
                _lint_chart(shape, tag, z, l, t, r, b, sw, sh, min_pt_floor, errors, warnings)
                data_frames.append((z, l, t, r, b, f"Chart#{z}"))
                continue

            # 4. Record solid-filled shapes and rectangular containers regardless of whether they also contain text
            try:
                if shape.fill.type == 1:  # MSO_FILL.SOLID
                    opaque_shapes.append((z, l, t, r, b))
                    try:
                        bordered = shape.line.fill.type == 1
                    except Exception:
                        bordered = False
                    if bordered and w >= 1.5 and h >= 1.5 and (w < sw - 0.5 or h < sh - 0.5):
                        card_containers.append((z, l, t, r, b))
            except Exception:
                pass
            if _is_container_box(shape, l, t, w, h, sw, sh):
                slide_boxes += 1

            # 4b. Unfilled title placeholder (left behind when set_page_title is skipped)
            if getattr(shape, "is_placeholder", False):
                try:
                    ph_type = shape.placeholder_format.type
                except Exception:
                    ph_type = None
                if ph_type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE) and \
                        not (shape.text_frame.text or "").strip():
                    warnings.append(
                        f"[{tag}] Unfilled title placeholder ('click to add title' in edit mode); "
                        f"call set_page_title() or add_slide(..., use_title_layout=False)."
                    )

            # 5. Textboxes & text-bearing shapes
            if not shape.has_text_frame or not (shape.text_frame.text or "").strip():
                continue
            tf = shape.text_frame
            full_text = (tf.text or "").strip()

            snippet = full_text.replace("\n", " ")[:24]
            if l < -0.02 or t < -0.02 or r > sw + 0.02 or b > sh + 0.02:
                errors.append(f"[{tag}] Textbox out of slide bounds: '{snippet}' ({l:.2f},{t:.2f}..{r:.2f},{b:.2f}).")
            elif l < safe_margin_x - 0.05 or r > sw - (safe_margin_x - 0.05):
                warnings.append(f"[{tag}] Textbox intrudes into outer text safe margin (<{safe_margin_x:.2f}in): '{snippet}'.")

            rel_el, rel_er, est_h_pt, ml, mr, mt, mb, p_pts = _lint_text_frame(
                tf, tag, snippet, w, h, min_pt_floor, errors, warnings
            )
            # Count prose anywhere above the footer band (chrome-free pages may start text high)
            if t < 6.85:
                slide_prose_pts.extend(p_pts)
                slide_visible_chars += sum(1 for ch in full_text if not ch.isspace())

            eff_h = min(max(est_h_pt / PT_PER_INCH, 0.05), max(h - mt - mb, 0.05))
            el = l + rel_el
            er = l + rel_er
            valign = tf.vertical_anchor
            if valign == MSO_ANCHOR.BOTTOM:
                et = b - mb - eff_h
            elif valign == MSO_ANCHOR.MIDDLE:
                et = t + mt + max(h - mt - mb - eff_h, 0.0) / 2.0
            else:
                et = t + mt
            text_boxes.append((z, el, et, er, et + eff_h, snippet))
            avail_h_pt = max((h - mt - mb) * PT_PER_INCH, 8.0)
            text_box_meta.append((z, l, t, r, b, et, et + eff_h, est_h_pt, avail_h_pt, snippet))

        if slide_prose_pts:
            sorted_pts = sorted(slide_prose_pts)
            med_pt = sorted_pts[len(sorted_pts) // 2]
            below_cnt = sum(1 for pt in slide_prose_pts if pt < body_min_floor)
            if below_cnt > len(slide_prose_pts) / 2.0:
                warnings.append(
                    f"[{tag}] Majority of body text ({below_cnt}/{len(slide_prose_pts)} blocks, "
                    f"median {med_pt:.1f}pt) is smaller than {mode} mode body floor ({mode_cfg['body_min_pt']:.1f}pt)."
                )

        # 5b. Non-blocking card-internal cavity check (flags large bordered cards with >0.9in blank bottom & <35% body fill)
        for cz, cl, ct_y, cr, cb in card_containers:
            inside = [
                m for m in text_box_meta
                if m[0] > cz and m[1] >= cl - 0.05 and m[2] >= ct_y - 0.05 and m[3] <= cr + 0.05 and m[4] <= cb + 0.05
            ]
            if not inside:
                continue
            bottom_item = max(inside, key=lambda m: m[6])
            _, _, _, _, _, _, eb, est_h_pt, avail_h_pt, b_snip = bottom_item
            if avail_h_pt < 96.0:
                continue
            fill_ratio = est_h_pt / max(avail_h_pt, 1.0)
            empty_below_in = cb - eb
            if (fill_ratio < 0.35 and empty_below_in >= 0.85) or (fill_ratio < 0.45 and empty_below_in >= 1.15):
                warnings.append(
                    f"[{tag}] Possible card-internal cavity (body fills {fill_ratio*100:.0f}%, "
                    f"{empty_below_in:.2f}in blank at bottom of card): '{b_snip}'."
                )

        # 6. Pairwise text-box collision check
        for i in range(len(text_boxes)):
            for j in range(i + 1, len(text_boxes)):
                ov = _rect_overlap_ratio(text_boxes[i][1:5], text_boxes[j][1:5])
                if ov > 0.12:
                    errors.append(
                        f"[{tag}] Overlapping textboxes ({ov*100:.0f}% overlap): "
                        f"'{text_boxes[i][5]}' <-> '{text_boxes[j][5]}'."
                    )

        # 7. Table/Chart vs Textbox & Table/Chart mutual collision check
        for dz, dl, dt_y, dr, db_y, dlabel in data_frames:
            for tz, tl, tt_y, tr, tb_y, tsnip in text_boxes:
                ov = _rect_overlap_ratio((dl, dt_y, dr, db_y), (tl, tt_y, tr, tb_y))
                if ov > 0.12:
                    errors.append(
                        f"[{tag}] {dlabel} overlaps textbox '{tsnip}' ({ov*100:.0f}% overlap)."
                    )
        for i in range(len(data_frames)):
            for j in range(i + 1, len(data_frames)):
                ov = _rect_overlap_ratio(data_frames[i][1:5], data_frames[j][1:5])
                if ov > 0.12:
                    errors.append(
                        f"[{tag}] {data_frames[i][5]} overlaps {data_frames[j][5]} ({ov*100:.0f}% overlap)."
                    )

        # 8. Z-order picture-over-text & solid-shape-over-text occlusion check
        for pz, pl, pt_y, pr, pb, plabel in pictures:
            for tz, tl, tt_y, tr, tb_y, tsnip in text_boxes:
                if pz > tz:
                    ov = _rect_overlap_ratio((pl, pt_y, pr, pb), (tl, tt_y, tr, tb_y))
                    if ov > 0.10:
                        errors.append(
                            f"[{tag}] Picture '{plabel}' (z={pz}) occludes textbox '{tsnip}' (z={tz}, {ov*100:.0f}% covered)."
                        )
        for sz, sl, st_y, sr, sb_y in opaque_shapes:
            for tz, tl, tt_y, tr, tb_y, tsnip in text_boxes:
                if sz > tz:
                    ov = _rect_overlap_ratio((sl, st_y, sr, sb_y), (tl, tt_y, tr, tb_y))
                    if ov > 0.25:
                        errors.append(
                            f"[{tag}] Opaque shape (z={sz}) occludes textbox '{tsnip}' (z={tz}, {ov*100:.0f}% covered)."
                        )

        if data_frames:
            has_visual_anchor = True
        if mode == "presenting" and slide_visible_chars > 180:
            warnings.append(
                f"[{tag}] High text density for presenting mode ({slide_visible_chars} chars > 180); "
                f"tighten copy to <=160 chars and move detail to speaker notes."
            )
        slide_text_only_flags.append((not has_visual_anchor) and slide_visible_chars >= 60)

        slide_box_counts.append(slide_boxes)
        if slide_boxes > bb["max_boxes_per_slide"]:
            box_target.append(
                f"[{tag}] High rectangular box count ({slide_boxes} boxes > {bb['max_boxes_per_slide']}); "
                f"reduce the number of distinct rectangular blocks; use whitespace, hairlines, or a single dominant element instead."
            )

    n_slides = len(prs.slides)
    heavy_min = bb["heavy_slide_min_boxes"]
    heavy_slides = [i + 1 for i, c in enumerate(slide_box_counts) if c >= heavy_min]
    max_consec = bb["max_consecutive_heavy_slides"]
    streak_start = None
    for idx_c, cnt in enumerate(slide_box_counts, 1):
        if cnt >= heavy_min:
            if streak_start is None:
                streak_start = idx_c
        else:
            if streak_start is not None:
                streak_len = idx_c - streak_start
                if streak_len > max_consec:
                    box_target.append(
                        f"[Deck] {streak_len} consecutive card-heavy slides (Slides {streak_start:02d}-{idx_c - 1:02d}, "
                        f">={heavy_min} blocks each); alternate with pages built from whitespace, hairlines, or a single large element."
                    )
                streak_start = None
    if streak_start is not None:
        streak_len = len(slide_box_counts) - streak_start + 1
        if streak_len > max_consec:
            box_target.append(
                f"[Deck] {streak_len} consecutive card-heavy slides (Slides {streak_start:02d}-{len(slide_box_counts):02d}, "
                f">={heavy_min} blocks each); alternate with pages built from whitespace, hairlines, or a single large element."
            )
    if n_slides >= 4 and (len(heavy_slides) / n_slides) > bb["max_heavy_slide_ratio"]:
        box_target.append(
            f"[Deck] Card-heavy slides dominate deck ({len(heavy_slides)}/{n_slides} slides have >={heavy_min} boxes, "
            f">{int(bb['max_heavy_slide_ratio']*100)}%); most pages should rely on whitespace and hairlines rather than filled blocks."
        )

    # Non-blocking visual pacing check: warn on >2 consecutive text-only content slides
    to_start = None
    for idx_t, is_to in enumerate(slide_text_only_flags, 1):
        if is_to:
            if to_start is None:
                to_start = idx_t
        else:
            if to_start is not None:
                if idx_t - to_start > 2:
                    warnings.append(
                        f"[Deck] {idx_t - to_start} consecutive text-only content slides "
                        f"(Slides {to_start:02d}-{idx_t - 1:02d}); interleave an RGBA visual, styled frame, diagram, chart, or table."
                    )
                to_start = None
    if to_start is not None and (len(slide_text_only_flags) - to_start + 1) > 2:
        warnings.append(
            f"[Deck] {len(slide_text_only_flags) - to_start + 1} consecutive text-only content slides "
            f"(Slides {to_start:02d}-{len(slide_text_only_flags):02d}); interleave an RGBA visual, styled frame, diagram, chart, or table."
        )

    # Deck-wide background surface consistency check
    dark_slides = [i for i, p in enumerate(slide_surface_polarities, 1) if p == "dark"]
    light_slides = [i for i, p in enumerate(slide_surface_polarities, 1) if p == "light"]
    if dark_slides and light_slides:
        d_str = ",".join(f"{i:02d}" for i in dark_slides)
        l_str = ",".join(f"{i:02d}" for i in light_slides)
        warnings.append(
            f"[Deck] Mixed background surfaces detected (dark: Slides {d_str}; light: Slides {l_str}); "
            f"keep one unified background surface and texture across the entire deck."
        )

    total_boxes = sum(slide_box_counts)
    avg_boxes = total_boxes / max(n_slides, 1)
    max_boxes = max(slide_box_counts) if slide_box_counts else 0

    print(f"=== Static Lint Report: {os.path.basename(pptx_path)} ({n_slides} slides, {sw:.2f}x{sh:.2f} in, mode={mode}) ===")
    for e in errors:
        print("  [ERROR]", e)
    for w_msg in warnings:
        print("  [WARN] ", w_msg)
    print(
        f"Box Variety: {total_boxes} rectangular container(s) across {n_slides} slide(s) "
        f"(avg {avg_boxes:.2f}/slide, max {max_boxes}/slide, heavy={len(heavy_slides)}/{n_slides})."
    )
    print(f"Summary: {len(errors)} error(s), {len(warnings)} warning(s).")
    if return_messages:
        return errors, warnings
    return len(errors), len(warnings)


def main():
    parser = argparse.ArgumentParser(description="Static pre-flight PPTX quality linter (v4.0).")
    parser.add_argument("pptx", help="Path to .pptx file")
    parser.add_argument("--strict", action="store_true", help="Exit non-zero if any [ERROR] is found")
    parser.add_argument("--strict-boxes", action="store_true",
                        help="Treat all box-budget violations (per-slide, consecutive, and deck ratio) as [ERROR] and exit non-zero on errors")
    parser.add_argument("--mode", default="reading", choices=["reading", "presenting"],
                        help="Typography floor mode (default: reading)")
    parser.add_argument("--check-alt-text", action="store_true", help="Warn on pictures missing accessibility alt text")
    args = parser.parse_args()

    if not os.path.exists(args.pptx):
        print(f"ERROR: File not found: {args.pptx}", file=sys.stderr)
        sys.exit(1)

    n_err, _ = lint_presentation(
        os.path.abspath(args.pptx),
        mode=args.mode,
        check_alt_text=args.check_alt_text,
        strict_boxes=args.strict_boxes,
    )
    if (args.strict or args.strict_boxes) and n_err > 0:
        sys.exit(2)


if __name__ == "__main__":
    main()
