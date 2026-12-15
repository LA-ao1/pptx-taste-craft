#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PPTX <-> Canonical SVG round-trip helper for pptx-taste-craft.

Enables editing specific slides of an existing `.pptx` deck/template via SVG
while preserving the original slide masters, layouts, and all untouched slides.

CLI:
  python roundtrip_pptx.py export deck.pptx --out-dir ./svg_pages
  python roundtrip_pptx.py apply deck.pptx --svg-dir ./svg_pages --slides 2,4 --out patched.pptx
"""

import argparse
import os
import sys
from xml.sax.saxutils import escape

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from svg_engine import EMU_PER_INCH, render_svg_to_slide  # noqa: E402

PX_PER_INCH = 96.0


def _rgb_hex(color_obj):
    try:
        if color_obj is not None and color_obj.rgb is not None:
            r, g, b = color_obj.rgb
            return f"#{r:02X}{g:02X}{b:02X}"
    except Exception:
        pass
    return None


def _solid_fill_hex(fill_obj):
    try:
        if fill_obj is not None and fill_obj.type == 1:  # MSO_FILL.SOLID
            return _rgb_hex(fill_obj.fore_color)
    except Exception:
        pass
    return None


def _emu_to_px(emu):
    return (emu / EMU_PER_INCH) * PX_PER_INCH


def export_pptx_to_svg(pptx_path, out_dir):
    """Export each slide of `pptx_path` to `slide_XX.svg` in `out_dir`."""
    prs = Presentation(pptx_path)
    os.makedirs(out_dir, exist_ok=True)
    w_px = _emu_to_px(prs.slide_width)
    h_px = _emu_to_px(prs.slide_height)
    written = []

    for idx, slide in enumerate(prs.slides, start=1):
        lines = [
            '<?xml version="1.0" encoding="UTF-8"?>',
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{w_px:.1f}" height="{h_px:.1f}" '
            f'viewBox="0 0 {w_px:.2f} {h_px:.2f}" data-slide-index="{idx}">',
        ]
        bg_hex = _solid_fill_hex(slide.background.fill)
        if bg_hex:
            lines.append(f'  <rect x="0" y="0" width="{w_px:.2f}" height="{h_px:.2f}" fill="{bg_hex}"/>')

        for sh in slide.shapes:
            x = _emu_to_px(sh.left)
            y = _emu_to_px(sh.top)
            w = _emu_to_px(sh.width)
            h = _emu_to_px(sh.height)

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                name = escape(sh.name or "picture")
                lines.append(
                    f'  <rect x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" '
                    f'fill="#E2E8F0" stroke="#94A3B8" stroke-width="1" data-shape-type="picture" data-name="{name}"/>'
                )
                continue

            if sh.has_table:
                lines.append(
                    f'  <rect x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" '
                    f'fill="#F8FAFC" stroke="#64748B" stroke-width="1" data-shape-type="table"/>'
                )
                continue

            fill_hex = _solid_fill_hex(sh.fill) if hasattr(sh, "fill") else None
            stroke_hex = None
            stroke_w = 0.0
            try:
                if sh.line is not None and sh.line.fill.type == 1:
                    stroke_hex = _rgb_hex(sh.line.color)
                    stroke_w = (sh.line.width / 12700.0) * (PX_PER_INCH / 72.0) if sh.line.width else 1.0
            except Exception:
                pass

            if fill_hex or stroke_hex:
                f_attr = fill_hex or "none"
                s_attr = f' stroke="{stroke_hex}" stroke-width="{stroke_w:.2f}"' if stroke_hex else ""
                lines.append(
                    f'  <rect x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" fill="{f_attr}"{s_attr}/>'
                )

            if sh.has_text_frame:
                cur_y = y + 18.0
                for p in sh.text_frame.paragraphs:
                    txt = p.text.strip()
                    if not txt:
                        continue
                    pt = 14.0
                    fg = "#1A1A1A"
                    bold = False
                    if p.runs:
                        r0 = p.runs[0]
                        if r0.font.size is not None:
                            pt = r0.font.size.pt
                        fg = _rgb_hex(r0.font.color) or fg
                        bold = bool(r0.font.bold)
                    fs_px = pt * (PX_PER_INCH / 72.0)
                    fw = ' font-weight="bold"' if bold else ""
                    lines.append(
                        f'  <text x="{x + 6.0:.2f}" y="{cur_y:.2f}" font-size="{fs_px:.2f}" '
                        f'fill="{fg}"{fw}>{escape(txt)}</text>'
                    )
                    cur_y += fs_px * 1.35

        lines.append("</svg>")
        out_p = os.path.join(out_dir, f"slide_{idx:02d}.svg")
        with open(out_p, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
        written.append(out_p)
    return written


def roundtrip_svg_to_pptx(base_pptx_path, svg_dir, out_pptx_path, slides=None):
    """Replace only `slides` (1-based) in `base_pptx_path` from `svg_dir/slide_XX.svg`."""
    prs = Presentation(base_pptx_path)
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH

    if slides is None:
        target_indices = []
        for idx in range(1, len(prs.slides) + 1):
            if os.path.isfile(os.path.join(svg_dir, f"slide_{idx:02d}.svg")):
                target_indices.append(idx)
    else:
        target_indices = sorted(set(int(s) for s in slides))

    for idx in target_indices:
        if not (1 <= idx <= len(prs.slides)):
            raise IndexError(f"Slide index {idx} out of range (1..{len(prs.slides)})")
        svg_p = os.path.join(svg_dir, f"slide_{idx:02d}.svg")
        if not os.path.isfile(svg_p):
            raise FileNotFoundError(f"Missing SVG for slide {idx}: {svg_p}")

        slide = prs.slides[idx - 1]
        spTree = slide.shapes._spTree
        for sh in list(slide.shapes):
            spTree.remove(sh._element)

        render_svg_to_slide(
            slide, svg_p, 0.0, 0.0, w_in, h_in,
            preserve_aspect=False, group=False,
        )

    os.makedirs(os.path.dirname(os.path.abspath(out_pptx_path)), exist_ok=True)
    prs.save(out_pptx_path)
    return os.path.abspath(out_pptx_path)


def main():
    parser = argparse.ArgumentParser(description="PPTX <-> SVG round-trip tool.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_exp = sub.add_parser("export", help="Export slides to canonical SVG files.")
    p_exp.add_argument("pptx", help="Input .pptx file.")
    p_exp.add_argument("--out-dir", required=True, help="Output directory for slide_XX.svg.")

    p_app = sub.add_parser("apply", help="Apply modified slide_XX.svg back into a copy of the base .pptx.")
    p_app.add_argument("pptx", help="Base .pptx file (untouched slides & masters are preserved).")
    p_app.add_argument("--svg-dir", required=True, help="Directory containing slide_XX.svg files.")
    p_app.add_argument("--slides", help="Comma-separated 1-based slide indices to update (e.g. 2,4).")
    p_app.add_argument("--out", required=True, help="Output .pptx path.")

    args = parser.parse_args()
    if args.cmd == "export":
        files = export_pptx_to_svg(args.pptx, args.out_dir)
        print(f"Exported {len(files)} SVG slide(s) to {args.out_dir}")
    elif args.cmd == "apply":
        slides = [int(x.strip()) for x in args.slides.split(",") if x.strip()] if args.slides else None
        out = roundtrip_svg_to_pptx(args.pptx, args.svg_dir, args.out, slides=slides)
        print(f"Saved round-tripped deck: {out}")


if __name__ == "__main__":
    main()
