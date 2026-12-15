#!/usr/bin/env python3
"""Slice 3x3 style-library asset sheets and vectorize all 126 icons into SVGs.

Each preset sheet in `assets/style_library/asset_sheets/<preset>.jpg` is sliced
into 9 transparent RGBA PNGs via `slice_asset_sheet.extract_sheet_icon` and traced
into clean multi-color SVGs (`assets/style_library/icons/<preset>/icon_01..09.svg`)
using `vtracer`.

CLI:
  python vectorize_icons.py                # vectorize all 14 presets (126 icons)
  python vectorize_icons.py --preset academic_clean
"""

import argparse
import os
import sys
import tempfile

import numpy as np
from PIL import Image
import vtracer

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from slice_asset_sheet import ASSET_SHEETS_DIR, STYLE_LIBRARY_DIR, extract_sheet_icon  # noqa: E402
from vectorize_text_frames import _normalize_svg  # noqa: E402

ICONS_DIR = os.path.join(STYLE_LIBRARY_DIR, "icons")


def vectorize_preset_icons(preset_id, out_dir=ICONS_DIR, grid=3):
    """Extract and vectorize all 9 icons of `preset_id` into SVG files."""
    preset_out = os.path.join(out_dir, preset_id)
    os.makedirs(preset_out, exist_ok=True)
    written = []

    cfg = vtracer.Config(
        clustering="color-cluster",
        hierarchical="stacked",
        mode="spline",
        filter_speckle=6,
        color_precision=6,
        layer_difference=16,
        corner_threshold=60,
        length_threshold=4.0,
        max_iterations=10,
        splice_threshold=45,
        path_precision=2,
        optimize=1,
    )

    with tempfile.TemporaryDirectory() as td:
        for idx in range(1, grid * grid + 1):
            tmp_png = os.path.join(td, f"icon_{idx:02d}.png")
            extract_sheet_icon(preset_id, idx, tmp_png, grid=grid, remove_bg=True)
            with Image.open(tmp_png) as im:
                rgba = np.array(im.convert("RGBA"))
            h, w, _ = rgba.shape
            svg_str = cfg.convert_pixels(rgba.tobytes(), w, h)
            out_svg = os.path.join(preset_out, f"icon_{idx:02d}.svg")
            with open(out_svg, "w", encoding="utf-8") as f:
                f.write(svg_str)
            _normalize_svg(out_svg, w, h)
            written.append(out_svg)
    return written


def main():
    parser = argparse.ArgumentParser(description="Vectorize 3x3 icon asset sheets into SVGs.")
    parser.add_argument("--preset", help="Single preset ID to vectorize (default: all).")
    parser.add_argument("--out-dir", default=ICONS_DIR, help="Output icons root directory.")
    args = parser.parse_args()

    if args.preset:
        presets = [args.preset]
    else:
        presets = sorted(
            os.path.splitext(fn)[0]
            for fn in os.listdir(ASSET_SHEETS_DIR)
            if fn.lower().endswith((".jpg", ".jpeg", ".png"))
        )

    total = 0
    for pid in presets:
        files = vectorize_preset_icons(pid, out_dir=args.out_dir)
        total += len(files)
        print(f"[OK] {pid}: {len(files)} SVG icons")
    print(f"Done: {total} SVG icons written to {args.out_dir}")


if __name__ == "__main__":
    main()
