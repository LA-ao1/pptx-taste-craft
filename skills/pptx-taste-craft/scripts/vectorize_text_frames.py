#!/usr/bin/env python3
"""Slice 2x3 text-frame sheets and vectorize each frame into a transparent-hollow SVG.

Each sheet (`2720x1530`, 2 rows x 3 cols) contains 6 decorative text frames on a
uniform light or dark background. This script:
  1. Crops each of the 6 cells (1..6, row-major) with a small inner margin.
  2. Estimates local background color from the perimeter ring (plus adaptive noise
     tolerance for textured surfaces like chalkboard/paper) and keys out both
     exterior and hollow-interior background pixels to alpha = 0.
  3. Autocrops tightly with 3% transparent padding.
  4. Traces the cleaned RGBA image to a crisp multi-color vector SVG via `vtracer`
     with a clean `viewBox` and `preserveAspectRatio="none"`-ready geometry.

CLI:
  python vectorize_text_frames.py <input_dir> --out-dir <text_frames_dir>
"""

import argparse
import os
import re
import tempfile
import xml.etree.ElementTree as ET

import numpy as np
from PIL import Image
import vtracer

# Per-preset tuning for textured / glowing surfaces
PRESET_TOL = {
    "chalkboard_lecture": 48.0,
    "dark_cyber_dash": 42.0,
    "blueprint_engineering": 40.0,
    "keynote_glass_3d": 22.0,
    "claymorphism_3d": 24.0,
    "academic_clean": 26.0,
    "executive_minimal": 26.0,
}


def _clean_frame_rgba(rgb_arr, base_tol=30.0):
    """Key out uniform/textured exterior + hollow interior background to alpha=0."""
    h, w, _ = rgb_arr.shape
    f_arr = rgb_arr.astype(np.float32)

    # Sample perimeter ring (10px) for exterior background color + noise std
    ring = np.concatenate([
        f_arr[:10, :, :].reshape(-1, 3),
        f_arr[-10:, :, :].reshape(-1, 3),
        f_arr[:, :10, :].reshape(-1, 3),
        f_arr[:, -10:, :].reshape(-1, 3),
    ], axis=0)
    bg_rgb = np.median(ring, axis=0)
    ring_dist = np.linalg.norm(ring - bg_rgb, axis=1)
    adaptive_tol = max(base_tol, float(np.percentile(ring_dist, 98)) * 1.45 + 10.0)
    adaptive_tol = min(adaptive_tol, 58.0)

    dist_bg = np.linalg.norm(f_arr - bg_rgb, axis=2)
    mask_bg = dist_bg <= adaptive_tol

    # Also check central 36x36 patch: if it's a near-uniform hollow interior tint
    # (e.g. subtle dark HUD interior or soft card wash), key out pixels matching it
    # ONLY if the center is very close to bg_rgb (within 42 RGB units) so colored cards
    # like neo-pop/claymorphism frames keep intentional borders.
    cy, cx = h // 2, w // 2
    center_patch = f_arr[max(0, cy - 18):min(h, cy + 18), max(0, cx - 18):min(w, cx + 18)].reshape(-1, 3)
    center_rgb = np.median(center_patch, axis=0)
    center_std = float(np.mean(np.std(center_patch, axis=0)))
    if center_std < 12.0 and float(np.linalg.norm(center_rgb - bg_rgb)) < 42.0:
        dist_center = np.linalg.norm(f_arr - center_rgb, axis=2)
        mask_bg = mask_bg | (dist_center <= max(20.0, adaptive_tol * 0.72))

    alpha = np.where(mask_bg, 0, 255).astype(np.uint8)
    rgba = np.dstack([rgb_arr, alpha])

    # Autocrop tightly around visible strokes with 3% padding
    ys, xs = np.where(alpha > 0)
    if len(xs) == 0 or len(ys) == 0:
        return rgba
    y0, y1 = int(ys.min()), int(ys.max()) + 1
    x0, x1 = int(xs.min()), int(xs.max()) + 1
    ch, cw = y1 - y0, x1 - x0
    pad = max(8, int(round(max(ch, cw) * 0.03)))
    out = np.zeros((ch + 2 * pad, cw + 2 * pad, 4), dtype=np.uint8)
    out[pad:pad + ch, pad:pad + cw] = rgba[y0:y1, x0:x1]
    return out


def _normalize_svg(svg_path, width, height):
    """Ensure clean viewBox and valid XML on vtracer output."""
    txt = open(svg_path, encoding="utf-8").read()
    if "viewBox=" not in txt:
        txt = re.sub(
            r"<svg\b([^>]*)>",
            lambda m: f'<svg{m.group(1)} viewBox="0 0 {width} {height}">',
            txt,
            count=1,
        )
    # Validate XML parse
    ET.fromstring(txt)
    with open(svg_path, "w", encoding="utf-8") as f:
        f.write(txt)


def vectorize_sheet(sheet_path, preset_id, out_dir, rows=2, cols=3):
    """Slice a 2x3 sheet and write 6 vector SVGs to out_dir/<preset_id>/."""
    preset_out = os.path.join(out_dir, preset_id)
    os.makedirs(preset_out, exist_ok=True)
    base_tol = PRESET_TOL.get(preset_id, 30.0)
    written = []

    cfg = vtracer.Config(
        clustering="color-cluster",
        hierarchical="stacked",
        mode="spline",
        filter_speckle=8,
        color_precision=6,
        layer_difference=16,
        corner_threshold=60,
        length_threshold=4.0,
        max_iterations=10,
        splice_threshold=45,
        path_precision=2,
        optimize=1,
    )

    with Image.open(sheet_path) as im:
        rgb = im.convert("RGB")
        W, H = rgb.size
        cell_w = W / cols
        cell_h = H / rows

        idx = 0
        for r in range(rows):
            for c in range(cols):
                idx += 1
                mx = int(round(cell_w * 0.015))
                my = int(round(cell_h * 0.02))
                x0 = int(round(c * cell_w)) + mx
                y0 = int(round(r * cell_h)) + my
                x1 = int(round((c + 1) * cell_w)) - mx
                y1 = int(round((r + 1) * cell_h)) - my
                crop = np.array(rgb.crop((x0, y0, x1, y1)))
                rgba = _clean_frame_rgba(crop, base_tol=base_tol)
                ch, cw, _ = rgba.shape

                svg_str = cfg.convert_pixels(rgba.tobytes(), cw, ch)
                svg_out = os.path.join(preset_out, f"{preset_id}_frame_{idx:02d}.svg")
                with open(svg_out, "w", encoding="utf-8") as f:
                    f.write(svg_str)
                _normalize_svg(svg_out, cw, ch)
                written.append(svg_out)
    return written


def main():
    parser = argparse.ArgumentParser(description="Vectorize 2x3 text-frame sheets into transparent SVGs.")
    parser.add_argument("input_dir", help="Directory containing <preset_id>.jpg sheets.")
    parser.add_argument("--out-dir", required=True, help="Target text_frames directory.")
    args = parser.parse_args()

    total = 0
    for fn in sorted(os.listdir(args.input_dir)):
        if not fn.lower().endswith((".jpg", ".jpeg", ".png")):
            continue
        preset_id = os.path.splitext(fn)[0]
        paths = vectorize_sheet(os.path.join(args.input_dir, fn), preset_id, args.out_dir)
        total += len(paths)
        kb = sum(os.path.getsize(p) for p in paths) / 1024.0
        print(f"OK {preset_id}: {len(paths)} SVGs ({kb:.1f} KB)")
    print(f"Done: {total} SVGs written to {args.out_dir}")


if __name__ == "__main__":
    main()
