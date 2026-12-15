#!/usr/bin/env python3
"""Slice reusable 3x3 style-library asset sheets into transparent RGBA PNG icons.

Each preset in `assets/style_library/asset_sheets/<preset>.jpg` is a 3x3 grid
of 9 cohesive icons/ornaments on a uniform light or dark surface. This script
extracts one cell (1..9, row-major) or all 9 cells, removes the exterior
background via edge-connected color-distance flood-fill (preserving enclosed
interior fills like lightbulb glass or book pages), feathers edges smoothly,
and autocrops with 4% transparent padding.

CLI:
  python slice_asset_sheet.py <preset_or_path> --index 1 --out icon_01.png
  python slice_asset_sheet.py <preset_or_path> --all --out-dir ./icons
"""

import argparse
import os
import sys
from collections import deque

import numpy as np
from PIL import Image

SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STYLE_LIBRARY_DIR = os.path.join(SKILL_ROOT, "assets", "style_library")
ASSET_SHEETS_DIR = os.path.join(STYLE_LIBRARY_DIR, "asset_sheets")
STYLE_REFS_DIR = os.path.join(STYLE_LIBRARY_DIR, "style_refs")
TEXT_FRAMES_DIR = os.path.join(STYLE_LIBRARY_DIR, "text_frames")
ICONS_DIR = os.path.join(STYLE_LIBRARY_DIR, "icons")


def resolve_preset_assets(preset_id):
    """Return dict with absolute paths to style_ref, asset_sheet, 9 SVG icons, and 6 SVG text_frames."""
    ref_p = os.path.join(STYLE_REFS_DIR, f"{preset_id}.jpg")
    sheet_p = os.path.join(ASSET_SHEETS_DIR, f"{preset_id}.jpg")
    frames_dir = os.path.join(TEXT_FRAMES_DIR, preset_id)
    icons_dir = os.path.join(ICONS_DIR, preset_id)
    frames = []
    if os.path.isdir(frames_dir):
        frames = sorted(
            os.path.join(frames_dir, fn)
            for fn in os.listdir(frames_dir)
            if fn.lower().endswith(".svg")
        )
    icons = []
    if os.path.isdir(icons_dir):
        icons = sorted(
            os.path.join(icons_dir, fn)
            for fn in os.listdir(icons_dir)
            if fn.lower().endswith(".svg")
        )
    return {
        "style_ref": ref_p if os.path.isfile(ref_p) else None,
        "asset_sheet": sheet_p if os.path.isfile(sheet_p) else None,
        "icons": icons,
        "text_frames": frames,
    }


def _resolve_sheet_path(preset_or_path):
    if os.path.isfile(preset_or_path):
        return preset_or_path
    cand = os.path.join(ASSET_SHEETS_DIR, f"{preset_or_path}.jpg")
    if os.path.isfile(cand):
        return cand
    raise FileNotFoundError(f"Asset sheet not found for '{preset_or_path}' (checked {cand})")


def _remove_exterior_bg(rgb_arr, low_tol=24.0, high_tol=52.0):
    """Edge-connected background removal with smooth alpha feathering.

    Preserves enclosed interior fills (e.g. white inside a lightbulb or book)
    because only pixels reachable from the 4 outer borders are keyed out.
    """
    h, w, _ = rgb_arr.shape
    f_arr = rgb_arr.astype(np.float32)

    # Estimate local background color from the 6px perimeter ring
    ring = np.concatenate([
        f_arr[:6, :, :].reshape(-1, 3),
        f_arr[-6:, :, :].reshape(-1, 3),
        f_arr[:, :6, :].reshape(-1, 3),
        f_arr[:, -6:, :].reshape(-1, 3),
    ], axis=0)
    bg_rgb = np.median(ring, axis=0)

    dist = np.linalg.norm(f_arr - bg_rgb, axis=2)

    # Flood-fill from perimeter through pixels with dist <= high_tol
    bg_candidate = dist <= high_tol
    exterior = np.zeros((h, w), dtype=bool)
    q = deque()
    for x in range(w):
        if bg_candidate[0, x]:
            exterior[0, x] = True
            q.append((0, x))
        if bg_candidate[h - 1, x] and not exterior[h - 1, x]:
            exterior[h - 1, x] = True
            q.append((h - 1, x))
    for y in range(1, h - 1):
        if bg_candidate[y, 0] and not exterior[y, 0]:
            exterior[y, 0] = True
            q.append((y, 0))
        if bg_candidate[y, w - 1] and not exterior[y, w - 1]:
            exterior[y, w - 1] = True
            q.append((y, w - 1))

    while q:
        cy, cx = q.popleft()
        for ny, nx in ((cy - 1, cx), (cy + 1, cx), (cy, cx - 1), (cy, cx + 1)):
            if 0 <= ny < h and 0 <= nx < w and not exterior[ny, nx] and bg_candidate[ny, nx]:
                exterior[ny, nx] = True
                q.append((ny, nx))

    alpha = np.full((h, w), 255, dtype=np.uint8)
    # Fully transparent for exterior pixels within low_tol
    alpha[exterior & (dist <= low_tol)] = 0
    # Smooth linear feather between low_tol and high_tol on exterior boundary
    feather_mask = exterior & (dist > low_tol) & (dist <= high_tol)
    if np.any(feather_mask):
        t = (dist[feather_mask] - low_tol) / max(high_tol - low_tol, 1.0)
        alpha[feather_mask] = np.clip(np.round(t * 255.0), 0, 255).astype(np.uint8)

    rgba = np.dstack([rgb_arr, alpha])
    return rgba


def _autocrop_rgba(rgba_arr, pad_ratio=0.04):
    alpha = rgba_arr[:, :, 3]
    ys, xs = np.where(alpha > 8)
    if len(xs) == 0 or len(ys) == 0:
        return rgba_arr
    y0, y1 = int(ys.min()), int(ys.max()) + 1
    x0, x1 = int(xs.min()), int(xs.max()) + 1
    ch, cw = y1 - y0, x1 - x0
    pad = max(4, int(round(max(ch, cw) * pad_ratio)))
    out = np.zeros((ch + 2 * pad, cw + 2 * pad, 4), dtype=np.uint8)
    out[pad:pad + ch, pad:pad + cw] = rgba_arr[y0:y1, x0:x1]
    return out


def extract_sheet_icon(preset_or_path, index, out_path, grid=3, remove_bg=True,
                       low_tol=24.0, high_tol=52.0):
    """Extract 1-based cell `index` (1..grid*grid, row-major) into a transparent RGBA PNG."""
    if not (1 <= index <= grid * grid):
        raise ValueError(f"index must be in 1..{grid * grid}, got {index}")
    sheet_path = _resolve_sheet_path(preset_or_path)
    with Image.open(sheet_path) as im:
        rgb = im.convert("RGB")
        W, H = rgb.size
        cell_w = W / grid
        cell_h = H / grid
        r = (index - 1) // grid
        c = (index - 1) % grid
        # Trim 1.5% inner margin to avoid stray pixels from neighboring cells
        mx = int(round(cell_w * 0.015))
        my = int(round(cell_h * 0.015))
        x0 = int(round(c * cell_w)) + mx
        y0 = int(round(r * cell_h)) + my
        x1 = int(round((c + 1) * cell_w)) - mx
        y1 = int(round((r + 1) * cell_h)) - my
        crop = rgb.crop((x0, y0, x1, y1))
        arr = np.array(crop)

    if remove_bg:
        rgba = _remove_exterior_bg(arr, low_tol=low_tol, high_tol=high_tol)
        rgba = _autocrop_rgba(rgba, pad_ratio=0.04)
        out_im = Image.fromarray(rgba, mode="RGBA")
    else:
        out_im = Image.fromarray(arr, mode="RGB")

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    out_im.save(out_path, format="PNG")
    return os.path.abspath(out_path)


def main():
    parser = argparse.ArgumentParser(description="Slice 3x3 style-library asset sheets into RGBA PNG icons.")
    parser.add_argument("preset_or_path", help="Preset ID (e.g. handdrawn_notebook) or path to a 3x3 asset sheet.")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--index", type=int, help="1-based cell index (1..9, row-major).")
    group.add_argument("--all", action="store_true", help="Extract all 9 icons.")
    parser.add_argument("--out", help="Output PNG path (for --index).")
    parser.add_argument("--out-dir", help="Output directory (for --all).")
    parser.add_argument("--grid", type=int, default=3, help="Grid dimension (default 3).")
    parser.add_argument("--no-remove-bg", action="store_true", help="Skip background removal.")
    parser.add_argument("--low-tol", type=float, default=24.0, help="Full-transparency color distance threshold.")
    parser.add_argument("--high-tol", type=float, default=52.0, help="Feather upper color distance threshold.")
    args = parser.parse_args()

    if args.index is not None:
        if not args.out:
            parser.error("--out is required with --index")
        p = extract_sheet_icon(
            args.preset_or_path, args.index, args.out,
            grid=args.grid, remove_bg=not args.no_remove_bg,
            low_tol=args.low_tol, high_tol=args.high_tol,
        )
        print(p)
    else:
        if not args.out_dir:
            parser.error("--out-dir is required with --all")
        stem = os.path.splitext(os.path.basename(args.preset_or_path))[0]
        for idx in range(1, args.grid * args.grid + 1):
            out_p = os.path.join(args.out_dir, f"{stem}_icon_{idx:02d}.png")
            p = extract_sheet_icon(
                args.preset_or_path, idx, out_p,
                grid=args.grid, remove_bg=not args.no_remove_bg,
                low_tol=args.low_tol, high_tol=args.high_tol,
            )
            print(p)


if __name__ == "__main__":
    main()
