# -*- coding: utf-8 -*-
"""
Color-match a light paper-background illustration to a target slide hex color,
apply smooth alpha edge-feathering, and cap max pixel dimensions to keep .pptx size lean.

Safety guardrails (v4.0):
  - Color-matching assumes outer borders are uniform light paper. Dark borders,
    non-uniform/framed edges, or channel scales outside [0.85, 1.18] automatically
    skip color-matching (feathering still applies) to prevent overexposure.
  - `--max-side` (default 2000px) proportionally downscales oversized RGBA images
    so .pptx file size stays compact.

Usage:
  python blend_artwork.py <src_image> <dst_png> \
      --bg "#F7F3EB" \
      --feather 0.06,0.06,0.06,0.06 \
      [--crop 0.0,0.0,1.0,1.0] \
      [--max-side 2000] \
      [--no-color-match] \
      [--force-color-match]
"""
import argparse
import os
import numpy as np
from PIL import Image

SAFE_SCALE_MIN = 0.85
SAFE_SCALE_MAX = 1.18
MIN_PAPER_LUMINANCE = 0.65
MAX_BORDER_STD = 28.0


def parse_hex_rgb(hex_str):
    s = hex_str.strip().lstrip("#")
    if len(s) != 6:
        raise ValueError(f"Expected 6-digit hex color, got: {hex_str}")
    return np.array([int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)], dtype=np.float32)


def parse_quad(quad_str):
    vals = [float(v.strip()) for v in quad_str.split(",")]
    if len(vals) != 4:
        raise ValueError(f"Expected 4 comma-separated floats (left,top,right,bottom), got: {quad_str}")
    return tuple(vals)


def _rgb_luminance(rgb):
    return float((rgb[0] * 0.299 + rgb[1] * 0.587 + rgb[2] * 0.114) / 255.0)


def blend_artwork(src_path, dst_path, target_bg_hex="#F7F3EB",
                  feather_edges=(0.06, 0.06, 0.06, 0.06),
                  crop_box_frac=None, max_side=2000, match_bg=True, force_match=False):
    raw = Image.open(src_path)
    has_alpha = raw.mode in ("RGBA", "LA", "P", "PA")
    im = raw.convert("RGBA") if has_alpha else raw.convert("RGB")
    w, h = im.size
    if crop_box_frac:
        l, t, r, b = crop_box_frac
        im = im.crop((int(w * l), int(h * t), int(w * r), int(h * b)))
        w, h = im.size

    if max_side and max(w, h) > max_side:
        scale_dim = max_side / float(max(w, h))
        im = im.resize((max(1, int(round(w * scale_dim))), max(1, int(round(h * scale_dim)))), Image.Resampling.LANCZOS)

    alpha_src = None
    if has_alpha:
        # Keep the source transparency; never let Pillow blend it onto black.
        alpha_src = np.array(im.getchannel("A"), dtype=np.float32) / 255.0
        im = im.convert("RGB")
    arr = np.array(im, dtype=np.float32)
    hh, ww, _ = arr.shape

    color_applied = False
    if match_bg:
        target_bg = parse_hex_rgb(target_bg_hex)
        if alpha_src is not None:
            edge = np.zeros(arr.shape[:2], dtype=bool)
            edge[:12, :] = edge[-12:, :] = True
            edge[:, :12] = edge[:, -12:] = True
            edge &= alpha_src > 0.5
            border = arr[edge].reshape(-1, 3)
            if border.size == 0:
                border = arr.reshape(-1, 3)
        else:
            border = np.concatenate([
                arr[:12, :, :].reshape(-1, 3),
                arr[-12:, :, :].reshape(-1, 3),
                arr[:, :12, :].reshape(-1, 3),
                arr[:, -12:, :].reshape(-1, 3),
            ], axis=0)
        bg_est = np.median(border, axis=0)
        border_std = float(np.mean(np.std(border, axis=0)))
        bg_lum = _rgb_luminance(bg_est)
        raw_scale = target_bg / np.maximum(bg_est, 1.0)

        unsafe_reasons = []
        if bg_lum < MIN_PAPER_LUMINANCE:
            unsafe_reasons.append(f"dark border (lum={bg_lum:.2f} < {MIN_PAPER_LUMINANCE})")
        if border_std > MAX_BORDER_STD:
            unsafe_reasons.append(f"non-uniform/framed border (std={border_std:.1f} > {MAX_BORDER_STD})")
        if np.any(raw_scale < SAFE_SCALE_MIN) or np.any(raw_scale > SAFE_SCALE_MAX):
            unsafe_reasons.append(
                f"scale out of safe range [{SAFE_SCALE_MIN}, {SAFE_SCALE_MAX}]: "
                f"[{raw_scale[0]:.2f}, {raw_scale[1]:.2f}, {raw_scale[2]:.2f}]"
            )

        if unsafe_reasons and not force_match:
            print(
                f"[WARN] Skipped color-matching on {os.path.basename(src_path)} "
                f"({'; '.join(unsafe_reasons)}). Pass --no-color-match to silence or --force-color-match to override."
            )
        else:
            scale = np.clip(raw_scale, SAFE_SCALE_MIN, SAFE_SCALE_MAX)
            lum = (arr[:, :, 0] * 0.299 + arr[:, :, 1] * 0.587 + arr[:, :, 2] * 0.114) / 255.0
            w_map = np.clip((lum - 0.65) / 0.30, 0.0, 1.0)[:, :, None]
            arr = arr * (1.0 - w_map) + np.clip(arr * scale[None, None, :], 0, 255) * w_map
            color_applied = True

    fl, ft, fr, fb = feather_edges
    alpha = np.ones((hh, ww), dtype=np.float32)
    if alpha_src is not None:
        alpha *= alpha_src
    if fl > 0:
        px = max(1, int(ww * fl))
        alpha[:, :px] *= (np.linspace(0.0, 1.0, px) ** 1.2)[None, :]
    if fr > 0:
        px = max(1, int(ww * fr))
        alpha[:, -px:] *= (np.linspace(1.0, 0.0, px) ** 1.2)[None, :]
    if ft > 0:
        px = max(1, int(hh * ft))
        alpha[:px, :] *= (np.linspace(0.0, 1.0, px) ** 1.2)[:, None]
    if fb > 0:
        px = max(1, int(hh * fb))
        alpha[-px:, :] *= (np.linspace(1.0, 0.0, px) ** 1.2)[:, None]

    rgba = np.dstack([np.clip(arr, 0, 255).astype(np.uint8), (alpha * 255).astype(np.uint8)])
    os.makedirs(os.path.dirname(os.path.abspath(dst_path)), exist_ok=True)
    out = Image.fromarray(rgba, mode="RGBA")
    out.save(dst_path, "PNG", optimize=True)
    print(f"Saved blended artwork: {dst_path} ({out.size[0]}x{out.size[1]}, color_match={'applied' if color_applied else 'skipped'})")


def main():
    parser = argparse.ArgumentParser(description="Safely color-match, cap size, and edge-feather artwork onto slide canvas.")
    parser.add_argument("src", help="Source image path")
    parser.add_argument("dst", help="Destination PNG path")
    parser.add_argument("--bg", default="#F7F3EB", help="Target slide canvas hex color (default: #F7F3EB)")
    parser.add_argument("--feather", default="0.06,0.06,0.06,0.06",
                        help="Edge fade fractions left,top,right,bottom (default: 0.06,0.06,0.06,0.06)")
    parser.add_argument("--crop", default=None, help="Optional fractional crop left,top,right,bottom")
    parser.add_argument("--max-side", type=int, default=2000, help="Downscale if longest side exceeds N px (0 disables; default: 2000)")
    parser.add_argument("--no-color-match", action="store_true", help="Skip background color calibration")
    parser.add_argument("--force-color-match", action="store_true", help="Override safety guardrail (still clamped)")
    args = parser.parse_args()

    blend_artwork(
        args.src,
        args.dst,
        target_bg_hex=args.bg,
        feather_edges=parse_quad(args.feather),
        crop_box_frac=parse_quad(args.crop) if args.crop else None,
        max_side=args.max_side,
        match_bg=not args.no_color_match,
        force_match=args.force_color_match,
    )


if __name__ == "__main__":
    main()
