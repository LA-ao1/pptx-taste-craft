# -*- coding: utf-8 -*-
"""Validate Nano Banana 3 generated image assets (strict RGBA / opaque backdrop + aspect) and safe autocrop."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import numpy as np
from PIL import Image


IMAGE_EXTS = {".png", ".webp", ".jpg", ".jpeg"}


def _collect_targets(raw_targets: list[str]) -> list[Path]:
    """Expand file and directory paths into a sorted list of image files."""
    files: list[Path] = []
    for raw in raw_targets:
        path = Path(raw).expanduser().resolve()
        if path.is_dir():
            for item in sorted(path.iterdir()):
                if item.is_file() and item.suffix.lower() in IMAGE_EXTS:
                    files.append(item)
        else:
            files.append(path)
    return files


def _parse_aspect(raw: str | None) -> float | None:
    """Parse an aspect ratio string such as '16:9' or '1.7778' into a float."""
    if not raw:
        return None
    text = raw.strip()
    if ":" in text:
        parts = text.split(":", 1)
        return float(parts[0]) / float(parts[1])
    return float(text)


def _border_mask(height: int, width: int, frac: float = 0.03) -> np.ndarray:
    """Build a boolean mask covering the outer border ring of all four edges."""
    bw = max(2, int(round(width * frac)))
    bh = max(2, int(round(height * frac)))
    mask = np.zeros((height, width), dtype=bool)
    mask[:bh, :] = True
    mask[height - bh :, :] = True
    mask[:, :bw] = True
    mask[:, width - bw :] = True
    return mask


def _relative_luminance_mean(rgb_pixels: np.ndarray) -> float:
    """Compute mean Rec.709 perceived luminance (0..255 scale) for Nx3 RGB pixels."""
    if len(rgb_pixels) == 0:
        return 0.0
    lum = 0.2126 * rgb_pixels[:, 0] + 0.7152 * rgb_pixels[:, 1] + 0.0722 * rgb_pixels[:, 2]
    return float(np.mean(lum))


def _autocrop_rgba(img: Image.Image, pad: int | None) -> tuple[Image.Image, dict]:
    """Crop transparent margins around alpha > 2; no-op if subject already touches canvas edge."""
    alpha = np.array(img.getchannel("A"))
    ys, xs = np.where(alpha > 2)
    w, h = img.size
    if len(xs) == 0 or len(ys) == 0:
        return img, {"noop": True, "reason": "empty_alpha", "size": [w, h], "bbox": [0, 0, w, h]}

    x_min, x_max = int(xs.min()), int(xs.max())
    y_min, y_max = int(ys.min()), int(ys.max())
    if x_min <= 1 or y_min <= 1 or x_max >= w - 2 or y_max >= h - 2:
        return img, {"noop": True, "reason": "touches_edge", "size": [w, h], "bbox": [0, 0, w, h]}

    fg_w = x_max - x_min + 1
    fg_h = y_max - y_min + 1
    eff_pad = pad if pad is not None else max(2, int(round(max(fg_w, fg_h) * 0.04)))

    left = max(0, x_min - eff_pad)
    top = max(0, y_min - eff_pad)
    right = min(w, x_max + 1 + eff_pad)
    bottom = min(h, y_max + 1 + eff_pad)
    cropped = img.crop((left, top, right, bottom))
    return cropped, {"noop": False, "pad_px": eff_pad, "size": [cropped.width, cropped.height], "bbox": [left, top, right, bottom]}


def _clean_output_path(path: Path, in_place: bool, out_dir: Path | None) -> Path:
    """Resolve non-destructive output path unless --in-place is explicitly set."""
    if in_place:
        return path
    target_dir = out_dir if out_dir else path.parent
    return target_dir / f"{path.stem}_clean.png"


def validate_one(
    path: Path,
    expect_rgba: bool,
    expect_opaque: bool,
    autocrop: bool,
    pad: int | None,
    out_dir: Path | None,
    in_place: bool = False,
    target_aspect: float | None = None,
    aspect_tol: float = 0.035,
    kind: str = "auto",
) -> dict:
    """Validate a single image asset and optionally write a safely autocropped PNG."""
    if not path.exists():
        return {"path": str(path), "ok": False, "reasons": ["file_not_found"], "warnings": []}

    try:
        with Image.open(path) as img:
            width, height = img.size
            orig_mode = img.mode
            reasons: list[str] = []
            warnings: list[str] = []

            if width < 64 or height < 64:
                reasons.append(f"dimensions_too_small ({width}x{height})")

            is_true_rgba = orig_mode == "RGBA"
            transparent_ratio = 0.0
            opaque_ratio = 1.0
            border_trans_ratio = 0.0

            if is_true_rgba:
                arr = np.array(img)
                alpha = arr[:, :, 3]
                transparent_ratio = float(np.mean(alpha <= 15))
                opaque_ratio = float(np.mean(alpha >= 200))
                visible_alpha = alpha >= 32
                visible_ratio = float(np.mean(visible_alpha))
                visible_px = int(np.sum(visible_alpha))
                b_mask = _border_mask(height, width, frac=0.03)
                border_alpha = alpha[b_mask]
                border_trans_ratio = float(np.mean(border_alpha <= 15))

                if expect_rgba:
                    if transparent_ratio < 0.05:
                        reasons.append(f"almost_no_transparency ({transparent_ratio:.1%})")
                    if transparent_ratio > 0.995 or (opaque_ratio < 0.005 and visible_ratio < 0.01 and visible_px < 400):
                        reasons.append(f"empty_canvas (opaque={opaque_ratio:.1%}, visible_px={visible_px})")
                    if border_trans_ratio < 0.65:
                        reasons.append(
                            f"opaque_border_likely_fake_transparency (border_trans={border_trans_ratio:.1%})"
                        )

                    # Non-blocking P1 warnings
                    semi_ratio = float(np.mean((border_alpha > 15) & (border_alpha < 250)))
                    if semi_ratio > 0.25:
                        warnings.append(f"semi_opaque_border ({semi_ratio:.1%})")

                    edge_mask = (alpha > 0) & (alpha < 64)
                    inner_mask = alpha >= 250
                    if np.any(edge_mask) and np.any(inner_mask):
                        lum_edge = _relative_luminance_mean(arr[:, :, :3][edge_mask])
                        lum_inner = _relative_luminance_mean(arr[:, :, :3][inner_mask])
                        if (lum_edge - lum_inner) > 40.0:
                            warnings.append(f"light_fringe_risk (delta_lum={lum_edge - lum_inner:.1f})")

                    if kind == "styled_frame":
                        y0, y1 = int(height * 0.25), int(height * 0.75)
                        x0, x1 = int(width * 0.25), int(width * 0.75)
                        c_alpha = alpha[y0:y1, x0:x1]
                        if np.mean(c_alpha >= 32) > 0.05:
                            c_rgb = arr[y0:y1, x0:x1, :3].astype(np.float32)
                            c_lum = 0.2126 * c_rgb[:, :, 0] + 0.7152 * c_rgb[:, :, 1] + 0.0722 * c_rgb[:, :, 2]
                            grad = float(np.mean(np.abs(np.diff(c_lum, axis=1))))
                            if grad > 12.0:
                                warnings.append(f"possible_interior_clutter (grad={grad:.1f})")
            elif expect_rgba:
                reasons.append(f"not_true_rgba (mode={orig_mode})")

            if expect_opaque and is_true_rgba and transparent_ratio > 0.02:
                reasons.append(f"unexpected_transparency ({transparent_ratio:.1%})")
            elif expect_opaque and orig_mode in ("LA", "PA"):
                reasons.append(f"unexpected_transparency_mode (mode={orig_mode})")

            ar = width / float(max(height, 1))
            crop_loss_pct = None
            if expect_opaque and target_aspect is not None:
                rel_diff = abs(ar - target_aspect) / max(target_aspect, 1e-6)
                crop_loss_pct = round((1.0 - min(ar, target_aspect) / max(ar, target_aspect)) * 100.0, 2)
                if rel_diff > aspect_tol:
                    reasons.append(f"aspect_mismatch (actual={ar:.3f}, target={target_aspect:.3f}, diff={rel_diff:.1%})")

            cropped_info = None
            written_path = str(path)
            if not reasons and autocrop and expect_rgba and is_true_rgba:
                if kind == "styled_frame":
                    cropped_info = {
                        "noop": True,
                        "reason": "kind_styled_frame_preserves_outer_margin",
                        "size": [width, height],
                        "bbox": [0, 0, width, height],
                    }
                else:
                    cropped, cropped_info = _autocrop_rgba(img, pad=pad)
                    if not cropped_info.get("noop"):
                        target_out = _clean_output_path(path, in_place=in_place, out_dir=out_dir)
                        target_out.parent.mkdir(parents=True, exist_ok=True)
                        cropped.save(target_out, format="PNG")
                        written_path = str(target_out)

            return {
                "path": str(path),
                "written_path": written_path,
                "ok": len(reasons) == 0,
                "reasons": reasons,
                "warnings": warnings,
                "width": width,
                "height": height,
                "mode": orig_mode,
                "has_alpha": is_true_rgba,
                "aspect_ratio": round(ar, 4),
                "crop_loss_pct": crop_loss_pct,
                "transparent_ratio": round(transparent_ratio, 4),
                "opaque_ratio": round(opaque_ratio, 4),
                "border_transparent_ratio": round(border_trans_ratio, 4),
                "autocrop": cropped_info,
            }
    except Exception as exc:
        return {"path": str(path), "ok": False, "reasons": [f"unreadable_image: {exc}"], "warnings": []}


def main() -> int:
    """CLI entry point for asset validation."""
    parser = argparse.ArgumentParser(description="Validate Nano Banana 3 RGBA/opaque assets.")
    parser.add_argument("targets", nargs="+", help="Image file paths or directories.")
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--expect-rgba", action="store_true", help="Require strict 4-channel RGBA transparent foreground.")
    group.add_argument("--expect-opaque", action="store_true", help="Require opaque backdrop image.")
    parser.add_argument("--autocrop", action="store_true", help="Autocrop transparent margins (writes *_clean.png by default).")
    parser.add_argument("--in-place", action="store_true", help="Allow overwriting original files when --autocrop is used.")
    parser.add_argument("--pad", type=int, default=None, help="Fixed padding pixels around autocrop (default: 4%% of subject).")
    parser.add_argument("--out-dir", help="Optional output directory for autocropped PNGs.")
    parser.add_argument("--aspect", help="Expected aspect ratio for --expect-opaque (e.g. 16:9).")
    parser.add_argument("--aspect-tol", type=float, default=0.035, help="Relative aspect tolerance (default: 0.035).")
    parser.add_argument("--kind", choices=("auto", "icon", "styled_frame", "backdrop"), default="auto",
                        help="Asset role ('styled_frame' skips autocrop to keep outer margin and checks interior clutter).")
    parser.add_argument("--json", action="store_true", help="Print JSON report.")
    args = parser.parse_args()

    out_dir = Path(args.out_dir).expanduser().resolve() if args.out_dir else None
    target_aspect = _parse_aspect(args.aspect)
    files = _collect_targets(args.targets)
    results = [
        validate_one(
            path=f,
            expect_rgba=args.expect_rgba,
            expect_opaque=args.expect_opaque,
            autocrop=args.autocrop,
            pad=(max(0, args.pad) if args.pad is not None else None),
            out_dir=out_dir,
            in_place=args.in_place,
            target_aspect=target_aspect,
            aspect_tol=args.aspect_tol,
            kind=args.kind,
        )
        for f in files
    ]
    all_ok = bool(results) and all(r["ok"] for r in results)
    warn_count = sum(len(r.get("warnings", [])) for r in results)
    payload = {
        "ok": all_ok,
        "total": len(results),
        "passed": sum(1 for r in results if r["ok"]),
        "failed": sum(1 for r in results if not r["ok"]),
        "warning_count": warn_count,
        "results": results,
    }
    if args.json:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        for r in results:
            status = "PASS" if r["ok"] else f"FAIL ({', '.join(r['reasons'])})"
            print(f"[{status}] {r['path']}")
            for w in r.get("warnings", []):
                print(f"  [WARN] {w}")
        print(f"Summary: {payload['passed']}/{payload['total']} passed, {warn_count} warning(s)")
    return 0 if all_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
