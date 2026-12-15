# -*- coding: utf-8 -*-
r"""
Export every slide of a .pptx file to aspect-ratio-preserving PNG images for visual QA,
plus optional contact sheets (2x2 or 3x2 grids).

v4.0 safety & diagnostics:
  - Reports actual COM host executable (CLSID\LocalServer32) plus live app.Name/app.Version,
    and explicitly warns if `PowerPoint.Application` is hijacked by WPS on Windows.
  - Never quits a user's already-running PowerPoint or WPS instance.
  - Supports `--renderer auto|powerpoint|wps|libreoffice`.
  - LibreOffice branch uses isolated `-env:UserInstallation` + 120s timeout; verified
    end-to-end on Windows with LibreOffice 26.8.3.1 + pypdfium2.
"""
import argparse
import math
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile
from PIL import Image, ImageDraw, ImageFont


def _lookup_com_server(progid):
    try:
        import winreg  # noqa: WPS433

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, f"{progid}\\CLSID") as k:
            clsid, _ = winreg.QueryValueEx(k, "")
        for sub in (f"CLSID\\{clsid}\\LocalServer32", f"WOW6432Node\\CLSID\\{clsid}\\LocalServer32"):
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, sub) as sk:
                    srv, _ = winreg.QueryValueEx(sk, "")
                    return srv
            except OSError:
                continue
    except Exception:
        pass
    return None


def _classify_com_server(cmd):
    if not cmd:
        return "unknown"
    low = cmd.lower()
    if "powerpnt.exe" in low:
        return "microsoft_powerpoint"
    if any(k in low for k in ("wpp.exe", "wps.exe", "kingsoft", "wpsoff")):
        return "wps"
    return "other"


def _export_via_com(progids, label, pptx_path, out_dir, width):
    import win32com.client  # noqa: WPS433

    last_err = None
    for progid in progids:
        app = None
        pres = None
        was_running = False
        had_existing_docs = False
        try:
            srv_cmd = _lookup_com_server(progid)
            srv_kind = _classify_com_server(srv_cmd)
            try:
                app = win32com.client.GetActiveObject(progid)
                was_running = True
            except Exception:
                app = win32com.client.DispatchEx(progid)
                was_running = False

            try:
                had_existing_docs = int(app.Presentations.Count) > 0
            except Exception:
                had_existing_docs = was_running

            app_name = getattr(app, "Name", "Unknown")
            app_ver = getattr(app, "Version", "?")
            if label == "PowerPoint" and srv_kind == "wps":
                print(
                    f"[WARN] Requested PowerPoint COM ({progid}), but registry LocalServer32 resolves to WPS "
                    f"({srv_cmd}). Output reflects WPS rendering, not Microsoft PowerPoint."
                )

            pres = app.Presentations.Open(pptx_path, True, False, False)
            sw = float(pres.PageSetup.SlideWidth)
            sh = float(pres.PageSetup.SlideHeight)
            height = max(1, int(round(width * (sh / max(sw, 1.0)))))
            count = pres.Slides.Count
            host_display = {
                "microsoft_powerpoint": "Microsoft PowerPoint",
                "wps": "WPS Office",
            }.get(srv_kind, label)
            tag = f"{label} -> {host_display}" if (label == "PowerPoint" and srv_kind == "wps") else host_display
            print(
                f"[{tag} ({progid})] Registry host: {srv_kind}"
                + (f" ({srv_cmd})" if srv_cmd else "")
                + f" | COM self-reported: {app_name} v{app_ver}"
            )
            print(f"  Opened {count} slides -> exporting {width}x{height} PNGs.")
            for idx in range(1, count + 1):
                out_png = os.path.join(out_dir, f"slide_{idx:02d}.png")
                pres.Slides(idx).Export(out_png, "PNG", width, height)
            return count
        except Exception as exc:
            last_err = exc
        finally:
            if pres is not None:
                try:
                    pres.Close()
                except Exception:
                    pass
            # Only Quit if WE launched a fresh instance and zero presentations remain open
            if app is not None and not was_running and not had_existing_docs:
                try:
                    if int(app.Presentations.Count) == 0:
                        app.Quit()
                except Exception:
                    pass
    raise RuntimeError(f"{label} COM failed: {last_err}")


def _find_soffice():
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        return soffice
    for p in [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
    ]:
        if os.path.exists(p):
            return p
    return None


def _numeric_key(filename):
    m = re.search(r"(\d+)(?=\.[^.]+$)", filename)
    return int(m.group(1)) if m else 0


def _export_via_libreoffice(pptx_path, out_dir, width):
    soffice = _find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) is not installed.")

    with tempfile.TemporaryDirectory() as tmpdir:
        profile_dir = os.path.join(tmpdir, "lo_profile")
        os.makedirs(profile_dir, exist_ok=True)
        profile_uri = pathlib.Path(profile_dir).as_uri()

        subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--convert-to", "pdf",
                "--outdir", tmpdir,
                pptx_path,
            ],
            check=True,
            timeout=120,
        )
        pdf_name = os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf"
        pdf_path = os.path.join(tmpdir, pdf_name)
        if not os.path.exists(pdf_path):
            pdfs = sorted(f for f in os.listdir(tmpdir) if f.lower().endswith(".pdf"))
            if not pdfs:
                raise RuntimeError(f"LibreOffice completed without producing a PDF for {pptx_path}.")
            pdf_path = os.path.join(tmpdir, pdfs[0])

        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            prefix = os.path.join(tmpdir, "page")
            subprocess.run(
                [pdftoppm, "-png", "-scale-to-x", str(width), "-scale-to-y", "-1", pdf_path, prefix],
                check=True,
                timeout=120,
            )
            raw_files = sorted(
                (f for f in os.listdir(tmpdir) if f.startswith("page-") and f.endswith(".png")),
                key=_numeric_key,
            )
            if not raw_files:
                raise RuntimeError("pdftoppm completed without generating PNG slide files.")
            for idx, fname in enumerate(raw_files, 1):
                shutil.move(os.path.join(tmpdir, fname), os.path.join(out_dir, f"slide_{idx:02d}.png"))
            print(f"[LibreOffice + pdftoppm] Exported {len(raw_files)} slides (width={width}, aspect preserved).")
            return len(raw_files)

        try:
            import pypdfium2 as pdfium  # noqa: WPS433
        except ImportError as exc:
            raise RuntimeError(
                "LibreOffice PDF rasterizer missing: install poppler (pdftoppm) or 'pip install pypdfium2'."
            ) from exc

        pdf = pdfium.PdfDocument(pdf_path)
        try:
            n_pages = len(pdf)
            if n_pages == 0:
                raise RuntimeError("LibreOffice produced an empty 0-page PDF.")
            for idx in range(n_pages):
                page = pdf[idx]
                try:
                    bitmap = page.render(scale=width / max(page.get_width(), 1.0))
                    try:
                        out_png = os.path.join(out_dir, f"slide_{idx + 1:02d}.png")
                        bitmap.to_pil().save(out_png, "PNG")
                    finally:
                        if hasattr(bitmap, "close"):
                            bitmap.close()
                finally:
                    if hasattr(page, "close"):
                        page.close()
            print(f"[LibreOffice + pypdfium2] Exported {n_pages} slides (width={width}, aspect preserved).")
            return n_pages
        finally:
            if hasattr(pdf, "close"):
                pdf.close()


def _build_contact_sheets(out_dir, count, grid_spec):
    m = re.match(r"^(\d+)x(\d+)$", grid_spec.strip().lower())
    if not m:
        raise ValueError(f"Invalid --contact-sheet grid '{grid_spec}', expected format like 2x2 or 3x2.")
    cols, rows = int(m.group(1)), int(m.group(2))
    per_sheet = cols * rows
    slides = [os.path.join(out_dir, f"slide_{i:02d}.png") for i in range(1, count + 1)]
    if not slides:
        return []

    with Image.open(slides[0]) as sample:
        sw, sh = sample.size
    tile_w = 820 if cols <= 2 else 620
    tile_h = int(round(tile_w * sh / max(sw, 1)))
    pad = 24
    header_h = 34

    canvas_w = cols * tile_w + (cols + 1) * pad
    canvas_h = rows * (tile_h + header_h) + (rows + 1) * pad

    font = ImageFont.load_default()
    for font_cand in (
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\segoeui.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ):
        if os.path.exists(font_cand):
            try:
                font = ImageFont.truetype(font_cand, 20)
                break
            except Exception:
                continue

    sheet_paths = []
    n_sheets = math.ceil(len(slides) / per_sheet)
    for s_i in range(n_sheets):
        sheet = Image.new("RGB", (canvas_w, canvas_h), (235, 232, 226))
        draw = ImageDraw.Draw(sheet)
        chunk = slides[s_i * per_sheet : (s_i + 1) * per_sheet]
        for idx_in_sheet, spath in enumerate(chunk):
            global_idx = s_i * per_sheet + idx_in_sheet + 1
            r_i, c_i = divmod(idx_in_sheet, cols)
            x0 = pad + c_i * (tile_w + pad)
            y0 = pad + r_i * (tile_h + header_h + pad)
            draw.text((x0 + 4, y0 + 4), f"Slide {global_idx:02d}", fill=(40, 40, 38), font=font)
            with Image.open(spath) as im:
                thumb = im.resize((tile_w, tile_h), Image.Resampling.LANCZOS)
                sheet.paste(thumb, (x0, y0 + header_h))
            draw.rectangle([x0 - 1, y0 + header_h - 1, x0 + tile_w, y0 + header_h + tile_h], outline=(180, 175, 165), width=2)
        out_sheet = os.path.join(out_dir, f"sheet_{s_i + 1:02d}.png")
        sheet.save(out_sheet, "PNG", optimize=True)
        sheet_paths.append(out_sheet)
    print(f"[Contact Sheets] Built {len(sheet_paths)} sheet(s) ({cols}x{rows} grid): {', '.join(os.path.basename(p) for p in sheet_paths)}")
    return sheet_paths


def _clean_old_exports(out_dir):
    for f in os.listdir(out_dir):
        low = f.lower()
        if low.endswith(".png") and (low.startswith("slide_") or low.startswith("slide-") or low.startswith("sheet_")):
            os.remove(os.path.join(out_dir, f))


def main():
    parser = argparse.ArgumentParser(description="Export PPTX slides to aspect-ratio-preserving PNGs & optional contact sheets.")
    parser.add_argument("pptx", help="Path to input .pptx file")
    parser.add_argument("out_dir", help="Directory to write slide_XX.png (and sheet_XX.png) previews")
    parser.add_argument("--width", type=int, default=1600, help="Export width in pixels; height preserves slide aspect ratio (default: 1600)")
    parser.add_argument("--contact-sheet", default=None, help="Optional contact sheet grid, e.g. 2x2 or 3x2")
    parser.add_argument("--renderer", default="auto", choices=["auto", "powerpoint", "wps", "libreoffice"],
                        help="Select renderer explicitly or auto-fallback (default: auto)")
    args = parser.parse_args()

    pptx_path = os.path.abspath(args.pptx)
    out_dir = os.path.abspath(args.out_dir)
    if not os.path.exists(pptx_path):
        print(f"ERROR: File not found: {pptx_path}", file=sys.stderr)
        sys.exit(1)

    os.makedirs(out_dir, exist_ok=True)
    _clean_old_exports(out_dir)

    runners = {
        "powerpoint": lambda: _export_via_com(["PowerPoint.Application"], "PowerPoint", pptx_path, out_dir, args.width),
        "wps": lambda: _export_via_com(["KWPP.Application", "kwpp.Application", "WPP.Application"], "WPS Office", pptx_path, out_dir, args.width),
        "libreoffice": lambda: _export_via_libreoffice(pptx_path, out_dir, args.width),
    }
    order = ["powerpoint", "wps", "libreoffice"] if args.renderer == "auto" else [args.renderer]

    count = 0
    errors = []
    for name in order:
        try:
            count = runners[name]()
            break
        except Exception as exc:
            errors.append(f"{name}: {exc}")
    else:
        print("ERROR: Slide export failed:\n  - " + "\n  - ".join(errors), file=sys.stderr)
        sys.exit(2)

    if args.contact_sheet:
        _build_contact_sheets(out_dir, count, args.contact_sheet)

    print("EXPORT_OK")


if __name__ == "__main__":
    main()
