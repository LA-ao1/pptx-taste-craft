# -*- coding: utf-8 -*-
"""
Pre-flight environment checker for pptx-taste-craft (v4.0).
Verifies:
  1. Required Python packages + auto-discovers a complete Python interpreter if current one lacks packages
  2. True COM LocalServer32 host behind PowerPoint.Application & KWPP.Application (detects WPS COM hijack)
  3. Recommended fonts with portability class & Matplotlib static/VF safety
  4. Built-in WCAG 4.5:1 palette contrast self-check across all 6 palettes
"""
import glob
import importlib
import importlib.util
import os
import platform
import shutil
import subprocess
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)


def _probe_alternate_pythons(missing_pkgs):
    """Search common Windows/POSIX Python installs for an interpreter that has all missing packages."""
    candidates = []
    seen = {os.path.normcase(os.path.abspath(sys.executable))}

    def _add(p):
        if not p:
            return
        p = p.strip().strip('"')
        if os.path.isfile(p):
            norm = os.path.normcase(os.path.abspath(p))
            if norm not in seen and "windowsapps" not in norm:
                seen.add(norm)
                candidates.append(p)

    if platform.system() == "Windows":
        try:
            res = subprocess.run(["py", "-0p"], capture_output=True, text=True, timeout=5)
            for line in res.stdout.splitlines():
                parts = line.strip().split()
                if parts and parts[-1].lower().endswith("python.exe"):
                    _add(parts[-1])
        except Exception:
            pass
        try:
            res = subprocess.run(["where", "python"], capture_output=True, text=True, timeout=5)
            for line in res.stdout.splitlines():
                _add(line)
        except Exception:
            pass
        local_app = os.environ.get("LOCALAPPDATA", "")
        for pat in [
            os.path.join(local_app, r"Programs\Python\Python*\python.exe"),
            r"C:\Python*\python.exe",
            r"C:\Program Files\Python*\python.exe",
        ]:
            for hit in sorted(glob.glob(pat), reverse=True):
                _add(hit)
    else:
        for cmd in ("python3", "python"):
            _add(shutil.which(cmd))

    check_code = "import " + ", ".join(missing_pkgs)
    for py_exe in candidates:
        try:
            r = subprocess.run([py_exe, "-c", check_code], capture_output=True, timeout=5)
            if r.returncode == 0:
                return py_exe
        except Exception:
            continue
    return None


def check_packages():
    pkgs = ["pptx", "PIL", "matplotlib", "numpy", "lxml"]
    if platform.system() == "Windows":
        pkgs.append("win32com")
    print("=== Python Packages ===")
    missing = []
    for pkg in pkgs:
        try:
            importlib.import_module(pkg)
            status = "OK"
        except Exception:
            status = "MISSING"
            missing.append(pkg)
        print(f"  {pkg:<12}: {status}")
    if missing:
        alt = _probe_alternate_pythons(missing)
        if alt:
            print(f"  [HINT] Current interpreter lacks ({', '.join(missing)}). Ready interpreter found:")
            print(f"         {alt}")
        else:
            print(f"  [HINT] Install missing packages into {sys.executable}: pip install python-pptx pillow matplotlib numpy pywin32")


def _resolve_com_server(progid):
    """Return (clsid, local_server_cmd) for a Windows COM ProgID, or (None, None)."""
    if platform.system() != "Windows":
        return None, None
    try:
        import winreg  # noqa: WPS433

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, f"{progid}\\CLSID") as k:
            clsid, _ = winreg.QueryValueEx(k, "")
        for sub in (f"CLSID\\{clsid}\\LocalServer32", f"WOW6432Node\\CLSID\\{clsid}\\LocalServer32"):
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, sub) as sk:
                    srv, _ = winreg.QueryValueEx(sk, "")
                    return clsid, srv
            except OSError:
                continue
        return clsid, None
    except OSError:
        return None, None


def _classify_server(cmd):
    if not cmd:
        return "none"
    low = cmd.lower()
    if "powerpnt.exe" in low:
        return "microsoft_powerpoint"
    if "wpp.exe" in low or "wps.exe" in low or "kingsoft" in low or "wpsoff" in low:
        return "wps"
    return "other"


def check_renderers():
    print("\n=== Slide-to-PNG Renderers (True COM LocalServer32 Inspection) ===")
    found_any = False

    if platform.system() == "Windows":
        ppt_exe = None
        for pattern in [
            r"C:\Program Files\Microsoft Office\root\Office*\POWERPNT.EXE",
            r"C:\Program Files (x86)\Microsoft Office\root\Office*\POWERPNT.EXE",
            r"C:\Program Files\Microsoft Office\Office*\POWERPNT.EXE",
            r"C:\Program Files (x86)\Microsoft Office\Office*\POWERPNT.EXE",
        ]:
            hits = glob.glob(pattern)
            if hits:
                ppt_exe = hits[0]
                break

        ppt_clsid, ppt_srv = _resolve_com_server("PowerPoint.Application")
        wps_clsid, wps_srv = _resolve_com_server("KWPP.Application")
        if not wps_srv:
            wps_clsid, wps_srv = _resolve_com_server("kwpp.Application")

        ppt_kind = _classify_server(ppt_srv)
        wps_kind = _classify_server(wps_srv)

        print(f"  PowerPoint.Application : {ppt_srv or 'NOT REGISTERED'} [host={ppt_kind}]")
        if ppt_exe and ppt_kind != "microsoft_powerpoint":
            print(f"    (Note: POWERPNT.EXE exists on disk at {ppt_exe}, but COM is NOT bound to it.)")
        print(f"  KWPP.Application       : {wps_srv or 'NOT REGISTERED'} [host={wps_kind}]")

        active_engines = {k for k in (ppt_kind, wps_kind) if k != "none"}
        if active_engines:
            found_any = True
        if ppt_kind == "wps":
            print("  [WARN] PowerPoint.Application COM is hijacked by WPS (wpp.exe).")
            print("         --renderer powerpoint and --renderer wps invoke the SAME WPS engine;")
            print("         dual-engine PowerPoint vs WPS cross-verification is NOT available on this host.")
        elif len(active_engines) >= 2:
            print("  [OK] Distinct COM engines available for cross-engine verification.")

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice and platform.system() == "Windows":
        for p in [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]:
            if os.path.exists(p):
                soffice = p
                break
    if soffice:
        pdftoppm = shutil.which("pdftoppm")
        has_pdfium = importlib.util.find_spec("pypdfium2") is not None
        rast = "pdftoppm" if pdftoppm else ("pypdfium2" if has_pdfium else "MISSING pdftoppm/pypdfium2")
        print(f"  LibreOffice            : OK ({soffice}; rasterizer={rast})")
        found_any = True
    else:
        print("  LibreOffice            : NOT FOUND (LO fallback branch untested on this host)")

    if not found_any:
        print("  WARNING: No renderer found. Install PowerPoint, WPS Office, or LibreOffice for PNG visual QA.")


def _scan_font_files():
    dirs = []
    if platform.system() == "Windows":
        dirs.append(r"C:\Windows\Fonts")
        local_app = os.environ.get("LOCALAPPDATA", "")
        if local_app:
            dirs.append(os.path.join(local_app, r"Microsoft\Windows\Fonts"))
    elif platform.system() == "Darwin":
        dirs.extend(["/System/Library/Fonts", "/Library/Fonts", os.path.expanduser("~/Library/Fonts")])
    else:
        dirs.extend(["/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.local/share/fonts")])

    files = {}
    for d in dirs:
        if not os.path.isdir(d):
            continue
        for root, _, fnames in os.walk(d):
            for fn in fnames:
                if fn.lower().endswith((".ttf", ".ttc", ".otf")):
                    files.setdefault(fn.lower(), os.path.join(root, fn))
    return files


def check_fonts():
    print("\n=== Recommended Fonts (Portability & Matplotlib Safety) ===")
    font_map = _scan_font_files()

    specs = [
        ("微软雅黑 Regular",       "OS built-in",       ["msyh.ttc", "msyh.ttf"]),
        ("微软雅黑 Bold",          "OS built-in",       ["msyhbd.ttc", "msyhbd.ttf"]),
        ("楷体 (KaiTi)",           "OS built-in",       ["simkai.ttf"]),
        ("仿宋 (FangSong)",        "OS built-in",       ["simfang.ttf"]),
        ("黑体 (SimHei)",          "OS built-in",       ["simhei.ttf"]),
        ("Georgia",               "OS built-in",       ["georgia.ttf", "georgiab.ttf"]),
        ("Segoe UI",              "OS built-in",       ["segoeui.ttf", "segoeuib.ttf"]),
        ("Cambria",               "OS built-in",       ["cambria.ttc", "cambriab.ttf"]),
        ("华文中宋 (STZhongsong)", "Office-bundled*",   ["stzhongs.ttf"]),
        ("Noto Serif SC",         "Local/embed*",      ["notoserifsc-semibold.otf", "notoserifsc-regular.otf", "notoserifsc-vf.ttf"]),
        ("Noto Sans SC",          "Local/embed*",      ["notosanssc-regular.otf", "notosanssc-medium.otf", "notosanssc-vf.ttf"]),
        ("方正兰亭黑 (FZLTH)",     "Local/embed*",      ["fzlthproglobal-demibold.ttf", "fzlthproglobal-extrabold.ttf", "fzlthjw.ttf"]),
    ]

    for label, port_tag, candidates in specs:
        matched_paths = []
        for cand in candidates:
            if cand in font_map:
                matched_paths.append(font_map[cand])
            else:
                stem = os.path.splitext(cand)[0]
                for k, v in font_map.items():
                    if k.startswith(stem) and v not in matched_paths:
                        matched_paths.append(v)

        if not matched_paths:
            print(f"  {label:<24}: MISSING ({port_tag})")
            continue

        chosen = matched_paths[0]
        is_vf = "-vf." in os.path.basename(chosen).lower()
        mpl_note = "Matplotlib: AVOID (VF->weight100)" if is_vf else "Matplotlib: OK"
        print(f"  {label:<24}: {port_tag:<15} | {mpl_note:<32} | {chosen}")
    print("  * Non-OS fonts: advise embedding fonts in PowerPoint or exporting companion PDF when sharing.")


def check_palettes():
    print("\n=== Design-System WCAG Contrast Check (>= 4.5:1) ===")
    try:
        import slide_kit as sk  # noqa: WPS433

        fails = sk.verify_all_palettes()
        if not fails:
            print(f"  ALL {len(sk.PALETTES)} palettes PASSED WCAG AA (>= {sk.TOKENS['wcag_body_min']}:1).")
        else:
            for pname, fg, bg, r in fails:
                print(f"  [FAIL] {pname}: {fg}/{bg} = {r:.2f} < {sk.TOKENS['wcag_body_min']}")
    except Exception as exc:
        print(f"  Skipped palette check: {exc}")


if __name__ == "__main__":
    print(f"Python: {sys.version.split()[0]} ({platform.system()}) | pptx-taste-craft v4.0")
    print(f"Interpreter: {sys.executable}")
    check_packages()
    check_renderers()
    check_fonts()
    check_palettes()
