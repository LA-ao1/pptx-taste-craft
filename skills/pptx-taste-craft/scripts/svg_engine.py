# -*- coding: utf-8 -*-
"""SVG-to-DrawingML engine for pptx-taste-craft.

Compiles restricted canonical SVGs and vtracer vector SVGs directly into
natively editable PowerPoint DrawingML vector shapes (`<a:custGeom>`) and
editable textboxes, with optional `<p:grpSp>` grouping for icons/diagrams.
"""

import math
import re
import xml.etree.ElementTree as ET

from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

EMU_PER_INCH = 914400

_CMD_RE = re.compile(
    r"([MmZzLlHhVvCcSsQqTtAa])|([-+]?(?:\d*\.\d+|\d+\.?)(?:[eE][-+]?\d+)?)"
)
_HEX_RE = re.compile(r"^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$")
_RGB_RE = re.compile(r"^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$", re.I)

_NAMED_COLORS = {
    "black": (0, 0, 0),
    "white": (255, 255, 255),
    "red": (255, 0, 0),
    "green": (0, 128, 0),
    "blue": (0, 0, 255),
    "gray": (128, 128, 128),
    "grey": (128, 128, 128),
    "yellow": (255, 255, 0),
    "orange": (255, 165, 0),
    "purple": (128, 0, 128),
    "navy": (0, 0, 128),
    "teal": (0, 128, 128),
}


def _parse_color(val):
    if not val:
        return None
    s = val.strip()
    if s.lower() in ("none", "transparent"):
        return None
    m = _HEX_RE.match(s)
    if m:
        h = m.group(1)
        if len(h) == 3:
            h = "".join(c * 2 for c in h)
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    m = _RGB_RE.match(s)
    if m:
        return RGBColor(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    if s.lower() in _NAMED_COLORS:
        r, g, b = _NAMED_COLORS[s.lower()]
        return RGBColor(r, g, b)
    return None


def _parse_style(el):
    props = {}
    for k in ("fill", "stroke", "stroke-width", "opacity", "fill-opacity",
              "font-size", "font-family", "font-weight", "text-anchor"):
        if k in el.attrib:
            props[k] = el.attrib[k]
    style = el.attrib.get("style", "")
    for item in style.split(";"):
        if ":" in item:
            k, v = item.split(":", 1)
            props[k.strip().lower()] = v.strip()
    return props


def _parse_transform(t_str):
    """Return 2D affine matrix (a, b, c, d, e, f) for x' = a*x + c*y + e, y' = b*x + d*y + f."""
    mat = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
    if not t_str:
        return mat

    def _mul(m1, m2):
        a1, b1, c1, d1, e1, f1 = m1
        a2, b2, c2, d2, e2, f2 = m2
        return (
            a1 * a2 + c1 * b2,
            b1 * a2 + d1 * b2,
            a1 * c2 + c1 * d2,
            b1 * c2 + d1 * d2,
            a1 * e2 + c1 * f2 + e1,
            b1 * e2 + d1 * f2 + f1,
        )

    for fn, args_str in re.findall(r"(translate|scale|rotate|matrix)\(([^)]+)\)", t_str):
        nums = [float(x) for x in re.split(r"[\s,]+", args_str.strip()) if x]
        if fn == "translate":
            tx = nums[0]
            ty = nums[1] if len(nums) > 1 else 0.0
            mat = _mul(mat, (1.0, 0.0, 0.0, 1.0, tx, ty))
        elif fn == "scale":
            sx = nums[0]
            sy = nums[1] if len(nums) > 1 else sx
            mat = _mul(mat, (sx, 0.0, 0.0, sy, 0.0, 0.0))
        elif fn == "rotate":
            ang = math.radians(nums[0])
            ca, sa = math.cos(ang), math.sin(ang)
            if len(nums) == 3:
                cx, cy = nums[1], nums[2]
                mat = _mul(mat, (1.0, 0.0, 0.0, 1.0, cx, cy))
                mat = _mul(mat, (ca, sa, -sa, ca, 0.0, 0.0))
                mat = _mul(mat, (1.0, 0.0, 0.0, 1.0, -cx, -cy))
            else:
                mat = _mul(mat, (ca, sa, -sa, ca, 0.0, 0.0))
        elif fn == "matrix" and len(nums) == 6:
            mat = _mul(mat, tuple(nums))
    return mat


def _apply_mat(mat, x, y):
    a, b, c, d, e, f = mat
    return (a * x + c * y + e, b * x + d * y + f)


def _mul_mat(m1, m2):
    a1, b1, c1, d1, e1, f1 = m1
    a2, b2, c2, d2, e2, f2 = m2
    return (
        a1 * a2 + c1 * b2,
        b1 * a2 + d1 * b2,
        a1 * c2 + c1 * d2,
        b1 * c2 + d1 * d2,
        a1 * e2 + c1 * f2 + e1,
        b1 * e2 + d1 * f2 + f1,
    )


def _arc_to_cubics(x1, y1, rx, ry, phi_deg, large_arc, sweep, x2, y2):
    """Convert SVG elliptical arc to a list of cubic Bezier (c1, c2, end) tuples."""
    if x1 == x2 and y1 == y2:
        return []
    if rx == 0 or ry == 0:
        return [((x1, y1), (x2, y2), (x2, y2))]
    rx, ry = abs(rx), abs(ry)
    phi = math.radians(phi_deg % 360.0)
    c_phi, s_phi = math.cos(phi), math.sin(phi)
    dx2, dy2 = (x1 - x2) / 2.0, (y1 - y2) / 2.0
    x1p = c_phi * dx2 + s_phi * dy2
    y1p = -s_phi * dx2 + c_phi * dy2

    lam = (x1p ** 2) / (rx ** 2) + (y1p ** 2) / (ry ** 2)
    if lam > 1.0:
        s = math.sqrt(lam)
        rx *= s
        ry *= s

    num = max(0.0, (rx * ry) ** 2 - (rx * y1p) ** 2 - (ry * x1p) ** 2)
    den = (rx * y1p) ** 2 + (ry * x1p) ** 2
    fac = math.sqrt(num / den) if den > 1e-12 else 0.0
    if large_arc == sweep:
        fac = -fac
    cxp = fac * rx * y1p / ry
    cyp = -fac * ry * x1p / rx

    cx = c_phi * cxp - s_phi * cyp + (x1 + x2) / 2.0
    cy = s_phi * cxp + c_phi * cyp + (y1 + y2) / 2.0

    def _vec_ang(ux, uy, vx, vy):
        dot = ux * vx + uy * vy
        n = math.hypot(ux, uy) * math.hypot(vx, vy)
        val = max(-1.0, min(1.0, dot / n)) if n > 1e-12 else 1.0
        ang = math.acos(val)
        return -ang if (ux * vy - uy * vx) < 0 else ang

    theta1 = _vec_ang(1.0, 0.0, (x1p - cxp) / rx, (y1p - cyp) / ry)
    dtheta = _vec_ang((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry)
    if not sweep and dtheta > 0:
        dtheta -= 2.0 * math.pi
    elif sweep and dtheta < 0:
        dtheta += 2.0 * math.pi

    segs = max(1, int(math.ceil(abs(dtheta) / (math.pi / 2.0))))
    dt = dtheta / segs
    cubics = []
    for i in range(segs):
        t1 = theta1 + i * dt
        t2 = t1 + dt
        alpha = 4.0 / 3.0 * math.tan(dt / 4.0)
        p1x, p1y = math.cos(t1), math.sin(t1)
        p2x, p2y = math.cos(t2), math.sin(t2)
        c1p = (p1x - alpha * p1y, p1y + alpha * p1x)
        c2p = (p2x + alpha * p2y, p2y - alpha * p2x)
        ep = (p2x, p2y)

        def _map(pt):
            px, py = pt[0] * rx, pt[1] * ry
            return (c_phi * px - s_phi * py + cx, s_phi * px + c_phi * py + cy)

        cubics.append((_map(c1p), _map(c2p), _map(ep)))
    return cubics


def _parse_svg_path(d_str):
    """Parse SVG `d` into list of subpaths, each a list of ('move'|'line'|'cubic'|'quad'|'close', pts)."""
    tokens = [m.group(0) for m in _CMD_RE.finditer(d_str or "")]
    subpaths = []
    cur = None
    cmd = None
    i = 0
    x, y = 0.0, 0.0
    sx, sy = 0.0, 0.0
    last_c2 = None
    last_q1 = None

    def _new_sub(px, py):
        nonlocal cur, sx, sy
        cur = [("move", [(px, py)])]
        subpaths.append(cur)
        sx, sy = px, py

    def _next_num():
        nonlocal i
        val = float(tokens[i])
        i += 1
        return val

    def _has_num():
        return i < len(tokens) and not tokens[i].isalpha()

    while i < len(tokens):
        if tokens[i].isalpha():
            cmd = tokens[i]
            i += 1
        elif cmd is None:
            i += 1
            continue

        if cmd in ("M", "m"):
            nx, ny = _next_num(), _next_num()
            if cmd == "m":
                nx += x
                ny += y
            x, y = nx, ny
            _new_sub(x, y)
            last_c2 = last_q1 = None
            cmd = "L" if cmd == "M" else "l"
        elif cmd in ("L", "l"):
            while _has_num():
                nx, ny = _next_num(), _next_num()
                if cmd == "l":
                    nx += x
                    ny += y
                if cur is None:
                    _new_sub(x, y)
                cur.append(("line", [(nx, ny)]))
                x, y = nx, ny
                last_c2 = last_q1 = None
        elif cmd in ("H", "h"):
            while _has_num():
                nx = _next_num()
                if cmd == "h":
                    nx += x
                if cur is None:
                    _new_sub(x, y)
                cur.append(("line", [(nx, y)]))
                x = nx
                last_c2 = last_q1 = None
        elif cmd in ("V", "v"):
            while _has_num():
                ny = _next_num()
                if cmd == "v":
                    ny += y
                if cur is None:
                    _new_sub(x, y)
                cur.append(("line", [(x, ny)]))
                y = ny
                last_c2 = last_q1 = None
        elif cmd in ("C", "c"):
            while _has_num():
                x1, y1, x2, y2, nx, ny = (_next_num() for _ in range(6))
                if cmd == "c":
                    x1, y1 = x1 + x, y1 + y
                    x2, y2 = x2 + x, y2 + y
                    nx, ny = nx + x, ny + y
                if cur is None:
                    _new_sub(x, y)
                cur.append(("cubic", [(x1, y1), (x2, y2), (nx, ny)]))
                last_c2 = (x2, y2)
                last_q1 = None
                x, y = nx, ny
        elif cmd in ("S", "s"):
            while _has_num():
                x2, y2, nx, ny = (_next_num() for _ in range(4))
                if cmd == "s":
                    x2, y2 = x2 + x, y2 + y
                    nx, ny = nx + x, ny + y
                x1, y1 = (2 * x - last_c2[0], 2 * y - last_c2[1]) if last_c2 else (x, y)
                if cur is None:
                    _new_sub(x, y)
                cur.append(("cubic", [(x1, y1), (x2, y2), (nx, ny)]))
                last_c2 = (x2, y2)
                last_q1 = None
                x, y = nx, ny
        elif cmd in ("Q", "q"):
            while _has_num():
                x1, y1, nx, ny = (_next_num() for _ in range(4))
                if cmd == "q":
                    x1, y1 = x1 + x, y1 + y
                    nx, ny = nx + x, ny + y
                if cur is None:
                    _new_sub(x, y)
                cur.append(("quad", [(x1, y1), (nx, ny)]))
                last_q1 = (x1, y1)
                last_c2 = None
                x, y = nx, ny
        elif cmd in ("T", "t"):
            while _has_num():
                nx, ny = _next_num(), _next_num()
                if cmd == "t":
                    nx += x
                    ny += y
                x1, y1 = (2 * x - last_q1[0], 2 * y - last_q1[1]) if last_q1 else (x, y)
                if cur is None:
                    _new_sub(x, y)
                cur.append(("quad", [(x1, y1), (nx, ny)]))
                last_q1 = (x1, y1)
                last_c2 = None
                x, y = nx, ny
        elif cmd in ("A", "a"):
            while _has_num():
                rx, ry, rot, la, sw, nx, ny = (_next_num() for _ in range(7))
                if cmd == "a":
                    nx += x
                    ny += y
                if cur is None:
                    _new_sub(x, y)
                for c1, c2, ep in _arc_to_cubics(x, y, rx, ry, rot, int(la), int(sw), nx, ny):
                    cur.append(("cubic", [c1, c2, ep]))
                last_c2 = last_q1 = None
                x, y = nx, ny
        elif cmd in ("Z", "z"):
            if cur is not None:
                cur.append(("close", []))
            x, y = sx, sy
            last_c2 = last_q1 = None
            cmd = None
        else:
            break
    return subpaths


def _shape_to_subpaths(el):
    tag = el.tag.split("}")[-1].lower()
    if tag == "path":
        return _parse_svg_path(el.attrib.get("d", ""))
    if tag == "rect":
        x = float(el.attrib.get("x", 0))
        y = float(el.attrib.get("y", 0))
        w = float(el.attrib.get("width", 0))
        h = float(el.attrib.get("height", 0))
        if w <= 0 or h <= 0:
            return []
        rx = min(float(el.attrib.get("rx", 0) or 0), w / 2)
        ry = min(float(el.attrib.get("ry", rx) or 0), h / 2)
        if rx > 0 or ry > 0:
            k = 0.5522847498
            cx, cy = rx * k, ry * k
            d = (
                f"M{x+rx},{y} L{x+w-rx},{y} "
                f"C{x+w-rx+cx},{y} {x+w},{y+ry-cy} {x+w},{y+ry} "
                f"L{x+w},{y+h-ry} "
                f"C{x+w},{y+h-ry+cy} {x+w-rx+cx},{y+h} {x+w-rx},{y+h} "
                f"L{x+rx},{y+h} "
                f"C{x+rx-cx},{y+h} {x},{y+h-ry+cy} {x},{y+h-ry} "
                f"L{x},{y+ry} "
                f"C{x},{y+ry-cy} {x+rx-cx},{y} {x+rx},{y} Z"
            )
            return _parse_svg_path(d)
        return [[("move", [(x, y)]), ("line", [(x + w, y)]),
                 ("line", [(x + w, y + h)]), ("line", [(x, y + h)]), ("close", [])]]
    if tag in ("circle", "ellipse"):
        cx = float(el.attrib.get("cx", 0))
        cy = float(el.attrib.get("cy", 0))
        if tag == "circle":
            rx = ry = float(el.attrib.get("r", 0))
        else:
            rx = float(el.attrib.get("rx", 0))
            ry = float(el.attrib.get("ry", 0))
        if rx <= 0 or ry <= 0:
            return []
        k = 0.5522847498
        ox, oy = rx * k, ry * k
        d = (
            f"M{cx},{cy-ry} "
            f"C{cx+ox},{cy-ry} {cx+rx},{cy-oy} {cx+rx},{cy} "
            f"C{cx+rx},{cy+oy} {cx+ox},{cy+ry} {cx},{cy+ry} "
            f"C{cx-ox},{cy+ry} {cx-rx},{cy+oy} {cx-rx},{cy} "
            f"C{cx-rx},{cy-oy} {cx-ox},{cy-ry} {cx},{cy-ry} Z"
        )
        return _parse_svg_path(d)
    if tag == "line":
        x1 = float(el.attrib.get("x1", 0))
        y1 = float(el.attrib.get("y1", 0))
        x2 = float(el.attrib.get("x2", 0))
        y2 = float(el.attrib.get("y2", 0))
        return [[("move", [(x1, y1)]), ("line", [(x2, y2)])]]
    if tag in ("polygon", "polyline"):
        nums = [float(v) for v in re.split(r"[\s,]+", el.attrib.get("points", "").strip()) if v]
        pts = [(nums[i], nums[i + 1]) for i in range(0, len(nums) - 1, 2)]
        if len(pts) < 2:
            return []
        sub = [("move", [pts[0]])] + [("line", [p]) for p in pts[1:]]
        if tag == "polygon":
            sub.append(("close", []))
        return [sub]
    return []


def _subpaths_bbox(subpaths, mat):
    xs, ys = [], []
    for sub in subpaths:
        for _, pts in sub:
            for px, py in pts:
                tx, ty = _apply_mat(mat, px, py)
                xs.append(tx)
                ys.append(ty)
    if not xs:
        return None
    return min(xs), min(ys), max(xs), max(ys)


def _add_custgeom_shape(parent_tree, shape_id, name, x_emu, y_emu, w_emu, h_emu,
                        subpaths, mat, fill_rgb, stroke_rgb, stroke_w_pt,
                        fill_alpha=1.0):
    sp = OxmlElement("p:sp")
    nv = OxmlElement("p:nvSpPr")
    cNvPr = OxmlElement("p:cNvPr")
    cNvPr.set("id", str(shape_id))
    cNvPr.set("name", name)
    nv.append(cNvPr)
    nv.append(OxmlElement("p:cNvSpPr"))
    nv.append(OxmlElement("p:nvPr"))
    sp.append(nv)

    spPr = OxmlElement("p:spPr")
    xfrm = OxmlElement("a:xfrm")
    off = OxmlElement("a:off")
    off.set("x", str(int(round(x_emu))))
    off.set("y", str(int(round(y_emu))))
    ext = OxmlElement("a:ext")
    ext.set("cx", str(max(1, int(round(w_emu)))))
    ext.set("cy", str(max(1, int(round(h_emu)))))
    xfrm.append(off)
    xfrm.append(ext)
    spPr.append(xfrm)

    cust = OxmlElement("a:custGeom")
    cust.append(OxmlElement("a:avLst"))
    cust.append(OxmlElement("a:gdLst"))
    cust.append(OxmlElement("a:ahLst"))
    cust.append(OxmlElement("a:cxnLst"))
    rect = OxmlElement("a:rect")
    rect.set("l", "l")
    rect.set("t", "t")
    rect.set("r", "r")
    rect.set("b", "b")
    cust.append(rect)

    path_w = max(1, int(round(w_emu)))
    path_h = max(1, int(round(h_emu)))
    pathLst = OxmlElement("a:pathLst")

    def _rel(px, py):
        tx, ty = _apply_mat(mat, px, py)
        rx = int(round(tx - x_emu))
        ry = int(round(ty - y_emu))
        return str(rx), str(ry)

    for sub in subpaths:
        apath = OxmlElement("a:path")
        apath.set("w", str(path_w))
        apath.set("h", str(path_h))
        for op, pts in sub:
            if op == "move":
                el = OxmlElement("a:moveTo")
                pt = OxmlElement("a:pt")
                pt.set("x", _rel(*pts[0])[0])
                pt.set("y", _rel(*pts[0])[1])
                el.append(pt)
                apath.append(el)
            elif op == "line":
                el = OxmlElement("a:lnTo")
                pt = OxmlElement("a:pt")
                pt.set("x", _rel(*pts[0])[0])
                pt.set("y", _rel(*pts[0])[1])
                el.append(pt)
                apath.append(el)
            elif op == "cubic":
                el = OxmlElement("a:cubicBezTo")
                for p in pts:
                    pt = OxmlElement("a:pt")
                    rx, ry = _rel(*p)
                    pt.set("x", rx)
                    pt.set("y", ry)
                    el.append(pt)
                apath.append(el)
            elif op == "quad":
                el = OxmlElement("a:quadBezTo")
                for p in pts:
                    pt = OxmlElement("a:pt")
                    rx, ry = _rel(*p)
                    pt.set("x", rx)
                    pt.set("y", ry)
                    el.append(pt)
                apath.append(el)
            elif op == "close":
                apath.append(OxmlElement("a:close"))
        pathLst.append(apath)

    cust.append(pathLst)
    spPr.append(cust)

    if fill_rgb is not None:
        sf = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", f"{fill_rgb[0]:02X}{fill_rgb[1]:02X}{fill_rgb[2]:02X}")
        if fill_alpha < 0.999:
            al = OxmlElement("a:alpha")
            al.set("val", str(max(0, min(100000, int(round(fill_alpha * 100000))))))
            clr.append(al)
        sf.append(clr)
        spPr.append(sf)
    else:
        spPr.append(OxmlElement("a:noFill"))

    ln = OxmlElement("a:ln")
    if stroke_rgb is not None and stroke_w_pt > 0:
        ln.set("w", str(int(round(stroke_w_pt * 12700))))
        sf = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", f"{stroke_rgb[0]:02X}{stroke_rgb[1]:02X}{stroke_rgb[2]:02X}")
        sf.append(clr)
        ln.append(sf)
    else:
        ln.append(OxmlElement("a:noFill"))
    spPr.append(ln)

    sp.append(spPr)
    sp.append(parse_xml(
        f'<p:txBody {nsdecls("p", "a")}><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>'
    ))
    parent_tree.append(sp)
    return sp


def _parse_viewbox(root):
    vb = root.attrib.get("viewBox")
    if vb:
        parts = [float(x) for x in re.split(r"[\s,]+", vb.strip()) if x]
        if len(parts) == 4:
            return tuple(parts)
    w = float(re.sub(r"[a-zA-Z%]+$", "", root.attrib.get("width", "100") or "100"))
    h = float(re.sub(r"[a-zA-Z%]+$", "", root.attrib.get("height", "100") or "100"))
    return (0.0, 0.0, w, h)


def render_svg_to_slide(slide, svg_source, l, t, w, h, preserve_aspect=True,
                        color_override=None, palette=None, group=False, alt_text=""):
    """Compile an SVG file path or XML string into native PowerPoint shapes on `slide`.

    Supports `<path>`, `<rect>`, `<circle>`, `<ellipse>`, `<line>`, `<polygon>`,
    `<polyline>`, `<g>` transforms, and `<text>` (mapped to editable textboxes).
    Returns the created shape(s) or group element.
    """
    if "<svg" in svg_source:
        root = ET.fromstring(svg_source)
    else:
        root = ET.parse(svg_source).getroot()

    vx, vy, vw, vh = _parse_viewbox(root)
    if vw <= 0 or vh <= 0:
        raise ValueError(f"Invalid SVG viewBox dimensions: {vw}x{vh}")

    target_l = l * EMU_PER_INCH
    target_t = t * EMU_PER_INCH
    target_w = w * EMU_PER_INCH
    target_h = h * EMU_PER_INCH

    if preserve_aspect:
        scale = min(target_w / vw, target_h / vh)
        ren_w = vw * scale
        ren_h = vh * scale
        off_x = target_l + (target_w - ren_w) / 2.0
        off_y = target_t + (target_h - ren_h) / 2.0
        sx = sy = scale
    else:
        sx = target_w / vw
        sy = target_h / vh
        off_x, off_y = target_l, target_t

    base_mat = (sx, 0.0, 0.0, sy, off_x - vx * sx, off_y - vy * sy)

    next_id = 1000 + len(slide.shapes) * 10
    created_shapes = []
    text_items = []

    if group:
        grp = OxmlElement("p:grpSp")
        nv = OxmlElement("p:nvGrpSpPr")
        cNvPr = OxmlElement("p:cNvPr")
        cNvPr.set("id", str(next_id))
        cNvPr.set("name", alt_text or "svg_group")
        if alt_text:
            cNvPr.set("descr", alt_text)
        next_id += 1
        nv.append(cNvPr)
        nv.append(OxmlElement("p:cNvGrpSpPr"))
        nv.append(OxmlElement("p:nvPr"))
        grp.append(nv)

        grpSpPr = OxmlElement("p:grpSpPr")
        xfrm = OxmlElement("a:xfrm")
        for tag, x, y in (("a:off", target_l, target_t), ("a:chOff", target_l, target_t)):
            el = OxmlElement(tag)
            el.set("x", str(int(round(x))))
            el.set("y", str(int(round(y))))
            xfrm.append(el)
        for tag, cx, cy in (("a:ext", target_w, target_h), ("a:chExt", target_w, target_h)):
            el = OxmlElement(tag)
            el.set("cx", str(max(1, int(round(cx)))))
            el.set("cy", str(max(1, int(round(cy)))))
            xfrm.append(el)
        grpSpPr.append(xfrm)
        grp.append(grpSpPr)
        target_tree = grp
    else:
        target_tree = slide.shapes._spTree

    def _walk(node, cur_mat, cur_props):
        nonlocal next_id
        tag = node.tag.split("}")[-1].lower()
        mat = _mul_mat(cur_mat, _parse_transform(node.attrib.get("transform", "")))
        props = dict(cur_props)
        props.update(_parse_style(node))

        if tag in ("g", "svg"):
            for child in node:
                _walk(child, mat, props)
            return

        if tag == "text":
            txt = "".join(node.itertext()).strip()
            if txt:
                tx = float(node.attrib.get("x", 0) or 0)
                ty = float(node.attrib.get("y", 0) or 0)
                px_emu, py_emu = _apply_mat(mat, tx, ty)
                text_items.append((txt, px_emu, py_emu, props, mat))
            return

        subpaths = _shape_to_subpaths(node)
        if not subpaths:
            return
        bbox = _subpaths_bbox(subpaths, mat)
        if bbox is None:
            return
        x0, y0, x1, y1 = bbox
        bw, bh = max(1.0, x1 - x0), max(1.0, y1 - y0)

        fill_raw = props.get("fill", "#000000")
        fill_rgb = _parse_color(fill_raw)
        stroke_rgb = _parse_color(props.get("stroke", "none"))
        if color_override is not None:
            if fill_rgb is not None:
                fill_rgb = color_override
            if stroke_rgb is not None:
                stroke_rgb = color_override

        if fill_rgb is None and stroke_rgb is None:
            return

        sw_raw = props.get("stroke-width", "1")
        try:
            sw_px = float(re.sub(r"[a-zA-Z%]+$", "", str(sw_raw)))
        except ValueError:
            sw_px = 1.0
        sw_pt = (sw_px * sx / EMU_PER_INCH) * 72.0 if stroke_rgb is not None else 0.0

        alpha = 1.0
        for ak in ("fill-opacity", "opacity"):
            if ak in props:
                try:
                    alpha *= float(props[ak])
                except ValueError:
                    pass

        sp = _add_custgeom_shape(
            target_tree, next_id, alt_text or f"svg_{tag}_{next_id}",
            x0, y0, bw, bh, subpaths, mat, fill_rgb, stroke_rgb, sw_pt, fill_alpha=alpha
        )
        next_id += 1
        created_shapes.append(sp)

    _walk(root, base_mat, {})

    if group and created_shapes:
        slide.shapes._spTree.append(grp)

    for txt, px_emu, py_emu, props, mat in text_items:
        fs_raw = props.get("font-size", "14")
        try:
            fs_svg = float(re.sub(r"[a-zA-Z%]+$", "", str(fs_raw)))
        except ValueError:
            fs_svg = 14.0
        pt_size = max(8.0, (fs_svg * sy / EMU_PER_INCH) * 72.0)
        est_w = max(0.8, len(txt) * (pt_size / 72.0) * 1.15)
        est_h = max(0.3, (pt_size / 72.0) * 1.45)

        anchor = props.get("text-anchor", "start").lower()
        bx_in = px_emu / EMU_PER_INCH
        if anchor == "middle":
            bx_in -= est_w / 2.0
        elif anchor == "end":
            bx_in -= est_w
        by_in = max(0.0, (py_emu / EMU_PER_INCH) - (pt_size / 72.0) * 0.95)

        tb = slide.shapes.add_textbox(Inches(bx_in), Inches(by_in), Inches(est_w), Inches(est_h))
        tf = tb.text_frame
        tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = (
            PP_ALIGN.CENTER if anchor == "middle"
            else PP_ALIGN.RIGHT if anchor == "end"
            else PP_ALIGN.LEFT
        )
        run = p.add_run()
        run.text = txt
        run.font.size = Pt(pt_size)
        if palette is not None:
            run.font.name = palette.font_body
        fg = _parse_color(props.get("fill", "#1A1A1A")) or RGBColor(26, 26, 26)
        run.font.color.rgb = fg
        if str(props.get("font-weight", "")).lower() in ("bold", "700", "800"):
            run.font.bold = True
        created_shapes.append(tb)

    return grp if group else created_shapes
