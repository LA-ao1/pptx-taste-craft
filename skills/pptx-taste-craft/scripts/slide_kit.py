# -*- coding: utf-8 -*-
"""
Primitive drawing toolkit for pptx-taste-craft (v4.4).

There is no layout catalog. This module gives you the pieces — you compose every
page yourself, driven by the content and the deck's design brief.

Single source of truth for:
  - TOKENS (canvas, safe margins, type floors, whitespace targets, WCAG minimums)
  - 6 WCAG AA (>=4.5:1) verified palettes with separated decorative `accent` & text `accent_text`
  - CJK + Latin dual font binding (<a:ea>/<a:latin>) & PowerPoint Theme XML majorFont/minorFont injection
  - Native Title placeholder support (Outline View / screen readers), Alt Text, and native charts
  - Page lifecycle: new_presentation -> add_slide -> set_page_title -> draw primitives -> add_notes
"""
from dataclasses import dataclass
import io
import math
import warnings
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


# === Single Source of Truth Tokens (mirrored by lint_pptx.py & docs) ===
TOKENS = {
    "version": "4.4",
    "slide_width_in": 13.333,
    "slide_height_in": 7.5,
    "text_safe_margin_x_in": 0.55,
    "text_safe_margin_top_in": 0.30,
    "text_safe_margin_bottom_in": 7.35,
    "wcag_body_min": 4.5,
    "wcag_large_min": 3.0,
    "container_styles": ("rule", "open", "tint", "boxed"),
    "default_container_style": "rule",
    "box_budget": {
        "max_boxes_per_slide": 6,          # Warn only on extreme single-slide box clutter (e.g. nested boxes)
        "heavy_slide_min_boxes": 3,        # A slide with >=3 rectangular containers counts as card-heavy
        "max_heavy_slide_ratio": 0.50,     # For decks >=4 slides, <=50% should be card-heavy
        "max_consecutive_heavy_slides": 2, # Warn when >=3 consecutive slides are card-heavy
    },
    "modes": {
        "reading": {
            "body_min_pt": 10.0,
            "body_rec_pt": (10.5, 13.5),
            "caption_min_pt": 9.0,
            "line_spacing": (1.22, 1.48),
            "max_bullets": 5,
        },
        "presenting": {
            "body_min_pt": 16.0,
            "body_rec_pt": (16.0, 20.0),
            "caption_min_pt": 12.0,
            "line_spacing": (1.28, 1.50),
            "max_bullets": 3,
        },
    },
}


def _rgb(hex_str):
    s = hex_str.strip().lstrip("#")
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def _mix_rgb(a, b, t):
    """Linear RGB blend; t=0 -> a, t=1 -> b. Used to derive dark-mode hairlines."""
    return RGBColor(round(a[0] + (b[0] - a[0]) * t),
                    round(a[1] + (b[1] - a[1]) * t),
                    round(a[2] + (b[2] - a[2]) * t))


def rgb_to_hex(col):
    return f"#{col[0]:02x}{col[1]:02x}{col[2]:02x}"


def relative_luminance(col):
    def _ch(v):
        x = v / 255.0
        return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4

    return 0.2126 * _ch(col[0]) + 0.7152 * _ch(col[1]) + 0.0722 * _ch(col[2])


def contrast_ratio(fg, bg):
    la, lb = relative_luminance(fg), relative_luminance(bg)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


@dataclass(frozen=True)
class Palette:
    name: str
    canvas_hex: str
    dark_bg_hex: str
    closing_bg_hex: str
    canvas: RGBColor
    card: RGBColor
    tint: RGBColor
    dark_bg: RGBColor
    dark_card: RGBColor
    closing_bg: RGBColor
    primary: RGBColor        # High-contrast primary (>=4.5:1 on canvas/primary_bg)
    primary_bg: RGBColor
    accent: RGBColor         # Decorative accent (hairlines, bars, seal fill)
    accent_text: RGBColor    # High-contrast accent text (>=4.5:1 on canvas/accent_bg/tint)
    accent_bg: RGBColor
    ink_dark: RGBColor
    ink_body: RGBColor
    ink_muted: RGBColor      # High-contrast muted ink (>=4.5:1 on canvas/card/tint)
    hairline: RGBColor
    cream_light: RGBColor
    cream_muted: RGBColor
    gold: RGBColor
    font_display: str = "华文中宋"
    font_body: str = "微软雅黑"
    font_quote: str = "楷体"
    font_latin_display: str = "Georgia"
    font_latin_body: str = "Segoe UI"
    font_num: str = "Georgia"


# All 6 palettes verified >= 4.5:1 WCAG AA across every text/background pairing
PALETTES = {
    "chinese_editorial": Palette(
        name="chinese_editorial",
        canvas_hex="#F7F3EB", dark_bg_hex="#16222A", closing_bg_hex="#1D2D27",
        canvas=_rgb("#F7F3EB"), card=_rgb("#FDFBF7"), tint=_rgb("#F0E9DC"),
        dark_bg=_rgb("#16222A"), dark_card=_rgb("#1E2E38"), closing_bg=_rgb("#1D2D27"),
        primary=_rgb("#2A6351"), primary_bg=_rgb("#EAF2EE"),
        accent=_rgb("#B83B2A"), accent_text=_rgb("#9A2D1F"), accent_bg=_rgb("#F8ECE8"),
        ink_dark=_rgb("#232321"), ink_body=_rgb("#3F3E39"), ink_muted=_rgb("#59564E"),
        hairline=_rgb("#D8CFC0"), cream_light=_rgb("#F5F0E6"), cream_muted=_rgb("#BCC9D0"),
        gold=_rgb("#E2B86B"),
        font_display="华文中宋", font_body="微软雅黑", font_quote="楷体",
        font_latin_display="Georgia", font_latin_body="Segoe UI", font_num="Georgia",
    ),
    "swiss_minimal": Palette(
        name="swiss_minimal",
        canvas_hex="#F4F3EF", dark_bg_hex="#14171A", closing_bg_hex="#14171A",
        canvas=_rgb("#F4F3EF"), card=_rgb("#FFFFFF"), tint=_rgb("#EAE8E1"),
        dark_bg=_rgb("#14171A"), dark_card=_rgb("#1F2429"), closing_bg=_rgb("#14171A"),
        primary=_rgb("#1F3A5F"), primary_bg=_rgb("#E8EEF5"),
        accent=_rgb("#C94134"), accent_text=_rgb("#A62B20"), accent_bg=_rgb("#FAECEB"),
        ink_dark=_rgb("#181A1C"), ink_body=_rgb("#3D4247"), ink_muted=_rgb("#555A60"),
        hairline=_rgb("#D6D3CB"), cream_light=_rgb("#F4F3EF"), cream_muted=_rgb("#B7BFC7"),
        gold=_rgb("#E0B25B"),
        font_display="微软雅黑", font_body="微软雅黑", font_quote="仿宋",
        font_latin_display="Segoe UI", font_latin_body="Segoe UI", font_num="Georgia",
    ),
    "executive_slate": Palette(
        name="executive_slate",
        canvas_hex="#F3F5F7", dark_bg_hex="#182433", closing_bg_hex="#14202E",
        canvas=_rgb("#F3F5F7"), card=_rgb("#FFFFFF"), tint=_rgb("#E8EDF2"),
        dark_bg=_rgb("#182433"), dark_card=_rgb("#223246"), closing_bg=_rgb("#14202E"),
        primary=_rgb("#22486B"), primary_bg=_rgb("#E9F0F6"),
        accent=_rgb("#C28326"), accent_text=_rgb("#84550E"), accent_bg=_rgb("#F8F1E4"),
        ink_dark=_rgb("#1A222B"), ink_body=_rgb("#3D4752"), ink_muted=_rgb("#515C68"),
        hairline=_rgb("#D2DAE2"), cream_light=_rgb("#F3F5F7"), cream_muted=_rgb("#B6C4D2"),
        gold=_rgb("#E2B86B"),
        font_display="微软雅黑", font_body="微软雅黑", font_quote="楷体",
        font_latin_display="Segoe UI", font_latin_body="Segoe UI", font_num="Georgia",
    ),
    "academic_editorial": Palette(
        name="academic_editorial",
        canvas_hex="#F7F6F2", dark_bg_hex="#1B2631", closing_bg_hex="#18222C",
        canvas=_rgb("#F7F6F2"), card=_rgb("#FFFFFF"), tint=_rgb("#EDEBE3"),
        dark_bg=_rgb("#1B2631"), dark_card=_rgb("#253443"), closing_bg=_rgb("#18222C"),
        primary=_rgb("#285268"), primary_bg=_rgb("#EBF1F5"),
        accent=_rgb("#B05635"), accent_text=_rgb("#913F21"), accent_bg=_rgb("#F7ECE7"),
        ink_dark=_rgb("#1E2124"), ink_body=_rgb("#40454B"), ink_muted=_rgb("#575C63"),
        hairline=_rgb("#D8D5CC"), cream_light=_rgb("#F7F6F2"), cream_muted=_rgb("#BAC6D1"),
        gold=_rgb("#DFB668"),
        font_display="华文中宋", font_body="微软雅黑", font_quote="楷体",
        font_latin_display="Cambria", font_latin_body="Segoe UI", font_num="Cambria",
    ),
    "modern_charcoal": Palette(
        name="modern_charcoal",
        canvas_hex="#F5F6F8", dark_bg_hex="#11161D", closing_bg_hex="#11161D",
        canvas=_rgb("#F5F6F8"), card=_rgb("#FFFFFF"), tint=_rgb("#EBEEF2"),
        dark_bg=_rgb("#11161D"), dark_card=_rgb("#1B232E"), closing_bg=_rgb("#11161D"),
        primary=_rgb("#0C5E69"), primary_bg=_rgb("#E6F3F5"),
        accent=_rgb("#CE6039"), accent_text=_rgb("#9D3F1E"), accent_bg=_rgb("#FAEEEA"),
        ink_dark=_rgb("#161B22"), ink_body=_rgb("#3D454F"), ink_muted=_rgb("#525B66"),
        hairline=_rgb("#D4DAE1"), cream_light=_rgb("#F5F6F8"), cream_muted=_rgb("#B4BECA"),
        gold=_rgb("#E3BA6E"),
        font_display="微软雅黑", font_body="微软雅黑", font_quote="微软雅黑",
        font_latin_display="Segoe UI", font_latin_body="Segoe UI", font_num="Segoe UI",
    ),
    "forest_stone": Palette(
        name="forest_stone",
        canvas_hex="#F4F5F0", dark_bg_hex="#1B2A23", closing_bg_hex="#16241E",
        canvas=_rgb("#F4F5F0"), card=_rgb("#FCFDFB"), tint=_rgb("#EAECE4"),
        dark_bg=_rgb("#1B2A23"), dark_card=_rgb("#24382F"), closing_bg=_rgb("#16241E"),
        primary=_rgb("#285742"), primary_bg=_rgb("#E9F2ED"),
        accent=_rgb("#B3752F"), accent_text=_rgb("#835215"), accent_bg=_rgb("#F7EFE3"),
        ink_dark=_rgb("#1F2421"), ink_body=_rgb("#404843"), ink_muted=_rgb("#555D58"),
        hairline=_rgb("#D5D9CE"), cream_light=_rgb("#F4F5F0"), cream_muted=_rgb("#B7C6BD"),
        gold=_rgb("#E0B86C"),
        font_display="华文中宋", font_body="微软雅黑", font_quote="楷体",
        font_latin_display="Georgia", font_latin_body="Segoe UI", font_num="Georgia",
    ),
}

# Verified high-contrast secondary semantic colors (for multi-category slides like 4-season/4-quadrant)
SEMANTIC_PAIRS = [
    (_rgb("#2A6351"), _rgb("#EAF2EE")),  # Jade / Spring
    (_rgb("#9A2D1F"), _rgb("#F8ECE8")),  # Vermilion / Summer
    (_rgb("#84550E"), _rgb("#F8F1E4")),  # Ochre / Autumn
    (_rgb("#22486B"), _rgb("#E9F0F6")),  # Slate / Winter
]


def get_palette(name="chinese_editorial"):
    if name not in PALETTES:
        raise KeyError(f"Unknown palette '{name}'. Available: {', '.join(PALETTES)}")
    return PALETTES[name]


def verify_all_palettes():
    """Return list of WCAG contrast failures (<4.5:1) across all 6 palettes and SEMANTIC_PAIRS."""
    pairs = [
        ("ink_dark", "canvas"), ("ink_dark", "card"), ("ink_dark", "tint"),
        ("ink_dark", "primary_bg"), ("ink_dark", "accent_bg"),
        ("ink_muted", "canvas"), ("ink_muted", "card"), ("ink_muted", "tint"),
        ("ink_body", "canvas"), ("ink_body", "card"), ("ink_body", "tint"),
        ("primary", "canvas"), ("primary", "primary_bg"), ("primary", "tint"),
        ("accent_text", "canvas"), ("accent_text", "accent_bg"), ("accent_text", "tint"),
        ("cream_light", "primary"), ("canvas", "primary"),
        ("canvas", "accent_text"), ("cream_light", "accent_text"),
        ("cream_light", "dark_bg"), ("cream_muted", "dark_bg"), ("cream_muted", "dark_card"),
        ("gold", "dark_bg"), ("cream_light", "closing_bg"),
    ]
    failures = []
    for pname, pal in PALETTES.items():
        for fg_k, bg_k in pairs:
            r = contrast_ratio(getattr(pal, fg_k), getattr(pal, bg_k))
            if r < TOKENS["wcag_body_min"]:
                failures.append((pname, fg_k, bg_k, r))
        for idx, (sem_fg, sem_bg) in enumerate(SEMANTIC_PAIRS):
            for bg_k in ("canvas", "card", "tint"):
                r = contrast_ratio(sem_fg, getattr(pal, bg_k))
                if r < TOKENS["wcag_body_min"]:
                    failures.append((pname, f"SEMANTIC_PAIRS[{idx}].fg", bg_k, r))
            r_own = contrast_ratio(sem_fg, sem_bg)
            if r_own < TOKENS["wcag_body_min"]:
                failures.append((pname, f"SEMANTIC_PAIRS[{idx}].fg", f"SEMANTIC_PAIRS[{idx}].bg", r_own))
            r_inv = contrast_ratio(pal.canvas, sem_fg)
            if r_inv < TOKENS["wcag_body_min"]:
                failures.append((pname, "canvas", f"SEMANTIC_PAIRS[{idx}].fg", r_inv))
    return failures


# === Presentation Creation & Theme Font Injection ===
def apply_theme_fonts(prs, palette):
    """Rewrite Theme XML majorFont & minorFont (latin + ea) so user edits inherit design fonts."""
    try:
        from lxml import etree  # noqa: WPS433

        master = prs.slide_masters[0]
        theme_part = None
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                theme_part = rel.target_part
                break
        if theme_part is None:
            return
        root = etree.fromstring(theme_part.blob)
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        font_scheme = root.find(".//a:fontScheme", ns)
        if font_scheme is None:
            return

        for tag, latin_f, ea_f in [
            ("a:majorFont", palette.font_latin_display, palette.font_display),
            ("a:minorFont", palette.font_latin_body, palette.font_body),
        ]:
            node = font_scheme.find(tag, ns)
            if node is None:
                continue
            lat = node.find("a:latin", ns)
            if lat is not None:
                lat.set("typeface", latin_f)
            ea = node.find("a:ea", ns)
            if ea is not None:
                ea.set("typeface", ea_f)
            # Also update Hans script entry if present so Office CJK defaults use our EA font
            for sc in node.findall("a:font", ns):
                if sc.get("script") in ("Hans", "Hant"):
                    sc.set("typeface", ea_f)

        theme_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    except Exception:
        pass


def _resolve_mode(slide, mode=None):
    eff = mode or getattr(slide, "_taste_mode", None) or "reading"
    if eff not in TOKENS["modes"]:
        raise ValueError(f"Unknown mode '{eff}'. Expected one of: {', '.join(TOKENS['modes'])}.")
    return eff


def _resolve_container_style(slide, container_style=None):
    eff = container_style or getattr(slide, "_taste_container_style", None) or TOKENS["default_container_style"]
    if eff not in TOKENS["container_styles"]:
        raise ValueError(
            f"Unknown container_style '{eff}'. Expected one of: {', '.join(TOKENS['container_styles'])}."
        )
    return eff


def new_presentation(palette=None, mode="reading", container_style="rule"):
    if mode not in TOKENS["modes"]:
        raise ValueError(f"Unknown mode '{mode}'. Expected one of: {', '.join(TOKENS['modes'])}.")
    if container_style not in TOKENS["container_styles"]:
        raise ValueError(
            f"Unknown container_style '{container_style}'. Expected one of: {', '.join(TOKENS['container_styles'])}."
        )
    prs = Presentation()
    prs.slide_width = Inches(TOKENS["slide_width_in"])
    prs.slide_height = Inches(TOKENS["slide_height_in"])
    prs._taste_mode = mode
    prs._taste_container_style = container_style
    if palette is not None:
        apply_theme_fonts(prs, palette)
    return prs


def add_slide(prs, use_title_layout=True):
    """Create a page that inherits the deck's mode / container_style.

    use_title_layout=True (default) uses the Title-Only layout so set_page_title()
    writes into the native placeholder (Outline View + screen readers). Pass
    use_title_layout=False for pages that will NOT call set_page_title — otherwise an
    empty title placeholder is left behind, which shows "click to add title" in edit
    mode. lint_pptx.py warns about unfilled title placeholders.
    """
    if use_title_layout and len(prs.slide_layouts) > 5:
        slide = prs.slides.add_slide(prs.slide_layouts[5])
    else:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide._taste_mode = getattr(prs, "_taste_mode", "reading")
    slide._taste_container_style = getattr(
        prs, "_taste_container_style", TOKENS["default_container_style"]
    )
    return slide


def _has_text(val):
    return bool(val is not None and str(val).strip())


def set_slide_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def set_alt_text(shape, title="", descr=""):
    """Write alt text onto the shape's cNvPr.

    descr is always written (even when empty) so a caller can deliberately mark an
    image as decorative instead of inheriting python-pptx's filename default.
    """
    try:
        el = shape._element
        cNvPr = el.find(".//" + qn("p:cNvPr"))
        if cNvPr is not None:
            if title:
                cNvPr.set("title", title)
            cNvPr.set("descr", descr or "")
    except Exception:
        pass


def set_run_font(run, font_name, size_pt, color, bold=False, italic=False,
                 latin_font=None, char_space=None, palette=None):
    eff_latin = latin_font
    if eff_latin is None and palette is not None:
        eff_latin = palette.font_latin_display if font_name == palette.font_display else palette.font_latin_body
    eff_latin = eff_latin or font_name

    run.font.size = Pt(size_pt)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = eff_latin

    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        existing = rPr.find(qn(tag))
        if existing is not None:
            rPr.remove(existing)
    tail_tags = {qn("a:sym"), qn("a:hlinkClick"), qn("a:hlinkMouseOver"), qn("a:rtl"), qn("a:extLst")}
    insert_idx = len(rPr)
    for i_el, child in enumerate(rPr):
        if child.tag in tail_tags:
            insert_idx = i_el
            break
    for tag_name, tf_val in (("a:latin", eff_latin), ("a:ea", font_name), ("a:cs", font_name)):
        node = OxmlElement(tag_name)
        node.set("typeface", str(tf_val))
        rPr.insert(insert_idx, node)
        insert_idx += 1
    if char_space is not None:
        rPr.set("spc", str(int(char_space * 100)))


def _clear_shape_effect_ref(sh):
    sh.shadow.inherit = False
    eff_ref = sh._element.find(".//" + qn("a:effectRef"))
    if eff_ref is not None:
        eff_ref.set("idx", "0")


def add_rect(slide, l, t, w, h, fill_color=None, line_color=None, line_pt=0.75, rounded=False, radius=0.06):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(l), Inches(t), Inches(w), Inches(h))
    _clear_shape_effect_ref(sh)
    if rounded and len(sh.adjustments) > 0:
        sh.adjustments[0] = radius
    if fill_color is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    else:
        sh.fill.background()
    if line_color is not None:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    return sh


def add_oval(slide, l, t, w, h, fill_color=None, line_color=None, line_pt=1.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(l), Inches(t), Inches(w), Inches(h))
    _clear_shape_effect_ref(sh)
    if fill_color is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    else:
        sh.fill.background()
    if line_color is not None:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    return sh


def add_hairline(slide, l, t, w, h, color):
    return add_rect(slide, l, t, w, h, fill_color=color, line_color=None, rounded=False)


def add_textbox(slide, l, t, w, h, text="", font_name="微软雅黑", size_pt=12, color=None,
                bold=False, italic=False, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
                line_spacing=1.28, latin_font=None, char_space=None, margins=(0, 0, 0, 0), palette=None):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margins[0])
    tf.margin_top = Inches(margins[1])
    tf.margin_right = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    if text:
        r = p.add_run()
        r.text = text
        set_run_font(r, font_name, size_pt, color or _rgb("#232321"), bold=bold, italic=italic,
                     latin_font=latin_font, char_space=char_space, palette=palette)
    return tb


def add_rich_paragraphs(slide, l, t, w, h, paragraphs_spec, valign=MSO_ANCHOR.TOP,
                        margins=(0, 0, 0, 0), palette=None):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margins[0])
    tf.margin_top = Inches(margins[1])
    tf.margin_right = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    for idx, pspec in enumerate(paragraphs_spec):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = pspec.get("align", PP_ALIGN.LEFT)
        p.line_spacing = pspec.get("line_spacing", 1.28)
        if "space_after" in pspec:
            p.space_after = Pt(pspec["space_after"])
        if "space_before" in pspec:
            p.space_before = Pt(pspec["space_before"])
        for rspec in pspec["runs"]:
            r = p.add_run()
            r.text = rspec[0]
            set_run_font(
                r,
                rspec[1],
                rspec[2],
                rspec[3],
                bold=rspec[4] if len(rspec) > 4 else False,
                italic=rspec[5] if len(rspec) > 5 else False,
                latin_font=rspec[6] if len(rspec) > 6 else None,
                char_space=rspec[7] if len(rspec) > 7 else None,
                palette=palette,
            )
    return tb


def add_picture_fit(slide, img_path, box_l, box_t, box_w, box_h, align_x="center", align_y="center", alt_text="Illustration"):
    with Image.open(img_path) as im:
        pw, ph = im.size
    aspect = pw / float(max(ph, 1))
    box_aspect = box_w / float(max(box_h, 1e-6))
    if aspect > box_aspect:
        w = box_w
        h = w / aspect
    else:
        h = box_h
        w = h * aspect
    l = box_l if align_x == "left" else (box_l + box_w - w if align_x == "right" else box_l + (box_w - w) / 2.0)
    t = box_t if align_y == "top" else (box_t + box_h - h if align_y == "bottom" else box_t + (box_h - h) / 2.0)
    pic = slide.shapes.add_picture(img_path, Inches(l), Inches(t), width=Inches(w), height=Inches(h))
    set_alt_text(pic, descr=alt_text)
    return pic


def send_to_back(slide, shape):
    """Move shape to the bottom of slide spTree (behind Title placeholder and all foreground elements)."""
    spTree = slide.shapes._spTree
    el = shape._element
    spTree.remove(el)
    # Index 0 is p:nvGrpSpPr, index 1 is p:grpSpPr -> insert at index 2 for true background z=0
    spTree.insert(2, el)


def bring_to_front(slide, shape):
    """Move shape to the top of slide spTree so it renders above scrims, cards, and backdrops."""
    spTree = slide.shapes._spTree
    el = shape._element
    spTree.remove(el)
    spTree.append(el)


def add_picture_cover(slide, img_path, l, t, w, h, alt_text="Background visual", to_back=True):
    """Cover-crop image proportionally into (l, t, w, h) using native crop_* attrs (0% distortion!)."""
    with Image.open(img_path) as im:
        pw, ph = im.size
    nat_aspect = pw / float(max(ph, 1))
    dst_aspect = w / float(max(h, 1e-6))
    pic = slide.shapes.add_picture(img_path, Inches(l), Inches(t), width=Inches(w), height=Inches(h))
    if nat_aspect > dst_aspect:
        keep_frac = dst_aspect / nat_aspect
        crop = (1.0 - keep_frac) / 2.0
        pic.crop_left = crop
        pic.crop_right = crop
    elif nat_aspect < dst_aspect:
        keep_frac = nat_aspect / dst_aspect
        crop = (1.0 - keep_frac) / 2.0
        pic.crop_top = crop
        pic.crop_bottom = crop
    set_alt_text(pic, descr=alt_text)
    if to_back:
        send_to_back(slide, pic)
    return pic


def _mark_decorative(shape, name="scrim"):
    """Name a shape and mark its OOXML cNvPr as decorative for screen readers."""
    shape.name = name
    set_alt_text(shape, descr="")
    try:
        cNvPr = shape._element.find(".//" + qn("p:cNvPr"))
        if cNvPr is None:
            return
        ext_lst = cNvPr.find(qn("a:extLst"))
        if ext_lst is None:
            ext_lst = parse_xml(f'<a:extLst {nsdecls("a")}/>')
            cNvPr.append(ext_lst)
        dec_uri = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"
        for ext in ext_lst.findall(qn("a:ext")):
            if ext.get("uri") == dec_uri:
                return
        ext_lst.append(
            parse_xml(
                f'<a:ext {nsdecls("a")} uri="{dec_uri}">'
                f'<adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/>'
                f"</a:ext>"
            )
        )
    except Exception:
        pass


def required_scrim_opacity(bg_img, text_rect, text_color, scrim_color,
                           min_contrast=4.5, slide_size_in=None):
    """Compute minimum scrim alpha in [0, 0.95] over bg_img so text_color hits min_contrast."""
    sw, sh = slide_size_in or (TOKENS["slide_width_in"], TOKENS["slide_height_in"])
    txt_rgb = _rgb(text_color) if isinstance(text_color, str) else tuple(int(c) for c in text_color[:3])
    scr_rgb = _rgb(scrim_color) if isinstance(scrim_color, str) else tuple(int(c) for c in scrim_color[:3])

    im = bg_img.convert("RGB") if isinstance(bg_img, Image.Image) else Image.open(bg_img).convert("RGB")
    try:
        iw, ih = im.size
        nat_ar = iw / float(max(ih, 1))
        dst_ar = sw / float(max(sh, 1e-6))
        if nat_ar > dst_ar:
            cw = int(round(ih * dst_ar))
            left = max(0, (iw - cw) // 2)
            fitted = im.crop((left, 0, left + cw, ih))
        elif nat_ar < dst_ar:
            ch = int(round(iw / dst_ar))
            top = max(0, (ih - ch) // 2)
            fitted = im.crop((0, top, iw, top + ch))
        else:
            fitted = im

        fw, fh = fitted.size
        rl, rt, rw, rh = [float(v) for v in text_rect]
        x0 = max(0, min(fw - 1, int(round((rl / sw) * fw))))
        y0 = max(0, min(fh - 1, int(round((rt / sh) * fh))))
        x1 = max(x0 + 1, min(fw, int(round(((rl + rw) / sw) * fw))))
        y1 = max(y0 + 1, min(fh, int(round(((rt + rh) / sh) * fh))))
        region = fitted.crop((x0, y0, x1, y1))
        region.thumbnail((160, 160), Image.Resampling.BILINEAR)
        pixels = list(region.get_flattened_data() if hasattr(region, "get_flattened_data") else region.getdata())
    finally:
        if not isinstance(bg_img, Image.Image):
            im.close()

    if not pixels:
        return 0.72

    by_contrast = sorted((contrast_ratio(txt_rgb, px), px) for px in pixels)
    # Pick the worst-case 5th-percentile pixel regardless of text brightness/hue.
    idx = int(round((len(by_contrast) - 1) * 0.05))
    worst_bg = by_contrast[idx][1]

    if contrast_ratio(txt_rgb, worst_bg) >= min_contrast:
        return 0.0
    lo, hi = 0.0, 0.95
    for _ in range(20):
        mid = (lo + hi) * 0.5
        blended = _mix_rgb(worst_bg, scr_rgb, mid)
        if contrast_ratio(txt_rgb, blended) >= min_contrast:
            hi = mid
        else:
            lo = mid
    return min(0.95, math.ceil(hi * 1000.0) / 1000.0)


def _is_text_like_el(el):
    """Return True if an spTree child element is a text-bearing shape or table/chart."""
    if el.tag.endswith("}graphicFrame"):
        return True
    if el.tag.endswith("}sp"):
        return el.find(".//" + qn("p:txBody")) is not None or el.find(".//" + qn("p:ph")) is not None
    return False


def add_scrim(slide, color, opacity=0.72, direction="left",
              l=0.0, t=0.0, w=None, h=None,
              alt_text="", above_back=True,
              after_shape=None, bg_img=None, text_rect=None, text_color=None):
    """Overlay a smooth directional or uniform alpha scrim for text readability over full-bleed visuals."""
    w = float(TOKENS["slide_width_in"] if w is None else w)
    h = float(TOKENS["slide_height_in"] if h is None else h)
    direction = str(direction).lower()
    if direction not in ("left", "right", "top", "bottom", "full"):
        raise ValueError(f"Unsupported scrim direction: {direction!r}")

    rgb = _rgb(color) if isinstance(color, str) else tuple(int(c) for c in color[:3])
    if isinstance(opacity, str) and opacity.lower() == "auto":
        if bg_img is not None and text_rect is not None and text_color is not None:
            try:
                eff_opacity = required_scrim_opacity(bg_img, text_rect, text_color, rgb)
                if eff_opacity > 0.0 and direction != "full":
                    rl, rt, rw, rh = [float(v) for v in text_rect]
                    if direction == "left":
                        far = max(0.0, min(1.0, ((rl + rw) - l) / max(w, 1e-6)))
                        min_factor = min(1.0, (1.0 - far) * 1.15)
                    elif direction == "right":
                        far = max(0.0, min(1.0, (rl - l) / max(w, 1e-6)))
                        min_factor = min(1.0, far * 1.15)
                    elif direction == "top":
                        far = max(0.0, min(1.0, ((rt + rh) - t) / max(h, 1e-6)))
                        min_factor = min(1.0, (1.0 - far) * 1.15)
                    else:
                        far = max(0.0, min(1.0, (rt - t) / max(h, 1e-6)))
                        min_factor = min(1.0, far * 1.15)
                    eff_opacity = min(0.95, eff_opacity / max(min_factor, 0.25))
            except Exception as exc:
                warnings.warn(f"auto scrim opacity failed ({exc}); falling back to 0.72", RuntimeWarning)
                eff_opacity = 0.72
        else:
            warnings.warn("opacity='auto' requires bg_img, text_rect, and text_color; falling back to 0.72", RuntimeWarning)
            eff_opacity = 0.72
    else:
        eff_opacity = float(opacity)
    max_a = max(0.0, min(1.0, eff_opacity))

    # Match target aspect ratio (~640x360) so lint_pptx aspect-distortion check stays < 3.5%.
    px_w = max(16, int(round(w * 48)))
    px_h = max(16, int(round(h * 48)))

    if direction == "full":
        img = Image.new("RGBA", (px_w, px_h), (rgb[0], rgb[1], rgb[2], int(round(max_a * 255))))
    elif direction in ("left", "right"):
        img = Image.new("RGBA", (px_w, px_h))
        row_alphas = []
        for x in range(px_w):
            frac = x / float(max(px_w - 1, 1))
            t_val = (1.0 - frac) if direction == "left" else frac
            row_alphas.append(min(1.0, t_val * 1.15) * max_a * 255.0)
        pixels = []
        for y in range(px_h):
            for x in range(px_w):
                dither = 0.45 if ((x + y) & 1) else -0.45
                a = max(0, min(255, int(round(row_alphas[x] + dither))))
                pixels.append((rgb[0], rgb[1], rgb[2], a))
        img.putdata(pixels)
    else:
        img = Image.new("RGBA", (px_w, px_h))
        col_alphas = []
        for y in range(px_h):
            frac = y / float(max(px_h - 1, 1))
            t_val = (1.0 - frac) if direction == "top" else frac
            col_alphas.append(min(1.0, t_val * 1.15) * max_a * 255.0)
        pixels = []
        for y in range(px_h):
            base_a = col_alphas[y]
            for x in range(px_w):
                dither = 0.45 if ((x + y) & 1) else -0.45
                a = max(0, min(255, int(round(base_a + dither))))
                pixels.append((rgb[0], rgb[1], rgb[2], a))
        img.putdata(pixels)

    bio = io.BytesIO()
    img.save(bio, format="PNG")
    bio.seek(0)
    pic = slide.shapes.add_picture(bio, Inches(l), Inches(t), width=Inches(w), height=Inches(h))
    if alt_text:
        pic.name = "scrim"
        set_alt_text(pic, descr=alt_text)
    else:
        _mark_decorative(pic, name="scrim")

    if after_shape is not None or above_back:
        spTree = slide.shapes._spTree
        el = pic._element
        spTree.remove(el)

        if after_shape is not None:
            anchor_el = after_shape._element if hasattr(after_shape, "_element") else None
            if anchor_el is None and isinstance(after_shape, str):
                for sh in slide.shapes:
                    if getattr(sh, "name", None) == after_shape:
                        anchor_el = sh._element
                        break
            if anchor_el is None or anchor_el not in spTree:
                raise ValueError(f"Anchor shape not found on slide: {after_shape!r}")
            insert_idx = list(spTree).index(anchor_el) + 1
        else:
            children = list(spTree)
            idx = 2
            while idx < len(children) and children[idx].tag.endswith("}pic"):
                idx += 1
            # Ambiguous if another picture appears after non-picture foreground elements.
            if any(c.tag.endswith("}pic") for c in children[idx:]):
                raise ValueError("Ambiguous background layer for add_scrim; pass after_shape explicitly")
            insert_idx = idx

        spTree.insert(insert_idx, el)
        children_after = list(spTree)
        scrim_pos = children_after.index(el)
        for pos, child in enumerate(children_after[2:], start=2):
            if child is not el and _is_text_like_el(child) and pos < scrim_pos:
                spTree.remove(el)
                raise ValueError("add_scrim would sit above an existing text/data element; pass after_shape explicitly")
    return pic


def detect_frame_inner_rect(img_path, alpha_thresh=32, pad_frac=0.03):
    """Detect the central transparent hole of an RGBA styled frame as normalized (l, t, r, b) fractions."""
    with Image.open(img_path) as im:
        if im.mode != "RGBA":
            return None
        w, h = im.size
        if w < 16 or h < 16:
            return None
        alpha = im.getchannel("A")
        cx, cy = w // 2, h // 2
        if alpha.getpixel((cx, cy)) >= alpha_thresh:
            return None

        fracs = (0.10, 0.25, 0.50, 0.75, 0.90)
        lefts, rights, tops, bottoms = [], [], [], []
        for f in fracs:
            sy = max(0, min(h - 1, int(round(h * f))))
            if alpha.getpixel((cx, sy)) < alpha_thresh:
                xl = 0
                for x in range(cx, -1, -1):
                    if alpha.getpixel((x, sy)) >= alpha_thresh:
                        xl = x + 1
                        break
                xr = w
                for x in range(cx, w):
                    if alpha.getpixel((x, sy)) >= alpha_thresh:
                        xr = x
                        break
                lefts.append(xl)
                rights.append(xr)

            sx = max(0, min(w - 1, int(round(w * f))))
            if alpha.getpixel((sx, cy)) < alpha_thresh:
                yt = 0
                for y in range(cy, -1, -1):
                    if alpha.getpixel((sx, y)) >= alpha_thresh:
                        yt = y + 1
                        break
                yb = h
                for y in range(cy, h):
                    if alpha.getpixel((sx, y)) >= alpha_thresh:
                        yb = y
                        break
                tops.append(yt)
                bottoms.append(yb)

        x_left = max(lefts) if lefts else 0
        x_right = min(rights) if rights else w
        y_top = max(tops) if tops else 0
        y_bottom = min(bottoms) if bottoms else h

        lf, tf = x_left / float(w), y_top / float(h)
        rf, bf = x_right / float(w), y_bottom / float(h)
        if (rf - lf) < 0.35 or (bf - tf) < 0.35:
            return None
        return (
            min(0.45, lf + pad_frac),
            min(0.45, tf + pad_frac),
            max(0.55, rf - pad_frac),
            max(0.55, bf - pad_frac),
        )


def add_styled_frame(slide, img_path, box_l, box_t, box_w, box_h,
                     inset_ratio=(0.08, 0.08, 0.08, 0.08), inset=None,
                     max_aspect_diff=0.12, auto_inner=True,
                     align_x="center", align_y="center", alt_text="",
                     backdrop_color=None):
    """Place a proportional RGBA styled frame and return (inner_l, inner_t, inner_w, inner_h) for native text."""
    with Image.open(img_path) as im:
        pw, ph = im.size
    if max_aspect_diff is not None:
        img_ar = pw / float(max(ph, 1))
        slot_ar = float(box_w) / float(max(box_h, 1e-6))
        rel_diff = abs(img_ar / slot_ar - 1.0)
        if rel_diff > float(max_aspect_diff):
            raise ValueError(
                f"Frame aspect ratio mismatch ({rel_diff:.1%} > {float(max_aspect_diff):.1%}); "
                "generate a matching frame aspect or widen slot"
            )

    pic = add_picture_fit(slide, img_path, box_l, box_t, box_w, box_h,
                          align_x=align_x, align_y=align_y, alt_text="")
    if alt_text:
        pic.name = "styled_frame"
        set_alt_text(pic, descr=alt_text)
    else:
        _mark_decorative(pic, name="styled_frame")

    emu = 914400.0
    ren_l = pic.left / emu
    ren_t = pic.top / emu
    ren_w = pic.width / emu
    ren_h = pic.height / emu

    if inset is not None:
        if isinstance(inset, (int, float)):
            il, it, ir, ib = float(inset), float(inset), float(inset), float(inset)
        else:
            il, it, ir, ib = [float(v) for v in inset]
        inner_l, inner_t = ren_l + il, ren_t + it
        inner_w, inner_h = ren_w - il - ir, ren_h - it - ib
    else:
        detected = detect_frame_inner_rect(img_path) if auto_inner else None
        if detected is not None:
            lf, tf, rf, bf = detected
            inner_l = ren_l + ren_w * lf
            inner_t = ren_t + ren_h * tf
            inner_w = ren_w * (rf - lf)
            inner_h = ren_h * (bf - tf)
        else:
            if isinstance(inset_ratio, (int, float)):
                rl, rt, rr, rb = [float(inset_ratio)] * 4
            else:
                rl, rt, rr, rb = [float(v) for v in inset_ratio]
            inner_l = ren_l + ren_w * rl
            inner_t = ren_t + ren_h * rt
            inner_w = ren_w * (1.0 - rl - rr)
            inner_h = ren_h * (1.0 - rt - rb)

    if inner_w <= 0.05 or inner_h <= 0.05:
        raise ValueError(f"Frame inner area too small ({inner_w:.2f}x{inner_h:.2f} in)")

    if backdrop_color is not None:
        bg_rgb = _rgb(backdrop_color) if isinstance(backdrop_color, str) else backdrop_color
        pad = 0.06
        bl = max(ren_l, inner_l - pad)
        bt = max(ren_t, inner_t - pad)
        br = min(ren_l + ren_w, inner_l + inner_w + pad)
        bb = min(ren_t + ren_h, inner_t + inner_h + pad)
        rect = add_rect(slide, bl, bt, max(0.05, br - bl), max(0.05, bb - bt),
                        fill_color=bg_rgb, line_color=None, rounded=True, radius=0.05)
        spTree = slide.shapes._spTree
        rect_el = rect._element
        spTree.remove(rect_el)
        pic_idx = list(spTree).index(pic._element)
        spTree.insert(pic_idx, rect_el)

    return (inner_l, inner_t, inner_w, inner_h)


def add_svg_frame(slide, svg_path, box_l, box_t, box_w, box_h,
                  stretch=True, dpi=240, inset=None, inset_ratio=(0.08, 0.08, 0.08, 0.08),
                  auto_inner=True, backdrop_color=None, alt_text=""):
    """Render a vector `.svg` text frame to match `(box_w, box_h)` and place it as a styled frame.

    When `stretch=True` (default), the SVG is rasterized at the exact target aspect
    ratio `(box_w, box_h)` so it adapts freely to any slide layout without pixelation
    or aspect-distortion lint errors. Returns `(inner_l, inner_t, inner_w, inner_h)`
    for placing native editable text inside.
    """
    import os
    import tempfile
    try:
        import pymupdf as _fitz
    except ImportError:
        import fitz as _fitz

    target_w = max(64, int(round(box_w * dpi)))
    target_h = max(64, int(round(box_h * dpi)))
    doc = _fitz.open(svg_path)
    try:
        page = doc[0]
        rect = page.rect
        sx = target_w / max(rect.width, 1.0)
        sy = target_h / max(rect.height, 1.0)
        if not stretch:
            s = min(sx, sy)
            sx = sy = s
        pix = page.get_pixmap(matrix=_fitz.Matrix(sx, sy), alpha=True)
        img = Image.frombytes("RGBA", [pix.width, pix.height], pix.samples)
    finally:
        doc.close()

    with tempfile.TemporaryDirectory() as td:
        tmp_png = os.path.join(td, "svg_frame.png")
        img.save(tmp_png, format="PNG")
        return add_styled_frame(
            slide, tmp_png, box_l, box_t, box_w, box_h,
            inset=inset, inset_ratio=inset_ratio, auto_inner=auto_inner,
            backdrop_color=backdrop_color, max_aspect_diff=None, alt_text=alt_text,
        )


def _make_no_fill_spPr():
    spPr = OxmlElement("c:spPr")
    spPr.append(OxmlElement("a:noFill"))
    ln = OxmlElement("a:ln")
    ln.append(OxmlElement("a:noFill"))
    spPr.append(ln)
    return spPr


def _set_chart_transparent_bg(chart):
    cs = chart._chartSpace
    existing = cs.find(qn("c:spPr"))
    if existing is not None:
        cs.remove(existing)
    cs_tail = {qn("c:txPr"), qn("c:externalData"), qn("c:printSettings"), qn("c:userShapes"), qn("c:extLst")}
    idx = len(cs)
    for i, child in enumerate(cs):
        if child.tag in cs_tail:
            idx = i
            break
    cs.insert(idx, _make_no_fill_spPr())

    chart_el = cs.find(qn("c:chart"))
    plot_area = chart_el.find(qn("c:plotArea")) if chart_el is not None else None
    if plot_area is not None:
        pa_existing = plot_area.find(qn("c:spPr"))
        if pa_existing is not None:
            plot_area.remove(pa_existing)
        pa_idx = len(plot_area)
        for i, child in enumerate(plot_area):
            if child.tag == qn("c:extLst"):
                pa_idx = i
                break
        plot_area.insert(pa_idx, _make_no_fill_spPr())


def add_native_chart(slide, chart_type, categories, series_list, l, t, w, h, palette,
                     series_colors=None, show_legend=True, mode=None, dark=False):
    """Add a genuinely editable native PowerPoint chart styled to the deck palette."""
    pres = (_resolve_mode(slide, mode) == "presenting")
    chart_data = CategoryChartData()
    chart_data.categories = categories
    for s_name, s_vals in series_list:
        chart_data.add_series(s_name, s_vals)

    ct_map = {
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    }
    xl_type = ct_map.get(chart_type)
    if xl_type is None:
        raise ValueError(f"Unsupported chart_type '{chart_type}'. Expected one of: {', '.join(ct_map)}.")
    chart_shape = slide.shapes.add_chart(xl_type, Inches(l), Inches(t), Inches(w), Inches(h), chart_data)
    chart = chart_shape.chart
    _set_chart_transparent_bg(chart)
    chart.has_title = False
    chart.has_legend = show_legend

    legend_col = palette.cream_light if dark else palette.ink_body
    cat_tick_col = palette.cream_light if dark else palette.ink_body
    val_tick_col = palette.cream_muted if dark else palette.ink_muted
    grid_col = _mix_rgb(palette.dark_bg, palette.cream_light, 0.16) if dark else palette.hairline
    default_series = (
        [palette.gold, _rgb("#62BD9E"), _rgb("#6FA4D1"), _rgb("#E58C6A")]
        if dark
        else [palette.primary, palette.accent, palette.ink_muted]
    )

    if show_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.name = palette.font_body
        chart.legend.font.size = Pt(12.0 if pres else 10.0)
        chart.legend.font.color.rgb = legend_col

    cols = series_colors or default_series
    for idx, series in enumerate(chart.series):
        c = cols[idx % len(cols)]
        if chart_type == "line":
            series.format.line.color.rgb = c
            series.format.line.width = Pt(2.25)
            series.smooth = False
        else:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = c

    # Clean axes styling
    try:
        tick_pt = 12.0 if pres else 9.5
        cat_ax = chart.category_axis
        cat_ax.tick_labels.font.name = palette.font_body
        cat_ax.tick_labels.font.size = Pt(tick_pt)
        cat_ax.tick_labels.font.color.rgb = cat_tick_col
        cat_ax.format.line.color.rgb = grid_col

        val_ax = chart.value_axis
        val_ax.tick_labels.font.name = palette.font_num
        val_ax.tick_labels.font.size = Pt(tick_pt)
        val_ax.tick_labels.font.color.rgb = val_tick_col
        val_ax.has_major_gridlines = True
        val_ax.major_gridlines.format.line.color.rgb = grid_col
        val_ax.format.line.fill.background()
    except Exception:
        pass
    return chart_shape


_NO_STYLE_TABLE_ID = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # "No Style, No Grid"


def _set_table_style_no_style(table):
    """Drop python-pptx's default 'Medium Style 2 - Accent 1' (blue) table style id."""
    tblPr = table._tbl.tblPr
    for el in tblPr.findall(qn("a:tableStyleId")):
        tblPr.remove(el)
    style = OxmlElement("a:tableStyleId")
    style.text = _NO_STYLE_TABLE_ID
    tblPr.append(style)


def add_table(slide, headers, rows, l, t, w, h=None, palette=None,
              col_widths=None, mode=None, header_pt=None, cell_pt=None,
              zebra=True, first_col_bold=True, dark=False):
    """Editable native PowerPoint table styled to the palette (no default blue theme).

    headers: list[str]; rows: list[list[str]] each the same length as headers.
    Pass `col_widths` (inches) summing to `w` to control column proportions, and
    `h` to fix the total table height (row heights are then equal). Every cell gets
    an explicit fill plus CJK+LATIN font binding, so it passes lint and stays editable.
    `dark=True` swaps the card faces for the palette's dark surfaces on a dark page.
    """
    if palette is None:
        raise ValueError("add_table requires `palette`.")
    mode = _resolve_mode(slide, mode)
    pres = (mode == "presenting")
    n_cols = len(headers)
    if n_cols < 2:
        raise ValueError("add_table needs at least 2 columns.")
    for ri, row in enumerate(rows):
        if len(row) != n_cols:
            raise ValueError(f"add_table row {ri} has {len(row)} cells, expected {n_cols}.")
    if not rows:
        raise ValueError("add_table needs at least one row.")
    if col_widths is not None:
        if len(col_widths) != n_cols:
            raise ValueError(f"col_widths has {len(col_widths)} entries, expected {n_cols}.")
        if abs(sum(col_widths) - w) > 0.02:
            raise ValueError(f"col_widths sum ({sum(col_widths):.2f}) must equal w ({w:.2f}).")

    n_rows = len(rows)
    # Header stays one step above body; both clear the mode floor.
    hdr_pt = header_pt or (17.5 if pres else 11.5)
    bdy_pt = cell_pt or (16.0 if pres else 10.8)
    row_h = (h / (n_rows + 1)) if h else (0.62 if pres else 0.50)

    frame = slide.shapes.add_table(n_rows + 1, n_cols, Inches(l), Inches(t), Inches(w),
                                   Inches(row_h * (n_rows + 1)))
    table = frame.table
    try:
        table.first_row = False       # drop the theme's header/banding treatment
        table.horz_banding = False
    except Exception:
        pass
    _set_table_style_no_style(table)

    if col_widths:
        for ci, cw in enumerate(col_widths):
            table.columns[ci].width = Inches(cw)
    else:
        for ci in range(n_cols):
            table.columns[ci].width = Inches(w / n_cols)
    for r in range(n_rows + 1):
        table.rows[r].height = Inches(row_h)

    def _cell(cell, text, pt, color, bold, fill):
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.14)
        cell.margin_right = Inches(0.14)
        cell.margin_top = Inches(0.04)
        cell.margin_bottom = Inches(0.04)
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = 1.20
        run = p.add_run()
        run.text = str(text)
        set_run_font(run, palette.font_body, pt, color, bold=bold, palette=palette)

    for ci, htxt in enumerate(headers):
        _cell(table.cell(0, ci), htxt, hdr_pt, palette.cream_light, True, palette.primary)
    for ri, row in enumerate(rows):
        if dark:
            bg = _mix_rgb(palette.dark_card, palette.dark_bg, 0.35) if (zebra and ri % 2) else palette.dark_card
            base_col, lead_col = palette.cream_muted, palette.cream_light
        else:
            bg = (palette.tint if ri % 2 else palette.card) if zebra else palette.card
            base_col, lead_col = palette.ink_body, palette.ink_dark
        for ci, val in enumerate(row):
            lead = ci == 0 and first_col_bold
            _cell(table.cell(ri + 1, ci), val, bdy_pt,
                  lead_col if lead else base_col, lead, bg)
    return frame


def add_pill(slide, l, t, w, h, text, bg_color, text_color, font_name="微软雅黑",
             size_pt=None, latin_font=None, palette=None):
    if size_pt is None:
        size_pt = 12.0 if _resolve_mode(slide) == "presenting" else 9.5
    add_rect(slide, l, t, w, h, fill_color=bg_color, rounded=True, radius=0.25)
    add_textbox(slide, l, t, w, h, text, font_name=font_name, size_pt=size_pt, color=text_color,
                bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
                latin_font=latin_font, palette=palette)


def _unpack_seal_lines(seal_lines, caller):
    if not isinstance(seal_lines, (tuple, list)) or len(seal_lines) != 2:
        raise ValueError(f"[{caller}] 'seal_lines' must be a 2-item tuple/list (line1, line2), got {seal_lines!r}.")
    return str(seal_lines[0]), str(seal_lines[1])


def add_seal(slide, l, t, size, line1, line2, fill_color, text_color, font_name="华文中宋",
             palette=None, min_font_pt=None, mode=None):
    line1, line2 = _unpack_seal_lines((line1, line2), "add_seal")
    if min_font_pt is None:
        min_font_pt = 12.0 if _resolve_mode(slide, mode) == "presenting" else 9.5
    eff_fill = fill_color
    if palette is not None and fill_color == palette.accent and contrast_ratio(text_color, fill_color) < TOKENS["wcag_body_min"]:
        eff_fill = palette.accent_text
    add_rect(slide, l, t, size, size, fill_color=eff_fill, rounded=True, radius=0.08)
    pad = 0.045
    add_rect(slide, l + pad, t + pad, size - 2 * pad, size - 2 * pad,
             fill_color=None, line_color=text_color, line_pt=0.65, rounded=True, radius=0.06)
    fs = max(min_font_pt, size * 19.0)
    add_rich_paragraphs(
        slide, l + 0.02, t + 0.02, size - 0.04, size - 0.04,
        [
            {"align": PP_ALIGN.CENTER, "line_spacing": 1.05, "space_after": 0, "runs": [(line1, font_name, fs, text_color, True)]},
            {"align": PP_ALIGN.CENTER, "line_spacing": 1.05, "space_after": 0, "runs": [(line2, font_name, fs, text_color, True)]},
        ],
        valign=MSO_ANCHOR.MIDDLE, palette=palette,
    )


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = (text or "").strip()


def set_page_title(slide, l, t, w, h, title, palette, size_pt=25, color=None, align=PP_ALIGN.LEFT, char_space=0.6):
    """Style the native Title placeholder if available (populates Outline View), else fallback to textbox."""
    col = color or palette.ink_dark
    title_shape = getattr(slide.shapes, "title", None)
    if title_shape is not None:
        title_shape.left = Inches(l)
        title_shape.top = Inches(t)
        title_shape.width = Inches(w)
        title_shape.height = Inches(h)
        tf = title_shape.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = Inches(0)
        tf.margin_top = Inches(0)
        tf.margin_right = Inches(0)
        tf.margin_bottom = Inches(0)
        p = tf.paragraphs[0]
        p.alignment = align
        p.line_spacing = 1.18
        r = p.add_run()
        r.text = title
        set_run_font(r, palette.font_display, size_pt, col,
                     bold=(palette.font_display == palette.font_body),
                     latin_font=palette.font_latin_display, char_space=char_space, palette=palette)
        bring_to_front(slide, title_shape)
        return title_shape
    return add_textbox(slide, l, t, w, h, title, font_name=palette.font_display, size_pt=size_pt,
                       color=col, bold=(palette.font_display == palette.font_body), align=align,
                       latin_font=palette.font_latin_display, char_space=char_space, palette=palette)


def add_chrome(slide, page_num, total_slides, eyebrow, title, footer_label, palette,
               accent=None, accent_text=None, dark=False, right_badge=None, mode=None,
               container_style=None, title_pt=None):
    mode = _resolve_mode(slide, mode)
    container_style = _resolve_container_style(slide, container_style)
    pres = (mode == "presenting")
    ac_bar = accent or (palette.gold if dark else palette.primary)
    ac_txt = accent_text or (palette.gold if dark else (palette.accent_text if accent == palette.accent else ac_bar))
    text_main = palette.cream_light if dark else palette.ink_dark
    text_muted = palette.cream_muted if dark else palette.ink_muted
    rule_col = _mix_rgb(palette.dark_bg, palette.cream_light, 0.16) if dark else palette.hairline

    has_eyebrow = _has_text(eyebrow)
    has_right_badge = _has_text(right_badge)
    title_w = 9.35 if has_right_badge else 12.03
    tp = title_pt or (28 if pres else 25)
    title_y = 0.63 if has_eyebrow else 0.48
    th = max(0.58, estimate_text_height_in(title, tp, title_w, line_spacing=1.18, char_space=0.6) + 0.06)
    if has_eyebrow:
        add_hairline(slide, 0.65, 0.37, 0.045, 0.19, ac_bar)
        add_textbox(slide, 0.78, 0.33 if pres else 0.34, 8.8, 0.30 if pres else 0.28, eyebrow, font_name=palette.font_body,
                    size_pt=12.0 if pres else 10.5, color=ac_txt, bold=True, latin_font=palette.font_num,
                    char_space=0.8 if pres else 1.0, palette=palette)
    set_page_title(slide, 0.65, title_y, title_w, th, title, palette, size_pt=tp, color=text_main, char_space=0.6)

    if has_right_badge:
        badge_bg = palette.dark_card if dark else palette.tint
        bw = 2.60 if pres else 2.50
        bx = 12.68 - bw
        if container_style == "boxed":
            add_rect(slide, bx, 0.55 if pres else 0.56, bw, 0.42 if pres else 0.40, fill_color=badge_bg, line_color=ac_bar, line_pt=0.75, rounded=True, radius=0.18)
            add_textbox(slide, bx + 0.04, 0.57 if pres else 0.58, bw - 0.08, 0.38 if pres else 0.36, right_badge, font_name=palette.font_body,
                        size_pt=12.0 if pres else 10.2, color=ac_txt, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, palette=palette)
        elif container_style == "tint":
            add_rect(slide, bx, 0.55 if pres else 0.56, bw, 0.42 if pres else 0.40, fill_color=badge_bg, line_color=None, rounded=False)
            add_textbox(slide, bx + 0.04, 0.57 if pres else 0.58, bw - 0.08, 0.38 if pres else 0.36, right_badge, font_name=palette.font_body,
                        size_pt=12.0 if pres else 10.2, color=ac_txt, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, palette=palette)
        else:
            add_textbox(slide, bx, 0.57 if pres else 0.58, bw - 0.11, 0.38 if pres else 0.36, right_badge, font_name=palette.font_body,
                        size_pt=12.0 if pres else 10.2, color=ac_txt, bold=True, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, palette=palette)
            add_hairline(slide, 12.645, 0.62 if pres else 0.63, 0.035, 0.28 if pres else 0.26, ac_bar)

    if container_style != "open":
        rule_y = max(1.24, title_y + th + 0.10)
        add_hairline(slide, 0.65, rule_y, 12.03, 0.012, rule_col)
        add_hairline(slide, 0.65, 6.96, 12.03, 0.010, rule_col)
    else:
        rule_y = title_y + th
    add_textbox(slide, 0.65, 7.01 if pres else 7.03, 9.6 if pres else 7.5, 0.32 if pres else 0.28, footer_label,
                font_name=palette.font_body, size_pt=12.0 if pres else 9.2, color=text_muted, palette=palette)
    oval_x = 11.58 if pres else 11.88
    num_x = 11.72 if pres else 12.02
    num_w = 0.96 if pres else 0.68
    add_oval(slide, oval_x, 7.12, 0.085, 0.085, fill_color=ac_bar)
    add_textbox(slide, num_x, 7.00 if pres else 7.01, num_w, 0.32 if pres else 0.28, f"{page_num:02d} / {total_slides:02d}",
                font_name=palette.font_num, size_pt=12.0 if pres else 9.5, color=text_muted, bold=True,
                align=PP_ALIGN.RIGHT, latin_font=palette.font_num, palette=palette)
    # Start body content here: clears the rule even when the title wraps to 2+ lines.
    return rule_y + 0.14


def _is_wide_char(ch):
    code = ord(ch)
    return (
        0x4E00 <= code <= 0x9FFF        # CJK ideographs
        or 0x3400 <= code <= 0x4DBF     # CJK ext-A
        or 0x3000 <= code <= 0x30FF     # CJK punctuation + kana
        or 0xFF00 <= code <= 0xFFEF     # fullwidth forms
    )


def char_em_width(ch):
    """Advance width of one character in em units.

    lint_pptx.py imports this so both estimators agree on character width.
    CJK/fullwidth glyphs advance exactly 1 em; adding a fudge factor mispredicts
    the line count of near-full titles (verified against PowerPoint renders).
    """
    if _is_wide_char(ch):
        return 1.0
    if 0x2000 <= ord(ch) <= 0x206F:     # general punctuation (en dash, curly quotes)
        return 0.54
    if ch in " \t":
        return 0.30
    if ch in "ilI1.,;:'|![]()":
        return 0.36
    if ch.isupper() or ch in "MW@#%&":
        return 0.68
    return 0.54


def wrap_tokens(seg):
    """Split one hard line into wrap units the way PowerPoint wraps.

    ASCII words stay whole; CJK characters, whitespace and break punctuation are
    individual units. lint_pptx.py imports this so both line estimators agree.
    """
    tokens = []
    buf = ""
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


def estimate_text_lines(title, font_pt, box_w_in, char_space=0.0):
    avail_pt = max(box_w_in * 72.0, 12.0)
    total = 0
    for seg in (title or "").split("\n"):
        if not seg:
            total += 1
            continue
        tokens = wrap_tokens(seg)

        cur_w = 0.0
        lines = 1
        for tok in tokens:
            tw = sum(char_em_width(c) * font_pt + char_space for c in tok)
            if cur_w + tw > avail_pt and cur_w > 0:
                if tok in (" ", "\t"):
                    continue
                lines += 1
                while tw > avail_pt:
                    lines += 1
                    tw -= avail_pt
                cur_w = tw
            else:
                cur_w += tw
        total += lines
    return max(1, total)


def estimate_text_height_in(text, font_pt, box_w_in, line_spacing=1.28, char_space=0.0):
    """Estimated rendered height (inches) for `text` in a box of `box_w_in`."""
    n_lines = estimate_text_lines(text, font_pt, box_w_in, char_space)
    return n_lines * font_pt * line_spacing / 72.0


class Grid:
    """Column grid for manual composition. All measurements in inches.

    12 columns across the default content frame (left 0.65 .. right 12.68) with a
    0.16 in gutter gives a column width of 0.8558 in — use `span()` rather than
    hard-coding numbers so the grid can never drift past the frame.
    """

    def __init__(self, cols=12, left=0.65, right=12.68, gutter=0.16):
        if cols < 1:
            raise ValueError("cols must be >= 1")
        self.cols = cols
        self.left = left
        self.right = right
        self.gutter = gutter
        total = right - left
        usable = total - gutter * (cols - 1)
        if usable <= 0:
            raise ValueError("gutter too large for the given frame")
        self.col_w = usable / cols

    def x(self, col):
        """Left edge of 1-based column `col`.

        x(0) is the frame's left edge and x(cols + 1) is the frame's right edge, so
        x(col) + col_w == x(col + 1) - gutter for every interior column.
        """
        if not 0 <= col <= self.cols + 1:
            raise ValueError(f"col must be 0..{self.cols + 1}")
        if col == 0:
            return self.left
        if col == self.cols + 1:
            return self.right
        return self.left + (col - 1) * (self.col_w + self.gutter)

    def span(self, start_col, n=1):
        """(x, width) covering `n` columns beginning at 1-based `start_col`."""
        if n < 1 or start_col < 1 or start_col + n - 1 > self.cols:
            raise ValueError(f"invalid span: start={start_col}, n={n}")
        return self.x(start_col), n * self.col_w + (n - 1) * self.gutter

    def width(self, n=1):
        return n * self.col_w + (n - 1) * self.gutter


def add_svg_icon(slide, svg_path, l, t, size=0.48, w=None, h=None,
                 color=None, group=True, alt_text=""):
    """Place an SVG icon as native PowerPoint DrawingML vector shapes (`<a:custGeom>`).

    Unlike bitmap PNG icons, native vector icons stay crisp at any zoom level and
    can be recolored via `color` (hex string or RGBColor) or directly inside PowerPoint/WPS.
    """
    from svg_engine import _parse_color, render_svg_to_slide

    box_w = w if w is not None else size
    box_h = h if h is not None else size
    col = _parse_color(color) if isinstance(color, str) else color
    return render_svg_to_slide(
        slide, svg_path, l, t, box_w, box_h,
        preserve_aspect=True, color_override=col, group=group, alt_text=alt_text,
    )


def add_svg_diagram(slide, svg_source, l=0.0, t=0.0, w=13.333, h=7.5,
                    preserve_aspect=True, palette=None, group=False, alt_text=""):
    """Compile a restricted canonical SVG diagram or layout into native PowerPoint shapes."""
    from svg_engine import render_svg_to_slide

    return render_svg_to_slide(
        slide, svg_source, l, t, w, h,
        preserve_aspect=preserve_aspect, palette=palette, group=group, alt_text=alt_text,
    )



