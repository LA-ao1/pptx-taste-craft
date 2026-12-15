# -*- coding: utf-8 -*-
"""Regression tests for pptx-taste-craft v4.0 (primitive toolkit, no layout catalog).

Run:  python scripts/test_regression.py
"""
import contextlib
import io
import os
import sys
import tempfile
import unittest

from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import slide_kit as sk  # noqa: E402
import lint_pptx as lp  # noqa: E402


def _quiet(fn, *a, **kw):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        return fn(*a, **kw)


def _png(path, color=(42, 99, 81), size=(64, 64)):
    Image.new("RGB", size, color).save(path)
    return path


class _TmpCase(unittest.TestCase):
    def setUp(self):
        self._td = tempfile.TemporaryDirectory()
        self.addCleanup(self._td.cleanup)
        self.tmp = self._td.name

    def path(self, name):
        return os.path.join(self.tmp, name)


def build_deck(path, mode="reading"):
    pal = sk.get_palette("chinese_editorial")
    prs = sk.new_presentation(palette=pal, mode=mode)

    s = sk.add_slide(prs)
    sk.set_slide_bg(s, pal.canvas)
    sk.set_page_title(s, 0.65, 0.50, 8.0, 0.60, "测试标题", pal, size_pt=26)
    sk.add_hairline(s, 0.65, 1.55, 3.0, 0.02, pal.accent)
    sk.add_textbox(s, 0.65, 1.80, 6.0, 1.40, "这是一行正文内容。",
                   font_name=pal.font_body, size_pt=13, color=pal.ink_body, palette=pal)
    sk.add_notes(s, "第一页备注")

    s2 = sk.add_slide(prs)
    sk.set_page_title(s2, 0.65, 0.50, 8.0, 0.60, "第二页", pal, size_pt=26)
    sk.add_rect(s2, 0.65, 1.70, 3.0, 1.40, fill_color=pal.tint)
    sk.add_oval(s2, 4.00, 1.70, 1.20, 1.20, fill_color=pal.primary)
    sk.add_pill(s2, 5.60, 1.80, 1.60, 0.40, "标签", pal.accent_bg, pal.accent_text, palette=pal)
    sk.add_table(s2, ["甲", "乙"], [["a", "b"], ["c", "d"]],
                 0.65, 3.40, 6.00, h=1.60, palette=pal)
    sk.add_notes(s2, "第二页备注")

    prs.save(path)
    return path, pal


class TestPalettes(unittest.TestCase):
    def test_all_palettes_pass_wcag(self):
        # verify_all_palettes returns a list of failures; empty == all pass
        self.assertEqual(sk.verify_all_palettes(), [])

    def test_contrast_helper(self):
        self.assertAlmostEqual(sk.contrast_ratio((0, 0, 0), (255, 255, 255)), 21.0, places=1)
        self.assertAlmostEqual(sk.contrast_ratio((255, 255, 255), (255, 255, 255)), 1.0, places=2)

    def test_palette_ink_on_canvas(self):
        for name in sk.PALETTES:
            pal = sk.get_palette(name)
            self.assertGreaterEqual(sk.contrast_ratio(pal.ink_body, pal.canvas), 4.5, name)


class TestTextMath(unittest.TestCase):
    def test_estimate_grows_with_length(self):
        short = sk.estimate_text_lines("短句", 16, 2.0)
        long_ = sk.estimate_text_lines("短句" * 30, 16, 2.0)
        self.assertGreaterEqual(long_, short)
        self.assertGreater(long_, 1)

    def test_estimate_wider_box_fewer_lines(self):
        self.assertGreaterEqual(sk.estimate_text_lines("中文测试" * 8, 16, 1.5),
                                sk.estimate_text_lines("中文测试" * 8, 16, 6.0))

    def test_estimate_height_in(self):
        h = sk.estimate_text_height_in("中文测试" * 10, 18, 5.0, line_spacing=1.5)
        self.assertGreater(h, 0.3)

    def test_shared_char_width(self):
        # slide_kit owns the width table; lint delegates to it
        self.assertAlmostEqual(sk.char_em_width("中"), 1.0)
        self.assertAlmostEqual(lp._char_em_width("中"), sk.char_em_width("中"))


class TestGrid(unittest.TestCase):
    def test_frame_edges(self):
        g = sk.Grid()
        self.assertAlmostEqual(g.x(0), 0.65)
        self.assertAlmostEqual(g.x(g.cols + 1), 12.68, places=6)

    def test_span_stays_inside_frame(self):
        g = sk.Grid()
        x, w = g.span(1, 12)
        self.assertAlmostEqual(x, 0.65)
        self.assertLessEqual(x + w, 12.68 + 1e-6)

    def test_columns_separated_by_gutter(self):
        g = sk.Grid()
        gap = g.x(3) - (g.x(2) + g.col_w)
        self.assertAlmostEqual(gap, g.gutter, places=6)

    def test_invalid_span_raises(self):
        with self.assertRaises(ValueError):
            sk.Grid().span(12, 2)


class TestPageLifecycle(_TmpCase):
    def test_title_placeholder_populated(self):
        pal = sk.get_palette("executive_slate")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs)
        sk.set_page_title(s, 0.65, 0.5, 8.0, 0.6, "占位符标题", pal, size_pt=28)
        self.assertIsNotNone(s.shapes.title)
        self.assertEqual(s.shapes.title.text_frame.text, "占位符标题")

    def test_mode_inherited_onto_slide(self):
        prs = sk.new_presentation(palette=sk.get_palette(), mode="presenting")
        s = sk.add_slide(prs)
        self.assertEqual(s._taste_mode, "presenting")

    def test_chrome_follows_deck_mode(self):
        pal = sk.get_palette("executive_slate")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs)
        sk.add_chrome(s, 1, 3, "", "标题", "页脚", pal)   # mode=None -> inherit presenting
        from pptx import Presentation
        prs.save(self.path("mode.pptx"))
        prs2 = Presentation(self.path("mode.pptx"))
        run = prs2.slides[0].shapes.title.text_frame.paragraphs[0].runs[0]
        self.assertAlmostEqual(run.font.size.pt, 28.0, places=1)

    def test_notes_written(self):
        build_deck(self.path("deck.pptx"))
        from pptx import Presentation
        prs = Presentation(self.path("deck.pptx"))
        self.assertEqual(prs.slides[0].notes_slide.notes_text_frame.text, "第一页备注")

    def test_build_and_reopen(self):
        build_deck(self.path("deck.pptx"))
        from pptx import Presentation
        prs = Presentation(self.path("deck.pptx"))
        self.assertEqual(len(prs.slides), 2)
        self.assertGreater(len(prs.slides[1].shapes), 3)

    def test_table_cells_have_explicit_fill(self):
        build_deck(self.path("deck.pptx"))
        from pptx import Presentation
        prs = Presentation(self.path("deck.pptx"))
        table = [sh for sh in prs.slides[1].shapes if sh.has_table][0].table
        cell = table.cell(1, 0)
        self.assertEqual(cell.fill.type, 1)  # solid, not the default blue theme


class TestLint(_TmpCase):
    def _lint(self, path, **kw):
        return _quiet(lp.lint_presentation, path, **kw)

    def test_clean_deck_passes(self):
        build_deck(self.path("deck.pptx"), mode="reading")
        errors, _warn = self._lint(self.path("deck.pptx"), mode="reading")
        self.assertEqual(errors, 0)

    def test_flags_overflow(self):
        pal = sk.get_palette("swiss_minimal")
        prs = sk.new_presentation(palette=pal, mode="reading")
        s = sk.add_slide(prs)
        sk.add_textbox(s, 0.65, 1.0, 0.9, 0.5, "这是一段必然溢出的小框长文本" * 6,
                       font_name=pal.font_body, size_pt=40, color=pal.ink_body, palette=pal)
        prs.save(self.path("bad.pptx"))
        errors, _warn = self._lint(self.path("bad.pptx"), mode="reading")
        self.assertGreater(errors, 0)

    def test_flags_offcanvas_text(self):
        pal = sk.get_palette("swiss_minimal")
        prs = sk.new_presentation(palette=pal, mode="reading")
        s = sk.add_slide(prs)
        sk.add_textbox(s, 13.0, 1.0, 2.0, 0.6, "越界文本",
                       font_name=pal.font_body, size_pt=12, color=pal.ink_body, palette=pal)
        prs.save(self.path("off.pptx"))
        errors, _warn = self._lint(self.path("off.pptx"), mode="reading")
        self.assertGreater(errors, 0)

    def test_picture_alt_text_warning(self):
        img = _png(self.path("a.png"))
        pal = sk.get_palette("forest_stone")
        prs = sk.new_presentation(palette=pal, mode="reading")
        s = sk.add_slide(prs)
        sk.add_notes(s, "有备注，排除备注告警干扰")
        sk.add_picture_fit(s, img, 0.65, 1.6, 3.0, 3.0, alt_text="")  # explicit empty alt
        prs.save(self.path("pic.pptx"))
        _e, warn = self._lint(self.path("pic.pptx"), mode="reading", check_alt_text=True,
                              return_messages=True)
        self.assertTrue(any("alt" in w.lower() for w in warn), warn)

    def test_empty_title_placeholder_warns(self):
        pal = sk.get_palette("forest_stone")
        prs = sk.new_presentation(palette=pal, mode="reading")
        s = sk.add_slide(prs)                     # title layout, never filled
        sk.add_notes(s, "备注")
        prs.save(self.path("ph.pptx"))
        _e, warn = self._lint(self.path("ph.pptx"), mode="reading", return_messages=True)
        self.assertTrue(any("placeholder" in w.lower() for w in warn), warn)

    def test_filled_blocks_count_toward_budget(self):
        # Both borderless tint washes and bordered cards read as blocks, so both count.
        pal = sk.get_palette("forest_stone")
        for suffix, border in (("tint", None), ("boxed", pal.hairline)):
            prs = sk.new_presentation(palette=pal, mode="reading")
            s = sk.add_slide(prs, use_title_layout=False)
            for i in range(7):
                sk.add_rect(s, 0.7 + i * 1.7, 2.0, 1.5, 1.5,
                            fill_color=pal.tint, line_color=border)
            prs.save(self.path(f"{suffix}.pptx"))
            errors, _warn = self._lint(self.path(f"{suffix}.pptx"), mode="reading", strict_boxes=True)
            self.assertGreater(errors, 0, suffix)

    def test_box_advice_does_not_recommend_tint(self):
        pal = sk.get_palette("forest_stone")
        prs = sk.new_presentation(palette=pal, mode="reading")
        s = sk.add_slide(prs, use_title_layout=False)
        for i in range(7):
            sk.add_rect(s, 0.7 + i * 1.7, 2.0, 1.5, 1.5, fill_color=pal.tint)
        prs.save(self.path("advice.pptx"))
        errors, _warn = self._lint(self.path("advice.pptx"), mode="reading",
                                   strict_boxes=True, return_messages=True)
        self.assertTrue(errors)
        self.assertFalse(any("tint" in e for e in errors), errors)


class TestRefinements(_TmpCase):
    """Chrome return value, table hierarchy/style, dark surfaces, mode inheritance,
    and agreement between the authored estimator and the linter."""

    def test_chrome_returns_content_start_y(self):
        pal = sk.get_palette("forest_stone")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s1 = sk.add_slide(prs)
        y_short = sk.add_chrome(s1, 1, 3, "章节", "单行标题", "页脚", pal)
        s2 = sk.add_slide(prs)
        y_long = sk.add_chrome(s2, 2, 3, "章节", "一个足够长到必然折成两行的大标题文本" * 2, "页脚", pal)
        self.assertIsInstance(y_short, float)
        self.assertGreaterEqual(y_short, 1.30)
        self.assertGreater(y_long, y_short)   # wrapped title pushes body down

    def test_table_header_not_smaller_than_body(self):
        pal = sk.get_palette("forest_stone")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs)
        sk.add_table(s, ["项目", "值"], [["甲", "一"], ["乙", "二"]], 0.65, 1.6, 6.0, palette=pal)
        prs.save(self.path("tbl.pptx"))
        from pptx import Presentation
        table = [sh for sh in Presentation(self.path("tbl.pptx")).slides[0].shapes
                 if sh.has_table][0].table
        hdr = table.cell(0, 0).text_frame.paragraphs[0].runs[0].font.size.pt
        body = table.cell(1, 0).text_frame.paragraphs[0].runs[0].font.size.pt
        self.assertGreaterEqual(hdr, body)
        self.assertGreaterEqual(body, sk.TOKENS["modes"]["presenting"]["body_min_pt"])

    def test_table_drops_blue_theme_style(self):
        pal = sk.get_palette("forest_stone")
        prs = sk.new_presentation(palette=pal, mode="reading")
        s = sk.add_slide(prs)
        sk.add_table(s, ["甲", "乙"], [["a", "b"]], 0.65, 1.6, 5.0, palette=pal)
        prs.save(self.path("tbl2.pptx"))
        from pptx import Presentation
        from pptx.oxml.ns import qn
        table = [sh for sh in Presentation(self.path("tbl2.pptx")).slides[0].shapes
                 if sh.has_table][0].table
        style_id = table._tbl.tblPr.find(qn("a:tableStyleId")).text
        self.assertEqual(style_id, "{2D5ABB26-0587-4C30-8999-92F81FD0307C}")

    def test_dark_table_uses_dark_surfaces(self):
        pal = sk.get_palette("forest_stone")
        prs = sk.new_presentation(palette=pal, mode="reading")
        s = sk.add_slide(prs)
        sk.add_table(s, ["甲", "乙"], [["a", "b"]], 0.65, 1.6, 5.0, palette=pal, dark=True)
        prs.save(self.path("tbl3.pptx"))
        from pptx import Presentation
        table = [sh for sh in Presentation(self.path("tbl3.pptx")).slides[0].shapes
                 if sh.has_table][0].table
        self.assertEqual(table.cell(1, 0).fill.fore_color.rgb, pal.dark_card)

    def test_pill_and_seal_inherit_mode(self):
        pal = sk.get_palette("forest_stone")
        for mode, floor in (("presenting", 12.0), ("reading", 9.5)):
            prs = sk.new_presentation(palette=pal, mode=mode)
            s = sk.add_slide(prs, use_title_layout=False)
            sk.add_pill(s, 0.7, 1.5, 1.4, 0.4, "标签", pal.accent_bg, pal.accent_text, palette=pal)
            sk.add_seal(s, 2.4, 1.5, 0.55, "印", "章", pal.accent, pal.accent_text, palette=pal)
            prs.save(self.path(f"pill_{mode}.pptx"))
            from pptx import Presentation
            shapes = list(Presentation(self.path(f"pill_{mode}.pptx")).slides[0].shapes)
            pill = [sh for sh in shapes if sh.has_text_frame and sh.text_frame.text == "标签"][0]
            self.assertAlmostEqual(pill.text_frame.paragraphs[0].runs[0].font.size.pt, floor, places=1)
            seal = [sh for sh in shapes if sh.has_text_frame and "印" in sh.text_frame.text][0]
            self.assertGreaterEqual(seal.text_frame.paragraphs[0].runs[0].font.size.pt, floor - 0.01)

    def test_lint_and_kit_wrap_identically(self):
        pal = sk.get_palette("forest_stone")
        prs = sk.new_presentation(palette=pal, mode="reading")
        s = sk.add_slide(prs, use_title_layout=False)
        text = "The quick brown fox jumps over the lazy dog 二十四节气是古人测影定出的时间刻度"
        sk.add_textbox(s, 0.65, 1.0, 3.2, 1.2, text, font_name=pal.font_body,
                       size_pt=12, color=pal.ink_body, palette=pal)
        prs.save(self.path("wrap.pptx"))
        from pptx import Presentation
        shape = list(Presentation(self.path("wrap.pptx")).slides[0].shapes)[-1]
        para = shape.text_frame.paragraphs[0]
        n_lint, *_ = lp._estimate_paragraph_metrics(para, 3.2 * 72.0)
        self.assertEqual(n_lint, sk.estimate_text_lines(text, 12, 3.2))


class TestToolkitSurface(unittest.TestCase):
    REQUIRED = ["new_presentation", "add_slide", "set_page_title", "add_rect", "add_oval",
                "add_hairline", "add_textbox", "add_rich_paragraphs", "add_pill", "add_seal",
                "add_table", "add_picture_fit", "add_picture_cover", "add_scrim", "add_styled_frame", "detect_frame_inner_rect", "add_native_chart",
                "add_chrome", "add_notes", "estimate_text_lines", "estimate_text_height_in",
                "wrap_tokens", "char_em_width", "contrast_ratio", "send_to_back",
                "bring_to_front", "set_alt_text"]

    def test_primitives_present(self):
        for name in self.REQUIRED:
            self.assertTrue(hasattr(sk, name), f"missing primitive: {name}")

    def test_grid_present(self):
        self.assertTrue(hasattr(sk, "Grid"))

    def test_no_layout_builders(self):
        leftovers = [n for n in dir(sk) if n.startswith("layout_")]
        self.assertEqual(leftovers, [], f"layout catalog should be gone, found {leftovers}")


class TestScrim(_TmpCase):
    def test_scrim_directions_and_invalid(self):
        pal = sk.get_palette("modern_charcoal")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        for direction in ("left", "right", "top", "bottom", "full"):
            s = sk.add_slide(prs, use_title_layout=False)
            color = pal.dark_bg if direction != "full" else pal.dark_bg_hex
            pic = sk.add_scrim(s, color, opacity=0.72, direction=direction)
            self.assertIsNotNone(pic)
        with self.assertRaises(ValueError):
            sk.add_scrim(sk.add_slide(prs, use_title_layout=False), pal.dark_bg, direction="diagonal")

    def test_scrim_above_anchor_below_text_and_decorative(self):
        from PIL import ImageDraw
        from pptx.oxml.ns import qn

        pal = sk.get_palette("modern_charcoal")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        bg = _png(self.path("bg.png"), color=(24, 42, 72), size=(640, 360))
        fg = self.path("fg_rgba.png")
        im = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
        ImageDraw.Draw(im).ellipse((40, 40, 160, 160), fill=(59, 130, 246, 255))
        im.save(fg)

        bg_pic = sk.add_picture_cover(s, bg, 0, 0, 13.333, 7.5, to_back=True)
        txt = sk.add_textbox(s, 0.8, 2.2, 6.2, 1.8, "原生分层大标题",
                             font_name=pal.font_display, size_pt=36, color=pal.cream_light, bold=True, palette=pal)
        scrim_pic = sk.add_scrim(s, pal.dark_bg, opacity=0.75, direction="left", after_shape=bg_pic)
        sk.add_picture_fit(s, fg, 8.2, 1.5, 4.2, 4.2, alt_text="3D Hero")

        sp_ids = list(s.shapes._spTree)
        self.assertLess(sp_ids.index(bg_pic._element), sp_ids.index(scrim_pic._element))
        self.assertLess(sp_ids.index(scrim_pic._element), sp_ids.index(txt._element))
        self.assertEqual(scrim_pic.name, "scrim")
        cNvPr = scrim_pic._element.find(".//" + qn("p:cNvPr"))
        self.assertEqual(cNvPr.get("descr"), "")
        self.assertIn("decorative", cNvPr.xml)

        out = self.path("scrim_deck.pptx")
        prs.save(out)
        errs, warns = lp.lint_presentation(
            out, mode="presenting", strict_boxes=True, check_alt_text=True, return_messages=True
        )
        self.assertEqual(errs, [], f"unexpected lint errors: {errs}")
        self.assertFalse(any("scrim" in w.lower() or "Picture #1" in w for w in warns), f"unexpected scrim alt warn: {warns}")

    def test_scrim_ambiguous_anchor_raises(self):
        pal = sk.get_palette("modern_charcoal")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        bg = _png(self.path("bg1.png"), color=(20, 30, 40), size=(320, 180))
        fg = _png(self.path("fg1.png"), color=(200, 100, 50), size=(120, 120))
        sk.add_picture_cover(s, bg, 0, 0, 13.333, 7.5, to_back=True)
        sk.add_rect(s, 1.0, 1.0, 2.0, 1.0, fill_color=pal.primary)
        sk.add_picture_fit(s, fg, 8.0, 2.0, 2.0, 2.0)
        with self.assertRaises(ValueError):
            sk.add_scrim(s, pal.dark_bg, opacity=0.7)

    def test_required_opacity_meets_wcag_and_auto_fallback_warns(self):
        import warnings as py_warnings
        pal = sk.get_palette("modern_charcoal")
        bright_bg = _png(self.path("bright_bg.png"), color=(240, 240, 240), size=(640, 360))
        alpha = sk.required_scrim_opacity(bright_bg, (0.8, 2.0, 5.0, 2.0), pal.cream_light, pal.dark_bg)
        self.assertGreater(alpha, 0.5)
        blended = sk._mix_rgb((240, 240, 240), pal.dark_bg, alpha)
        self.assertGreaterEqual(sk.contrast_ratio(pal.cream_light, blended), 4.5)

        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        with py_warnings.catch_warnings(record=True) as caught:
            py_warnings.simplefilter("always")
            sk.add_scrim(s, pal.dark_bg, opacity="auto")
            self.assertTrue(any("falling back to 0.72" in str(w.message) for w in caught))

    def test_required_opacity_handles_mid_gray_text(self):
        pal = sk.get_palette("modern_charcoal")
        light_bg = _png(self.path("light_bg.png"), color=(220, 220, 220), size=(640, 360))
        mid_gray = (170, 170, 170)  # lum ~0.40 (<0.5), previously misclassified as dark text
        alpha = sk.required_scrim_opacity(light_bg, (0.8, 2.0, 5.0, 2.0), mid_gray, pal.dark_bg)
        self.assertGreater(alpha, 0.3)
        blended = sk._mix_rgb((220, 220, 220), pal.dark_bg, alpha)
        self.assertGreaterEqual(sk.contrast_ratio(mid_gray, blended), 4.5)

    def test_scrim_auto_directional_boost_and_rollback_on_error(self):
        pal = sk.get_palette("modern_charcoal")
        light_bg = _png(self.path("light_bg2.png"), color=(220, 220, 220), size=(640, 360))
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s1 = sk.add_slide(prs, use_title_layout=False)
        s2 = sk.add_slide(prs, use_title_layout=False)
        full_pic = sk.add_scrim(s1, pal.dark_bg, opacity="auto", direction="full",
                               bg_img=light_bg, text_rect=(0.8, 2.0, 5.7, 2.0), text_color=pal.cream_light)
        dir_pic = sk.add_scrim(s2, pal.dark_bg, opacity="auto", direction="left",
                              bg_img=light_bg, text_rect=(0.8, 2.0, 5.7, 2.0), text_color=pal.cream_light)
        with Image.open(__import__("io").BytesIO(full_pic.image.blob)) as im_f:
            a_full = im_f.getpixel((0, 0))[3]
        with Image.open(__import__("io").BytesIO(dir_pic.image.blob)) as im_d:
            a_dir = im_d.getpixel((0, 0))[3]
        self.assertGreater(a_dir, a_full)

        # Rollback check when add_scrim raises after inserting after a text element
        s3 = sk.add_slide(prs, use_title_layout=False)
        txt3 = sk.add_textbox(s3, 1.0, 1.0, 4.0, 1.0, "先存文本", font_name=pal.font_body, size_pt=18, color=pal.ink_body, palette=pal)
        before_count = len(s3.shapes)
        with self.assertRaises(ValueError):
            sk.add_scrim(s3, pal.dark_bg, opacity=0.7, after_shape=txt3)
        self.assertEqual(len(s3.shapes), before_count)


class TestValidateAssets(_TmpCase):
    def test_rejects_palette_and_la(self):
        import validate_assets as va
        from pathlib import Path

        la_img = self.path("la.png")
        Image.new("LA", (128, 128), (128, 0)).save(la_img)
        res_la = va.validate_one(Path(la_img), expect_rgba=True, expect_opaque=False, autocrop=False, pad=None, out_dir=None)
        self.assertFalse(res_la["ok"])
        self.assertTrue(any("not_true_rgba" in r for r in res_la["reasons"]))

        p_img = self.path("p.png")
        Image.new("RGBA", (128, 128), (0, 0, 0, 0)).convert("P").save(p_img)
        res_p = va.validate_one(Path(p_img), expect_rgba=True, expect_opaque=False, autocrop=False, pad=None, out_dir=None)
        self.assertFalse(res_p["ok"])
        self.assertTrue(any("not_true_rgba" in r for r in res_p["reasons"]))

    def test_border_band_transparency_catches_mid_edge_white(self):
        import validate_assets as va
        from pathlib import Path
        from PIL import ImageDraw

        # Corners transparent, but middle of all 4 edges blocked by opaque white bars
        im = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rectangle((20, 0, 180, 10), fill=(255, 255, 255, 255))
        d.rectangle((20, 190, 180, 200), fill=(255, 255, 255, 255))
        d.rectangle((0, 20, 10, 180), fill=(255, 255, 255, 255))
        d.rectangle((190, 20, 200, 180), fill=(255, 255, 255, 255))
        d.ellipse((60, 60, 140, 140), fill=(37, 99, 235, 255))
        p = self.path("mid_blocked.png")
        im.save(p)
        res = va.validate_one(Path(p), expect_rgba=True, expect_opaque=False, autocrop=False, pad=None, out_dir=None)
        self.assertFalse(res["ok"])
        self.assertTrue(any("opaque_border_likely_fake_transparency" in r for r in res["reasons"]))

    def test_no_inplace_overwrite_and_autocrop_glow_and_noop(self):
        import validate_assets as va
        from pathlib import Path
        from PIL import ImageDraw

        # Soft glow alpha=8 around core -> must not overwrite original, must preserve glow
        glow_path = Path(self.path("glow.png"))
        im = Image.new("RGBA", (256, 256), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rectangle((70, 70, 186, 186), fill=(37, 99, 235, 8))
        d.rectangle((90, 90, 166, 166), fill=(37, 99, 235, 255))
        im.save(glow_path)

        res = va.validate_one(glow_path, expect_rgba=True, expect_opaque=False, autocrop=True, pad=None, out_dir=None)
        self.assertTrue(res["ok"], res)
        self.assertTrue(res["written_path"].endswith("glow_clean.png"))
        self.assertTrue(Path(res["written_path"]).exists())
        with Image.open(glow_path) as gim:
            self.assertEqual(gim.size, (256, 256))
        self.assertGreaterEqual(res["autocrop"]["size"][0], 116)

        # Subject touching edge -> autocrop noop
        touch_path = Path(self.path("touch.png"))
        im_t = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
        ImageDraw.Draw(im_t).rectangle((0, 60, 120, 140), fill=(37, 99, 235, 255))
        im_t.save(touch_path)
        res_t = va.validate_one(touch_path, expect_rgba=True, expect_opaque=False, autocrop=True, pad=None, out_dir=None)
        self.assertTrue(res_t["autocrop"]["noop"])

    def test_aspect_accepts_1344x768_and_rejects_4_3(self):
        import validate_assets as va
        from pathlib import Path

        wide = Path(_png(self.path("wide_1344.png"), color=(20, 40, 80), size=(1344, 768)))
        res_w = va.validate_one(
            wide, expect_rgba=False, expect_opaque=True, autocrop=False, pad=None, out_dir=None,
            target_aspect=16 / 9, aspect_tol=0.035,
        )
        self.assertTrue(res_w["ok"], res_w)
        self.assertIsNotNone(res_w["crop_loss_pct"])
        self.assertLess(res_w["crop_loss_pct"], 3.5)

        ratio_43 = Path(_png(self.path("four_three.png"), color=(20, 40, 80), size=(800, 600)))
        res_43 = va.validate_one(
            ratio_43, expect_rgba=False, expect_opaque=True, autocrop=False, pad=None, out_dir=None,
            target_aspect=16 / 9, aspect_tol=0.035,
        )
        self.assertFalse(res_43["ok"])
        self.assertTrue(any("aspect_mismatch" in r for r in res_43["reasons"]))

    def test_warn_semi_opaque_border_and_glass_subject_not_failed(self):
        import validate_assets as va
        from pathlib import Path
        from PIL import ImageDraw

        # Light glass subject (bright interior + bright soft rim) should pass with no light_fringe_risk
        glass_p = Path(self.path("glass.png"))
        im_g = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
        d = ImageDraw.Draw(im_g)
        d.ellipse((45, 45, 155, 155), fill=(240, 245, 255, 40))
        d.ellipse((60, 60, 140, 140), fill=(230, 240, 255, 255))
        im_g.save(glass_p)
        res_g = va.validate_one(glass_p, expect_rgba=True, expect_opaque=False, autocrop=False, pad=None, out_dir=None)
        self.assertTrue(res_g["ok"], res_g)
        self.assertFalse(any("light_fringe_risk" in w for w in res_g["warnings"]))

        # Semi-opaque border fog on part of border -> pass ok=True with semi_opaque_border WARN
        fog_p = Path(self.path("fog.png"))
        im_f = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
        d_f = ImageDraw.Draw(im_f)
        d_f.rectangle((0, 0, 200, 6), fill=(200, 200, 200, 40))
        d_f.ellipse((60, 60, 140, 140), fill=(20, 40, 80, 255))
        im_f.save(fog_p)
        res_f = va.validate_one(fog_p, expect_rgba=True, expect_opaque=False, autocrop=False, pad=None, out_dir=None)
        self.assertTrue(res_f["ok"], res_f)
        self.assertTrue(any("semi_opaque_border" in w for w in res_f["warnings"]))

    def test_frosted_glass_frame_passes(self):
        import validate_assets as va
        from pathlib import Path
        from PIL import ImageDraw

        # Semi-transparent frosted glass frame (alpha=150 interior, no alpha>=200 pixels)
        frame_p = Path(self.path("frosted_frame.png"))
        im = Image.new("RGBA", (320, 200), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((24, 24, 296, 176), radius=18, fill=(255, 255, 255, 150), outline=(37, 99, 235, 180), width=3)
        im.save(frame_p)
        res = va.validate_one(frame_p, expect_rgba=True, expect_opaque=False, autocrop=True, pad=None, out_dir=None)
        self.assertTrue(res["ok"], res)


    def test_thin_hollow_frame_passes_and_kind_skips_crop(self):
        import validate_assets as va
        from pathlib import Path
        from PIL import ImageDraw

        # Thin hollow border: visible_ratio < 2% (3px border on 400x300 = ~1.7%), >= 400 px
        thin_p = Path(self.path("thin_hollow.png"))
        im = Image.new("RGBA", (400, 300), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((28, 28, 372, 272), radius=12, outline=(37, 99, 235, 220), width=3)
        im.save(thin_p)
        res = va.validate_one(
            thin_p, expect_rgba=True, expect_opaque=False, autocrop=True, pad=None, out_dir=None, kind="styled_frame"
        )
        self.assertTrue(res["ok"], res)
        self.assertTrue(res["autocrop"]["noop"])
        self.assertEqual(res["autocrop"]["reason"], "kind_styled_frame_preserves_outer_margin")


class TestStyledFrame(_TmpCase):
    def test_styled_frame_auto_inner_and_backdrop_lints_clean(self):
        from PIL import ImageDraw
        from pptx.oxml.ns import qn

        pal = sk.get_palette("chinese_editorial")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        frame_p = self.path("hollow_frame.png")
        im = Image.new("RGBA", (500, 400), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((30, 30, 470, 370), radius=18, outline=(140, 62, 47, 235), width=6)
        im.save(frame_p)

        il, it, iw, ih = sk.add_styled_frame(s, frame_p, 1.0, 1.5, 5.0, 4.0, backdrop_color=pal.card)
        self.assertGreater(iw, 3.8)
        self.assertGreater(ih, 2.8)
        sk.add_textbox(s, il, it, iw, ih, "镂空边框 + 原生垫底 + 框内可编辑中文",
                       font_name=pal.font_body, size_pt=18, color=pal.ink_body, palette=pal)

        shapes = list(s.shapes)
        # backdrop rect inserted right before styled_frame pic
        self.assertEqual(shapes[1].name, "styled_frame")
        cNvPr = shapes[1]._element.find(".//" + qn("p:cNvPr"))
        self.assertEqual(cNvPr.get("descr"), "")
        self.assertIn("decorative", cNvPr.xml)

        out = self.path("styled_frame.pptx")
        prs.save(out)
        errs, warns = lp.lint_presentation(
            out, mode="presenting", strict_boxes=True, check_alt_text=True, return_messages=True
        )
        self.assertEqual(errs, [], f"unexpected lint errors: {errs}")
        self.assertFalse(any("styled_frame" in w or "Picture #" in w for w in warns), f"unexpected alt warn: {warns}")

    def test_styled_frame_aspect_mismatch_and_invalid_inset_raises(self):
        pal = sk.get_palette("chinese_editorial")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        frame_p = _png(self.path("f.png"), color=(255, 255, 255), size=(400, 300))
        with self.assertRaises(ValueError):
            sk.add_styled_frame(s, frame_p, 1.0, 1.0, 6.0, 2.0)  # 4:3 into 3:1 slot
        with self.assertRaises(ValueError):
            sk.add_styled_frame(s, frame_p, 1.0, 1.0, 4.0, 3.0, inset_ratio=0.5)

    def test_styled_frame_with_alt_text_not_decorative(self):
        from pptx.oxml.ns import qn

        pal = sk.get_palette("chinese_editorial")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        frame_p = _png(self.path("f_alt.png"), color=(255, 255, 255), size=(400, 300))
        sk.add_styled_frame(s, frame_p, 1.0, 1.0, 4.0, 3.0, alt_text="Custom frame")
        cNvPr = list(s.shapes)[0]._element.find(".//" + qn("p:cNvPr"))
        self.assertEqual(cNvPr.get("descr"), "Custom frame")
        self.assertNotIn("decorative", cNvPr.xml)

    def test_styled_frame_above_text_flagged_by_lint(self):
        pal = sk.get_palette("chinese_editorial")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        frame_p = _png(self.path("f2.png"), color=(255, 255, 255), size=(400, 250))
        sk.add_textbox(s, 1.3, 1.8, 4.0, 2.0, "被框遮挡的文字",
                       font_name=pal.font_body, size_pt=18, color=pal.ink_body, palette=pal)
        sk.add_styled_frame(s, frame_p, 1.0, 1.5, 5.0, 3.2)
        out = self.path("bad_order.pptx")
        prs.save(out)
        errs, _ = lp.lint_presentation(out, mode="presenting", return_messages=True)
        self.assertTrue(any("occludes textbox" in e for e in errs), f"expected occlusion error, got: {errs}")

    def test_detect_inner_rect_avoids_corner_ornaments(self):
        from PIL import ImageDraw

        # 400x300 hollow frame with thick 60x60 corner ornaments and open mid-edges
        p = self.path("corners_only.png")
        im = Image.new("RGBA", (400, 300), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        for box in ((0, 0, 60, 60), (340, 0, 400, 60), (0, 240, 60, 300), (340, 240, 400, 300)):
            d.rectangle(box, fill=(140, 62, 47, 255))
        im.save(p)
        rect = sk.detect_frame_inner_rect(p)
        self.assertIsNotNone(rect)
        lf, tf, rf, bf = rect
        self.assertGreaterEqual(lf, 60.0 / 400.0)
        self.assertGreaterEqual(tf, 60.0 / 300.0)
        self.assertLessEqual(rf, 340.0 / 400.0)
        self.assertLessEqual(bf, 240.0 / 300.0)

    def test_presenting_density_and_consecutive_text_only_warnings(self):
        pal = sk.get_palette("chinese_editorial")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        dense_text = "二十四节气是中国古人观察太阳周年运动形成的知识体系，凝聚着顺应天时的农耕智慧与东方哲学。" * 5
        short_text = "二十四节气凝聚着顺应天时的农耕智慧与东方时间哲学，构成中华文明独特的季节叙事与生活节律，至今仍深刻影响着中国人的饮食起居与文化记忆。"
        for idx, body in enumerate((dense_text, short_text, short_text), 1):
            s = sk.add_slide(prs)
            sk.set_slide_bg(s, pal.canvas)
            sk.set_page_title(s, 0.65, 0.45, 10.0, 0.6, f"第{idx}页标题", pal, size_pt=26)
            sk.add_textbox(s, 0.65, 1.4, 11.5, 4.8, body,
                           font_name=pal.font_body, size_pt=18, color=pal.ink_body, palette=pal)
            sk.add_notes(s, "演讲备注")
        out = self.path("dense_pacing.pptx")
        prs.save(out)
        errs, warns = lp.lint_presentation(out, mode="presenting", return_messages=True)
        self.assertEqual(errs, [], f"expected advisory warnings only, got errors: {errs}")
        self.assertTrue(any("High text density for presenting mode" in w for w in warns), f"got: {warns}")
        self.assertTrue(any("consecutive text-only content slides" in w for w in warns), f"got: {warns}")

    def test_builtin_style_library_and_slicer(self):
        import slice_asset_sheet as sas

        presets = [
            "handdrawn_notebook", "keynote_glass_3d", "executive_minimal", "editorial_swiss",
            "oriental_ink", "academic_clean", "warm_paper_flat", "dark_cyber_dash",
            "claymorphism_3d", "isometric_tech", "chalkboard_lecture", "blueprint_engineering",
            "bauhaus_geometric", "neo_pop_bento",
        ]
        for pid in presets:
            info = sas.resolve_preset_assets(pid)
            self.assertIsNotNone(info["style_ref"], f"missing style_ref for {pid}")
            self.assertIsNotNone(info["asset_sheet"], f"missing asset_sheet for {pid}")
            self.assertEqual(len(info["text_frames"]), 6, f"expected 6 SVG frames for {pid}")

        out = self.path("sliced_icon.png")
        sas.extract_sheet_icon("handdrawn_notebook", 1, out)
        with Image.open(out) as im:
            self.assertEqual(im.mode, "RGBA")
            self.assertGreater(im.size[0], 100)
            self.assertGreater(im.size[1], 100)

    def test_add_svg_frame_stretches_and_lints_clean(self):
        import xml.etree.ElementTree as ET
        import slice_asset_sheet as sas

        svg_p = sas.resolve_preset_assets("oriental_ink")["text_frames"][0]
        root = ET.parse(svg_p).getroot()
        self.assertIn("viewBox", root.attrib)

        pal = sk.get_palette("chinese_editorial")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        sk.set_slide_bg(s, pal.canvas)
        il, it, iw, ih = sk.add_svg_frame(s, svg_p, 1.0, 1.5, 6.2, 2.8, stretch=True, backdrop_color=pal.card)
        sk.add_textbox(s, il, it, iw, ih, "SVG 矢量边框自主拉伸 + 原生可编辑中文",
                       font_name=pal.font_body, size_pt=18, color=pal.ink_body, palette=pal)
        sk.add_notes(s, "备注")
        out = self.path("svg_frame_deck.pptx")
        prs.save(out)
        errs, _ = lp.lint_presentation(out, mode="presenting", strict_boxes=True, return_messages=True)
        self.assertEqual(errs, [], f"expected 0 lint errors, got: {errs}")


class TestSvgEngineAndRoundtrip(_TmpCase):
    def test_all_126_svg_icons_present_and_resolved(self):
        import slice_asset_sheet as sas

        presets = [
            "keynote_glass_3d", "editorial_swiss", "executive_minimal", "handdrawn_notebook",
            "oriental_ink", "academic_clean", "warm_paper_flat", "dark_cyber_dash",
            "claymorphism_3d", "isometric_tech", "chalkboard_lecture", "blueprint_engineering",
            "bauhaus_geometric", "neo_pop_bento",
        ]
        total = 0
        for pid in presets:
            info = sas.resolve_preset_assets(pid)
            self.assertEqual(len(info["icons"]), 9, f"expected 9 SVG icons for {pid}")
            total += len(info["icons"])
        self.assertEqual(total, 126)

    def test_add_svg_icon_creates_native_drawingml_group(self):
        import slice_asset_sheet as sas
        from pptx import Presentation

        icon_p = sas.resolve_preset_assets("academic_clean")["icons"][0]
        pal = sk.get_palette("chinese_editorial")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        sk.set_slide_bg(s, pal.canvas)
        grp = sk.add_svg_icon(s, icon_p, 1.0, 1.5, size=0.64, color=pal.primary, group=True, alt_text="icon_test")
        self.assertTrue(grp.tag.endswith("grpSp"))
        out = self.path("svg_icon_deck.pptx")
        prs.save(out)
        reopened = Presentation(out)
        xml_str = reopened.slides[0]._element.xml
        self.assertIn("custGeom", xml_str)
        self.assertIn("grpSp", xml_str)

    def test_add_svg_diagram_compiles_shapes_and_text(self):
        from pptx import Presentation

        svg_str = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 200">'
            '<rect x="10" y="20" width="160" height="80" rx="12" fill="#2A6351"/>'
            '<circle cx="280" cy="60" r="35" fill="#C45C3E"/>'
            '<text x="90" y="65" font-size="18" fill="#FFFFFF" text-anchor="middle">节点A</text>'
            '</svg>'
        )
        pal = sk.get_palette("chinese_editorial")
        prs = sk.new_presentation(palette=pal, mode="presenting")
        s = sk.add_slide(prs, use_title_layout=False)
        sk.add_svg_diagram(s, svg_str, 1.0, 1.5, 6.0, 3.0, palette=pal)
        out = self.path("svg_diagram.pptx")
        prs.save(out)
        reopened = Presentation(out)
        texts = [sh.text_frame.text for sh in reopened.slides[0].shapes if sh.has_text_frame]
        self.assertIn("节点A", texts)
        self.assertIn("custGeom", reopened.slides[0]._element.xml)

    def test_roundtrip_export_and_selective_apply(self):
        import roundtrip_pptx as rt
        from pptx import Presentation

        base_p = self.path("base.pptx")
        build_deck(base_p, mode="presenting")
        svg_dir = self.path("svg_pages")
        exported = rt.export_pptx_to_svg(base_p, svg_dir)
        self.assertEqual(len(exported), 2)

        # Modify slide 2 SVG text, leave slide 1 untouched
        s2_svg = exported[1]
        txt = open(s2_svg, encoding="utf-8").read()
        txt = txt.replace("第二页", "已往返更新的第二页")
        with open(s2_svg, "w", encoding="utf-8") as f:
            f.write(txt)

        patched_p = self.path("patched.pptx")
        rt.roundtrip_svg_to_pptx(base_p, svg_dir, patched_p, slides=[2])
        reopened = Presentation(patched_p)
        s1_texts = [sh.text_frame.text for sh in reopened.slides[0].shapes if sh.has_text_frame]
        s2_texts = [sh.text_frame.text for sh in reopened.slides[1].shapes if sh.has_text_frame]
        self.assertTrue(any("测试标题" in t for t in s1_texts))
        self.assertTrue(any("已往返更新的第二页" in t for t in s2_texts))


if __name__ == "__main__":
    unittest.main(verbosity=2)
