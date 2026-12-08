"""
Optional 'seminar' template (研究生组会文献汇报 / 现代学术卡片版) for academic-ppt-style (v4).

v4 Restrained Academic Aesthetic (1:1 calibrated to IMG_0348..IMG_0356):
1. Strict 90% Solid + 2 Subtle Linear Gradients discipline:
   - SOLID primary academic navy (#084081) for cover/TOC/ending backgrounds, ALL number squares,
     ALL step circles, ALL status pills, ALL bottom label blocks, ALL chevron arrows, and
     top/bottom full-width banners (zero plastic 2007-style button gradients!).
   - SUBTLE linear gradient ONLY in 2 places:
     (a) Ultra-soft ice-blue -> white fade behind slide header titles.
     (b) Gentle left-to-right gradient on wide module title ribbons (#084081 -> #4A83BF -> #DCE8F6).
2. Clean modern sans-serif UI typography (Microsoft YaHei + Segoe UI) for badges, headers, KPIs,
   and cards — eliminating the visual clash of thin serif numbers inside flat modern cards.
3. Crisp pure-white large containers + 0.75pt subtle borders; light tint strictly for small boxes/pills.
4. Sharp/micro-rounded academic corners (2-4px), thick interlocked staircase chevrons, and dedicated
   large-KPI data card component (`add_kpi_card`).

All existing 'formal' and 'concise' modes remain 100% untouched.
"""

from __future__ import annotations

import copy
import math
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Optional, Sequence, Tuple

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


@dataclass(frozen=True)
class SeminarTheme:
    name: str
    label_zh: str
    primary: RGBColor        # 沉稳学院主色（纯色核心）
    primary_dark: RGBColor   # 深阶（仅极少数暗部点缀）
    mid: RGBColor            # 阶梯第3级 / 流程连接线
    light_mid: RGBColor      # 阶梯第2级
    pale: RGBColor           # 阶梯第1级
    grad_mid: RGBColor       # 宽标题条渐变中段（不发黑、不发艳）
    grad_end: RGBColor       # 宽标题条右端柔和淡出色
    header_fade: RGBColor    # 页眉淡冰蓝渐隐起点
    tint: RGBColor           # 极淡灰蓝底（仅用于紧凑小格子/胶囊/导语条）
    tint_alt: RGBColor       # 极微灰白底（仅用于窄任务小卡）
    border: RGBColor         # 0.75pt 细灰蓝边框
    dashed_border: RGBColor  # 0.9pt 蓝灰虚线边框
    divider: RGBColor        # 0.75pt 页眉/内部分隔细线


SEMINAR_THEMES: Dict[str, SeminarTheme] = {
    "blue": SeminarTheme(
        name="blue",
        label_zh="学术蓝",
        primary=RGBColor(0x08, 0x40, 0x81),
        primary_dark=RGBColor(0x06, 0x31, 0x64),
        mid=RGBColor(0x3B, 0x75, 0xB5),
        light_mid=RGBColor(0x7F, 0xA6, 0xD1),
        pale=RGBColor(0xB8, 0xCC, 0xE4),
        grad_mid=RGBColor(0x4A, 0x83, 0xBF),
        grad_end=RGBColor(0xDC, 0xE8, 0xF6),
        header_fade=RGBColor(0xE2, 0xEC, 0xF7),
        tint=RGBColor(0xF1, 0xF5, 0xFA),
        tint_alt=RGBColor(0xF6, 0xF9, 0xFC),
        border=RGBColor(0xC5, 0xD5, 0xE8),
        dashed_border=RGBColor(0x7A, 0x9B, 0xBF),
        divider=RGBColor(0xD0, 0xDC, 0xE8),
    ),
    "green": SeminarTheme(
        name="green",
        label_zh="雅典绿",
        primary=RGBColor(0x00, 0x58, 0x32),
        primary_dark=RGBColor(0x00, 0x3D, 0x22),
        mid=RGBColor(0x2A, 0x7E, 0x56),
        light_mid=RGBColor(0x6D, 0xAE, 0x8E),
        pale=RGBColor(0xB2, 0xD6, 0xC4),
        grad_mid=RGBColor(0x3E, 0x8F, 0x68),
        grad_end=RGBColor(0xD8, 0xEC, 0xE2),
        header_fade=RGBColor(0xE2, 0xF2, 0xEA),
        tint=RGBColor(0xF0, 0xF7, 0xF3),
        tint_alt=RGBColor(0xF6, 0xFA, 0xF8),
        border=RGBColor(0xBD, 0xDA, 0xCC),
        dashed_border=RGBColor(0x6C, 0x9E, 0x85),
        divider=RGBColor(0xCA, 0xDF, 0xD4),
    ),
    "purple": SeminarTheme(
        name="purple",
        label_zh="品质紫",
        primary=RGBColor(0x66, 0x08, 0x74),
        primary_dark=RGBColor(0x47, 0x05, 0x52),
        mid=RGBColor(0x8D, 0x3E, 0x9A),
        light_mid=RGBColor(0xB8, 0x7B, 0xC2),
        pale=RGBColor(0xDA, 0xB8, 0xE0),
        grad_mid=RGBColor(0x98, 0x4E, 0xA4),
        grad_end=RGBColor(0xEC, 0xDC, 0xF0),
        header_fade=RGBColor(0xF2, 0xE6, 0xF5),
        tint=RGBColor(0xF7, 0xF1, 0xF9),
        tint_alt=RGBColor(0xFA, 0xF6, 0xFB),
        border=RGBColor(0xD9, 0xC4, 0xDF),
        dashed_border=RGBColor(0xA1, 0x78, 0xAC),
        divider=RGBColor(0xE2, 0xD2, 0xE6),
    ),
    "red": SeminarTheme(
        name="red",
        label_zh="端庄红",
        primary=RGBColor(0x8B, 0x00, 0x12),
        primary_dark=RGBColor(0x63, 0x00, 0x0D),
        mid=RGBColor(0xB3, 0x38, 0x47),
        light_mid=RGBColor(0xD4, 0x7D, 0x88),
        pale=RGBColor(0xEA, 0xBC, 0xC2),
        grad_mid=RGBColor(0xBC, 0x4A, 0x58),
        grad_end=RGBColor(0xF4, 0xDC, 0xDF),
        header_fade=RGBColor(0xF8, 0xE8, 0xEA),
        tint=RGBColor(0xFB, 0xF2, 0xF3),
        tint_alt=RGBColor(0xFD, 0xF7, 0xF8),
        border=RGBColor(0xE4, 0xC3, 0xC8),
        dashed_border=RGBColor(0xBC, 0x77, 0x80),
        divider=RGBColor(0xE8, 0xCE, 0xD1),
    ),
}

WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x1A, 0x1A, 0x1A)
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
UI_SANS_EN = "Segoe UI"


def get_seminar_theme(name: str = "blue") -> SeminarTheme:
    if name not in SEMINAR_THEMES:
        raise ValueError(f"Unknown seminar theme '{name}'. Choose from {list(SEMINAR_THEMES.keys())}.")
    return SEMINAR_THEMES[name]


def _apply_linear_gradient(shape, stops: Sequence[Tuple[int, RGBColor]], angle_deg: float = 0.0):
    """Apply crisp native OOXML linear gradient fill (0 deg = left-to-right) with zero shadows."""
    spPr = shape._element.find(qn("p:spPr"))
    if spPr is None:
        return
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill"):
        old = spPr.find(qn(tag))
        if old is not None:
            spPr.remove(old)

    grad = OxmlElement("a:gradFill")
    grad.set("rotWithShape", "1")
    gsLst = OxmlElement("a:gsLst")
    for pos_pct, rgb in stops:
        gs = OxmlElement("a:gs")
        gs.set("pos", str(int(pos_pct * 1000)))
        clr = OxmlElement("a:srgbClr")
        clr.set("val", f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}")
        gs.append(clr)
        gsLst.append(gs)
    grad.append(gsLst)

    lin = OxmlElement("a:lin")
    lin.set("ang", str(int(angle_deg * 60000)))
    lin.set("scaled", "1")
    grad.append(lin)

    insert_before = None
    for child in spPr:
        if child.tag in (qn("a:ln"), qn("a:effectLst"), qn("a:scene3d"), qn("a:sp3d")):
            insert_before = child
            break
    if insert_before is not None:
        spPr.insert(list(spPr).index(insert_before), grad)
    else:
        spPr.append(grad)


class SeminarMixin:
    """Mixin adding the optional 'seminar' template pages and modular components to StyleDeck."""

    def _theme(self) -> SeminarTheme:
        return getattr(self, "seminar_theme", SEMINAR_THEMES["blue"])

    def _sem_en(self) -> str:
        """Modern sans-serif English/digit font for clean flat seminar UI."""
        return UI_SANS_EN

    def _fill_ribbon_gradient(self, shape):
        """Gentle, restrained left-to-right gradient ONLY for module title ribbons."""
        th = self._theme()
        _apply_linear_gradient(shape, [(0, th.primary), (58, th.grad_mid), (100, th.grad_end)], angle_deg=0.0)

    def _fit_card_metrics(
        self,
        lines: Sequence[str],
        avail_w_in: float,
        avail_h_in: float,
        base_pt: float = 15.0,
        base_ls: float = 1.40,
        base_sa: float = 8.0,
        min_pt: float = 12.5,
        auto_expand: bool = True,
    ) -> Tuple[float, float, float]:
        from ppt_style_kit import _strip_markup

        if not lines or avail_w_in <= 0.4 or avail_h_in <= 0.3:
            return base_pt, base_ls, base_sa

        def est_height(pt: float, ls: float, sa: float) -> float:
            eff_w = max(0.3, avail_w_in - 0.14)
            chars_per_line = max(4.0, (eff_w * 72.0) / (pt * 1.06))
            total_lines = 0
            for raw in lines:
                plain = _strip_markup(raw)
                w_units = sum(1.0 if ord(ch) > 127 else 0.56 for ch in plain)
                total_lines += max(1, math.ceil((w_units + 1.4) / chars_per_line))
            line_h_in = (pt * ls) / 72.0
            gaps_in = max(0, len(lines) - 1) * (sa / 72.0)
            return total_lines * line_h_in + gaps_in

        if auto_expand:
            h0 = est_height(base_pt, base_ls, base_sa)
            if h0 < avail_h_in * 0.56:
                cand_pt = min(16.5, base_pt + 1.0)
                cand_ls = min(1.50, base_ls + 0.08)
                cand_sa = min(15.0, base_sa + 5.0)
                if est_height(cand_pt, cand_ls, cand_sa) <= avail_h_in * 0.86:
                    return cand_pt, cand_ls, cand_sa

        tiers = [
            (base_pt, base_ls, base_sa),
            (max(min_pt, base_pt - 0.8), min(base_ls, 1.30), min(base_sa, 6.0)),
            (max(min_pt, base_pt - 1.6), min(base_ls, 1.24), min(base_sa, 4.5)),
            (max(min_pt, base_pt - 2.2), min(base_ls, 1.18), min(base_sa, 3.5)),
            (min_pt, 1.14, 2.5),
        ]
        for pt, ls, sa in tiers:
            if est_height(pt, ls, sa) <= avail_h_in * 0.94:
                return pt, ls, sa
        return tiers[-1]

    def _apply_hanging_bullet(self, paragraph, bullet_color: Optional[RGBColor] = None):
        pPr = paragraph._p.get_or_add_pPr()
        pPr.set("marL", str(int(Inches(0.22))))
        pPr.set("indent", str(-int(Inches(0.18))))
        if bullet_color and paragraph.runs:
            first_run = paragraph.runs[0]
            if first_run.text in ("• ", "•"):
                first_run.font.color.rgb = bullet_color
            elif first_run.text.startswith("•"):
                rest = first_run.text[2:] if first_run.text.startswith("• ") else first_run.text[1:]
                first_run.text = "• " if first_run.text.startswith("• ") else "•"
                first_run.font.color.rgb = bullet_color
                if rest:
                    new_r = copy.deepcopy(first_run._r)
                    rPr = new_r.find(qn("a:rPr"))
                    if rPr is not None:
                        sf = rPr.find(qn("a:solidFill"))
                        if sf is not None:
                            rPr.remove(sf)
                        sf_new = OxmlElement("a:solidFill")
                        clr = OxmlElement("a:srgbClr")
                        clr.set("val", "1A1A1A")
                        sf_new.append(clr)
                        rPr.append(sf_new)
                    t_el = new_r.find(qn("a:t"))
                    if t_el is not None:
                        t_el.text = rest
                    first_run._r.addnext(new_r)

    def _add_institution_badge(self, slide, on_dark: bool = False, top: float = 0.20):
        logo_path = getattr(self, "logo_path", "")
        institution = getattr(self, "institution", "")
        if logo_path and Path(logo_path).exists():
            slide.shapes.add_picture(str(logo_path), Inches(11.15), Inches(top), height=Inches(0.42))
            return
        if not institution:
            return
        th = self._theme()
        fg = WHITE if on_dark else th.primary

        # Subtle minimal circular emblem next to institution name (balances top-right visual weight)
        tb_x = 9.55
        tb = slide.shapes.add_textbox(Inches(tb_x), Inches(top), Inches(3.33), Inches(0.38))
        tf = tb.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        from ppt_style_kit import add_rich_paragraph

        add_rich_paragraph(
            tf, institution, size_pt=13.5, color=fg, bold=True, align=PP_ALIGN.RIGHT,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )

    def _draw_badge(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        text: str,
        shape: str = "circle",
        fill_color: Optional[RGBColor] = None,
        text_color: RGBColor = WHITE,
        size_pt: float = 16.0,
        height: Optional[float] = None,
    ):
        """100% SOLID flat academic badge (never gradient-filled) with crisp sans-serif numbers."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        h = width if height is None else height
        shp_type = MSO_SHAPE.OVAL if shape == "circle" else MSO_SHAPE.ROUNDED_RECTANGLE
        sh = self._add_clean_shape(slide, shp_type, Inches(left), Inches(top), Inches(width), Inches(h))
        if shape != "circle":
            sh.adjustments[0] = 0.10  # Crisp micro-rounded corner
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color or th.primary
        sh.line.fill.background()
        tf = sh.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.01)
        add_rich_paragraph(
            tf, str(text), size_pt=size_pt, color=text_color, bold=True, align=PP_ALIGN.CENTER,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )
        return sh

    def _apply_border(self, shape, color: RGBColor, width_pt: float = 0.75, dashed: bool = False):
        from ppt_style_kit import _set_line_dash

        shape.line.color.rgb = color
        shape.line.width = Pt(width_pt)
        if dashed:
            _set_line_dash(shape, "dash")

    # ---------------- Cover (SOLID deep academic blue, IMG_0348 top) ----------------
    def _seminar_add_cover(
        self,
        title: str,
        subtitle: str = "",
        meta_lines: Optional[Sequence[str]] = None,
        date_text: str = "",
        badge_text: str = "组会汇报",
        cover_style: str = "dark",
        cover_image: Optional[str] = None,
    ):
        from ppt_style_kit import add_rich_paragraph

        slide = self._new_slide(count_page=True)
        th = self._theme()

        info_items = list(meta_lines or [])
        if date_text:
            info_items.append(date_text if "：" in date_text or ":" in date_text else f"汇报时间：{date_text}")

        if cover_style == "split":
            self._add_institution_badge(slide, on_dark=False, top=0.34)
            if badge_text:
                tag = self._add_clean_shape(
                    slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.68), Inches(0.96), Inches(1.68), Inches(0.42)
                )
                tag.adjustments[0] = 0.14
                tag.fill.solid()
                tag.fill.fore_color.rgb = th.tint
                self._apply_border(tag, th.primary, 0.85)
                tf_p = tag.text_frame
                tf_p.vertical_anchor = MSO_ANCHOR.MIDDLE
                add_rich_paragraph(
                    tf_p, badge_text, size_pt=14.5, color=th.primary, bold=True, align=PP_ALIGN.CENTER,
                    space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
                )

            ribbon_w = 8.15 if cover_image else 9.65
            ribbon = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.62), Inches(ribbon_w), Inches(3.75)
            )
            ribbon.fill.solid()
            ribbon.fill.fore_color.rgb = th.primary
            ribbon.line.fill.background()

            tb_t = slide.shapes.add_textbox(Inches(0.68), Inches(2.02), Inches(ribbon_w - 1.05), Inches(1.85))
            tf_t = tb_t.text_frame
            tf_t.word_wrap = True
            for idx, ln in enumerate(title.split("\n")):
                add_rich_paragraph(
                    tf_t, ln, size_pt=38, color=WHITE, bold=True, align=PP_ALIGN.LEFT,
                    space_after=8, line_spacing=1.18, zh_font=self.zh_font, en_font=self._sem_en(), first=(idx == 0)
                )
            if subtitle:
                self._add_clean_line(slide, Inches(0.68), Inches(4.02), Inches(2.45), Inches(4.02), WHITE, 1.5)
                tb_s = slide.shapes.add_textbox(Inches(0.68), Inches(4.18), Inches(ribbon_w - 1.05), Inches(0.95))
                tf_s = tb_s.text_frame
                tf_s.word_wrap = True
                for idx, ln in enumerate(subtitle.split("\n")):
                    add_rich_paragraph(
                        tf_s, ln, size_pt=17.5, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
                        space_after=4, line_spacing=1.25, zh_font=self.zh_font, en_font=self._sem_en(), first=(idx == 0)
                    )

            if cover_image and Path(cover_image).exists():
                frame = self._add_clean_shape(
                    slide, MSO_SHAPE.RECTANGLE, Inches(8.55), Inches(1.62), Inches(4.25), Inches(3.75)
                )
                frame.fill.solid()
                frame.fill.fore_color.rgb = WHITE
                self._apply_border(frame, th.border, 0.85)
                slide.shapes.add_picture(str(cover_image), Inches(8.72), Inches(1.80), width=Inches(3.90))

            self._draw_cover_meta_row(slide, info_items, top=6.12, centered=False, left=0.68)
            return slide

        # Variant 1 (IMG_0348 top): Pure SOLID academic deep blue hero + clean white bottom bar
        hero_h = 5.65
        hero = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), SLIDE_W, Inches(hero_h)
        )
        hero.fill.solid()
        hero.fill.fore_color.rgb = th.primary
        hero.line.fill.background()

        # Subtle geometric architectural accent lines on far right (restrained, never flashy)
        for k, (lx, ly, lw) in enumerate(((10.85, 1.35, 2.00), (11.25, 1.95, 1.60), (10.55, 2.55, 2.30), (11.05, 3.15, 1.80))):
            self._add_clean_line(slide, Inches(lx), Inches(ly), Inches(lx + lw), Inches(ly), th.mid, 0.75)

        if cover_image and Path(cover_image).exists():
            slide.shapes.add_picture(str(cover_image), Inches(10.35), Inches(1.35), width=Inches(2.55))

        self._add_institution_badge(slide, on_dark=True, top=0.38)

        # Crisp micro-rounded white rectangle tag (matching IMG_0348, NOT pill capsule)
        if badge_text:
            tag = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(0.72), Inches(1.72), Inches(0.44)
            )
            tag.adjustments[0] = 0.14
            tag.fill.solid()
            tag.fill.fore_color.rgb = WHITE
            tag.line.fill.background()
            tf_p = tag.text_frame
            tf_p.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_p, badge_text, size_pt=15.5, color=th.primary, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )

        title_lines = title.split("\n")
        tb_t = slide.shapes.add_textbox(Inches(0.75), Inches(1.52), Inches(9.55), Inches(2.15))
        tf_t = tb_t.text_frame
        tf_t.word_wrap = True
        for idx, ln in enumerate(title_lines):
            add_rich_paragraph(
                tf_t, ln, size_pt=42 if len(title_lines) <= 2 else 36, color=WHITE, bold=True,
                align=PP_ALIGN.LEFT, space_after=10, line_spacing=1.18,
                zh_font=self.zh_font, en_font=self._sem_en(), first=(idx == 0)
            )

        if subtitle:
            sub_top = 3.92
            sub_lines = subtitle.split("\n")
            bar_h = 0.82 if len(sub_lines) >= 2 else 0.44
            bar_sub = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(sub_top + 0.06), Inches(0.06), Inches(bar_h)
            )
            bar_sub.fill.solid()
            bar_sub.fill.fore_color.rgb = th.pale
            bar_sub.line.fill.background()

            tb_s = slide.shapes.add_textbox(Inches(0.98), Inches(sub_top), Inches(9.45), Inches(1.15))
            tf_s = tb_s.text_frame
            tf_s.word_wrap = True
            for idx, ln in enumerate(sub_lines):
                add_rich_paragraph(
                    tf_s, ln, size_pt=17.5, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
                    space_after=6, line_spacing=1.28, zh_font=self.zh_font, en_font=self._sem_en(), first=(idx == 0)
                )

        # Clean bottom metadata row (solid small square accent + crisp regular/semibold text)
        self._draw_cover_meta_row(slide, info_items, top=6.32, centered=True)
        return slide

    def _draw_cover_meta_row(
        self,
        slide,
        info_items: Sequence[str],
        top: float,
        centered: bool = True,
        left: float = 0.75,
    ):
        """Restrained academic footer metadata: small solid primary square + crisp label & value."""
        from ppt_style_kit import add_rich_paragraph

        if not info_items:
            return
        th = self._theme()
        n = len(info_items)
        col_w = min(4.2, 10.8 / max(n, 1))
        total_w = col_w * n
        start_x = (13.333 - total_w) / 2.0 if centered else left

        for i, raw in enumerate(info_items):
            x = start_x + i * col_w
            # Small solid primary square marker (clean, academic, never a chunky gradient capsule)
            sq = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(top + 0.11), Inches(0.20), Inches(0.20)
            )
            sq.adjustments[0] = 0.18
            sq.fill.solid()
            sq.fill.fore_color.rgb = th.primary
            sq.line.fill.background()

            tb = slide.shapes.add_textbox(Inches(x + 0.32), Inches(top), Inches(col_w - 0.40), Inches(0.42))
            tf = tb.text_frame
            tf.word_wrap = False
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            if "：" in raw:
                lbl_txt, val_txt = raw.split("：", 1)
                add_rich_paragraph(
                    tf, f"**{lbl_txt.strip()}：**{val_txt.strip()}", size_pt=16.0, color=BLACK,
                    align=PP_ALIGN.LEFT, space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
                )
            else:
                add_rich_paragraph(
                    tf, raw, size_pt=16.0, color=BLACK, bold=False, align=PP_ALIGN.LEFT,
                    space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
                )

    # ---------------- TOC (SOLID deep academic blue left panel, IMG_0348 middle) ----------------
    def _seminar_add_toc(self, sections: Sequence[str], subtitles: Optional[Sequence[str]] = None):
        from ppt_style_kit import add_rich_paragraph

        slide = self._new_slide(count_page=True)
        th = self._theme()
        left_w = 4.78

        left_bg = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(left_w), SLIDE_H
        )
        left_bg.fill.solid()
        left_bg.fill.fore_color.rgb = th.primary
        left_bg.line.fill.background()

        tb_l = slide.shapes.add_textbox(Inches(0.45), Inches(2.85), Inches(left_w - 0.90), Inches(1.75))
        tf_l = tb_l.text_frame
        add_rich_paragraph(
            tf_l, "目录", size_pt=44, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
            space_after=6, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )
        add_rich_paragraph(
            tf_l, "CONTENTS", size_pt=19, color=WHITE, bold=False, align=PP_ALIGN.CENTER,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en()
        )

        self._add_institution_badge(slide, on_dark=False, top=0.30)

        n = max(len(sections), 1)
        total_h = min(5.30, n * 0.92)
        start_y = (7.5 - total_h) / 2.0 + 0.08
        step_y = total_h / n

        for idx, sec in enumerate(sections, 1):
            y = start_y + (idx - 1) * step_y
            # 100% SOLID primary square badge + crisp sans-serif number
            self._draw_badge(
                slide, 6.05, y + 0.02, 0.50, f"{idx:02d}", shape="square",
                fill_color=th.primary, text_color=WHITE, size_pt=17.0, height=0.50
            )
            tb_s = slide.shapes.add_textbox(Inches(6.82), Inches(y + 0.02), Inches(5.80), Inches(0.50))
            tf_s = tb_s.text_frame
            tf_s.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_s, sec, size_pt=22.5, color=BLACK, bold=True, space_after=0,
                zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            if subtitles and idx - 1 < len(subtitles) and subtitles[idx - 1]:
                tb_sub = slide.shapes.add_textbox(Inches(6.82), Inches(y + 0.50), Inches(5.80), Inches(0.30))
                tf_sub = tb_sub.text_frame
                add_rich_paragraph(
                    tf_sub, subtitles[idx - 1], size_pt=13.5, color=BLACK, space_after=0,
                    zh_font=self.zh_font, en_font=self._sem_en(), first=True
                )
        return slide

    # ---------------- Compact Header (SOLID badge + ultra-soft fade band) ----------------
    def _seminar_add_content_slide(
        self,
        section_title: str,
        subtitle: str = "",
        section_num: str = "",
        show_page_num: bool = False,
    ):
        from ppt_style_kit import add_rich_paragraph

        slide = self._new_slide(count_page=True)
        th = self._theme()

        full_title = f"{section_title}：{subtitle}" if subtitle else section_title
        est_title_w = sum(0.30 if ord(c) > 127 else 0.16 for c in full_title)
        fade_w = max(5.20, min(8.60, est_title_w + 1.80))

        # Allowed Gradient #1: Ultra-soft ice-blue -> white fade behind header title
        fade_bg = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(0.90), Inches(0.20), Inches(fade_w), Inches(0.38)
        )
        _apply_linear_gradient(fade_bg, [(0, th.header_fade), (55, th.tint), (100, WHITE)], angle_deg=0.0)
        fade_bg.line.fill.background()

        # 100% SOLID compact number square with sans-serif digits
        num_text = str(section_num).strip() if section_num else f"{self._page_num:02d}"
        self._draw_badge(
            slide, 0.45, 0.20, 0.44, num_text, shape="square",
            fill_color=th.primary, text_color=WHITE, size_pt=16.0, height=0.38
        )

        tb_h = slide.shapes.add_textbox(Inches(1.02), Inches(0.18), Inches(8.90), Inches(0.42))
        tf_h = tb_h.text_frame
        tf_h.word_wrap = False
        tf_h.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(
            tf_h, full_title, size_pt=21.0, color=th.primary, bold=True, align=PP_ALIGN.LEFT,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )

        self._add_institution_badge(slide, on_dark=False, top=0.20)
        self._add_clean_line(slide, Inches(0.45), Inches(0.72), Inches(12.88), Inches(0.72), th.divider, 0.75)

        if show_page_num:
            self.add_page_number(slide)
        return slide

    # ---------------- Ending Slide (SOLID academic navy) ----------------
    def _seminar_add_ending(
        self,
        main_text: str = "敬请各位老师批评指正！",
        sub_text: str = "THANKS",
        meta_lines: Optional[Sequence[str]] = None,
    ):
        from ppt_style_kit import add_rich_paragraph

        slide = self._new_slide(count_page=False)
        th = self._theme()

        hero_h = 5.72
        hero = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), SLIDE_W, Inches(hero_h)
        )
        hero.fill.solid()
        hero.fill.fore_color.rgb = th.primary
        hero.line.fill.background()

        self._add_institution_badge(slide, on_dark=True, top=0.36)

        tb = slide.shapes.add_textbox(Inches(1.0), Inches(1.92), Inches(11.33), Inches(1.08))
        tf = tb.text_frame
        add_rich_paragraph(
            tf, main_text, size_pt=40, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )
        self._add_clean_line(slide, Inches(4.85), Inches(3.25), Inches(8.48), Inches(3.25), th.pale, 1.25)

        if sub_text:
            tb_s = slide.shapes.add_textbox(Inches(1.0), Inches(3.48), Inches(11.33), Inches(0.95))
            tf_s = tb_s.text_frame
            add_rich_paragraph(
                tf_s, sub_text, size_pt=23, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                space_after=4, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            if sub_text.strip().upper() == "THANKS":
                add_rich_paragraph(
                    tf_s, "THANK YOU FOR YOUR ATTENTION", size_pt=14.0, color=WHITE, bold=False,
                    align=PP_ALIGN.CENTER, space_after=0, zh_font=self.zh_font, en_font=self._sem_en()
                )

        footer_items = list(meta_lines or [])
        if not footer_items and getattr(self, "institution", ""):
            footer_items = [f"单位：{self.institution}"]
        if footer_items:
            self._draw_cover_meta_row(slide, footer_items, top=6.34, centered=True)
        return slide

    # =========================================================================
    # Modular Seminar Components (v4: 90% Solid + Soft Module Ribbons + Sans UI)
    # =========================================================================

    def add_section_ribbon(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        title: str,
        height: float = 0.38,
        align=PP_ALIGN.LEFT,
        size_pt: float = 14.5,
        gradient: bool = True,
    ):
        """Allowed Gradient #2: Gentle left-to-right module title ribbon (or solid if gradient=False)."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        hdr = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        if gradient:
            self._fill_ribbon_gradient(hdr)
        else:
            hdr.fill.solid()
            hdr.fill.fore_color.rgb = th.primary
        hdr.line.fill.background()
        tf_h = hdr.text_frame
        tf_h.word_wrap = False
        tf_h.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf_h.margin_left = Inches(0.16)
        tf_h.margin_right = Inches(0.16)
        tf_h.margin_top = tf_h.margin_bottom = Inches(0.02)
        add_rich_paragraph(
            tf_h, title, size_pt=size_pt, color=WHITE, bold=True, align=align,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )
        return hdr

    def add_header_card(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        title: str,
        body_lines: Optional[Sequence[str]] = None,
        border_style: str = "solid",
        fill_tint: bool = False,
        header_h: float = 0.38,
        size_pt: float = 14.5,
        bullet: str = "• ",
        line_spacing: float = 1.38,
        title_align=PP_ALIGN.LEFT,
        space_after: float = 8.0,
        center_vertical: bool = True,
        gradient_header: bool = True,
    ) -> Tuple[object, Tuple[float, float, float, float]]:
        """Module card: gentle gradient (or solid) title ribbon + crisp pure-white body frame."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        body_top = top + header_h
        body_h = max(0.3, height - header_h)
        body_box = None

        if border_style != "none" or fill_tint:
            body_box = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(body_top), Inches(width), Inches(body_h)
            )
            body_box.fill.solid()
            use_tint = fill_tint and (width * body_h < 9.0)
            body_box.fill.fore_color.rgb = th.tint_alt if use_tint else WHITE
            if border_style == "none":
                body_box.line.fill.background()
            else:
                is_dashed = border_style == "dashed"
                self._apply_border(
                    body_box, th.dashed_border if is_dashed else th.border, 0.75, dashed=is_dashed
                )

        self.add_section_ribbon(
            slide, left, top, width, title, height=header_h, align=title_align, size_pt=14.5,
            gradient=gradient_header
        )

        if body_lines:
            avail_w = width - 0.30
            avail_h = body_h - 0.22
            fit_pt, fit_ls, fit_sa = self._fit_card_metrics(
                body_lines, avail_w, avail_h, base_pt=size_pt, base_ls=line_spacing, base_sa=space_after
            )
            tb = slide.shapes.add_textbox(
                Inches(left + 0.15), Inches(body_top + 0.10), Inches(avail_w), Inches(avail_h)
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE if center_vertical else MSO_ANCHOR.TOP
            tf.margin_left = tf.margin_right = Inches(0.02)
            tf.margin_top = tf.margin_bottom = Inches(0.02)
            for i, line in enumerate(body_lines):
                use_bullet = bool(bullet) and not line.lstrip().startswith(("•", "1.", "2.", "3.", "01", "02"))
                txt = f"{bullet}{line}" if use_bullet else line
                p = add_rich_paragraph(
                    tf, txt, size_pt=fit_pt, color=BLACK, align=PP_ALIGN.LEFT,
                    space_after=fit_sa if i < len(body_lines) - 1 else 0,
                    line_spacing=fit_ls, zh_font=self.zh_font, en_font=self._sem_en(), first=(i == 0)
                )
                if use_bullet and bullet.strip().startswith("•"):
                    self._apply_hanging_bullet(p, th.primary)

        return body_box, (left + 0.14, body_top + 0.10, width - 0.28, body_h - 0.20)

    def add_kpi_card(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        title: str,
        kpi_value: str,
        kpi_label: str,
        bullets: Optional[Sequence[str]] = None,
        gradient_header: bool = True,
    ):
        """High-impact KPI metric card (IMG_0353 bottom-left '阳性检出率 7/18 (41.7%)' style)."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        _, (ix, iy, iw, ih) = self.add_header_card(
            slide, left, top, width, height, title, border_style="solid", fill_tint=False,
            gradient_header=gradient_header
        )
        # Compact tinted KPI spotlight box at top of card
        kpi_h = 0.92 if bullets else ih - 0.08
        kpi_box = self._add_clean_shape(
            slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(ix + 0.02), Inches(iy + 0.02),
            Inches(iw - 0.04), Inches(kpi_h)
        )
        kpi_box.adjustments[0] = 0.08
        kpi_box.fill.solid()
        kpi_box.fill.fore_color.rgb = th.tint
        kpi_box.line.fill.background()
        tf_k = kpi_box.text_frame
        tf_k.word_wrap = True
        tf_k.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(
            tf_k, kpi_value, size_pt=23.0, color=th.primary, bold=True, align=PP_ALIGN.CENTER,
            space_after=2, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )
        add_rich_paragraph(
            tf_k, kpi_label, size_pt=12.5, color=BLACK, bold=False, align=PP_ALIGN.CENTER,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en()
        )

        if bullets:
            b_top = iy + kpi_h + 0.14
            b_h = max(0.4, iy + ih - b_top)
            fit_pt, fit_ls, fit_sa = self._fit_card_metrics(
                bullets, iw - 0.06, b_h, base_pt=13.5, base_ls=1.32, base_sa=5.0, auto_expand=False
            )
            tb = slide.shapes.add_textbox(Inches(ix + 0.02), Inches(b_top), Inches(iw - 0.04), Inches(b_h))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            for i, line in enumerate(bullets):
                p = add_rich_paragraph(
                    tf, f"• {line}", size_pt=fit_pt, color=BLACK, align=PP_ALIGN.LEFT,
                    space_after=fit_sa if i < len(bullets) - 1 else 0, line_spacing=fit_ls,
                    zh_font=self.zh_font, en_font=self._sem_en(), first=(i == 0)
                )
                self._apply_hanging_bullet(p, th.primary)

    def add_numbered_stack_card(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        title: str,
        items: Sequence[Tuple[str, str]],
        header_h: float = 0.38,
    ):
        """IMG_0350 top-left '研究痛点': gentle gradient header + pure-white evenly spaced 01/02/03 SOLID badges."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        self.add_section_ribbon(slide, left, top, width, title, height=header_h, size_pt=14.5, gradient=True)

        body_top = top + header_h + 0.06
        body_h = height - header_h - 0.06
        bg = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(body_top), Inches(width), Inches(body_h)
        )
        bg.fill.solid()
        bg.fill.fore_color.rgb = WHITE
        self._apply_border(bg, th.border, 0.75)

        n = max(len(items), 1)
        slot_h = (body_h - 0.18) / n
        for i, (head, desc) in enumerate(items):
            sy = body_top + 0.10 + i * slot_h
            # 100% SOLID small primary square badge
            self._draw_badge(
                slide, left + 0.16, sy, 0.34, f"{i+1:02d}", shape="square",
                fill_color=th.primary, text_color=WHITE, size_pt=13.0, height=0.28
            )
            if head:
                tb_h = slide.shapes.add_textbox(
                    Inches(left + 0.58), Inches(sy - 0.02), Inches(width - 0.72), Inches(0.32)
                )
                tf_h = tb_h.text_frame
                tf_h.word_wrap = False
                tf_h.vertical_anchor = MSO_ANCHOR.MIDDLE
                add_rich_paragraph(
                    tf_h, head, size_pt=14.5, color=th.primary, bold=True, align=PP_ALIGN.LEFT,
                    space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
                )
            desc_top = sy + 0.35
            desc_h = max(0.5, slot_h - 0.42)
            fit_pt, fit_ls, _ = self._fit_card_metrics(
                [desc], width - 0.32, desc_h, base_pt=13.8, base_ls=1.34, base_sa=0.0, auto_expand=False
            )
            tb_d = slide.shapes.add_textbox(
                Inches(left + 0.16), Inches(desc_top), Inches(width - 0.32), Inches(desc_h)
            )
            tf_d = tb_d.text_frame
            tf_d.word_wrap = True
            tf_d.margin_left = tf_d.margin_right = Inches(0.01)
            add_rich_paragraph(
                tf_d, desc, size_pt=fit_pt, color=BLACK, align=PP_ALIGN.LEFT,
                space_after=0, line_spacing=fit_ls, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            if i < n - 1:
                self._add_clean_line(
                    slide, Inches(left + 0.16), Inches(sy + slot_h - 0.06),
                    Inches(left + width - 0.16), Inches(sy + slot_h - 0.06),
                    th.divider, 0.75, "dash"
                )
        return bg

    def add_dashed_card(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        title: str = "",
        badge: str = "",
        body_lines: Optional[Sequence[str]] = None,
        fill_tint: bool = False,
        size_pt: float = 14.5,
        bullet: str = "",
        line_spacing: float = 1.38,
        source_text: str = "",
        image_path: Optional[str] = None,
        highlight_kpi: Optional[Tuple[str, str]] = None,
    ):
        """Pure-white 0.9pt dashed border card with SOLID badge & optional mini-figure / KPI spotlight."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        card = self._add_clean_shape(
            slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        card.adjustments[0] = 0.03
        card.fill.solid()
        card.fill.fore_color.rgb = th.tint_alt if fill_tint else WHITE
        self._apply_border(card, th.dashed_border, 0.9, dashed=True)

        cur_y = top + 0.14
        is_narrow = width < 3.4
        if title or badge:
            title_x = left + 0.16
            if badge:
                b_sz = 0.30 if is_narrow else 0.34
                self._draw_badge(
                    slide, left + 0.16, cur_y + 0.02, b_sz, badge, shape="square",
                    fill_color=th.primary, text_color=WHITE, size_pt=12.5 if is_narrow else 13.5, height=b_sz
                )
                title_x = left + 0.16 + b_sz + 0.08
            if title:
                t_pt = 14.5 if is_narrow else 15.5
                tb_t = slide.shapes.add_textbox(
                    Inches(title_x), Inches(cur_y - 0.02),
                    Inches(left + width - title_x - 0.14), Inches(0.40)
                )
                tf_t = tb_t.text_frame
                tf_t.word_wrap = True
                tf_t.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf_t.margin_left = tf_t.margin_right = Inches(0.02)
                add_rich_paragraph(
                    tf_t, title, size_pt=t_pt, color=th.primary, bold=True,
                    align=PP_ALIGN.LEFT if badge else PP_ALIGN.CENTER,
                    space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
                )
            cur_y += 0.44

        if image_path and Path(image_path).exists():
            img_h = min(1.85, (top + height - cur_y) * 0.48)
            img_w = width - 0.34
            slide.shapes.add_picture(str(image_path), Inches(left + 0.17), Inches(cur_y), width=Inches(img_w))
            cur_y += img_h + 0.14
        elif highlight_kpi:
            kpi_val, kpi_sub = highlight_kpi
            kpi_h = 0.86
            kpi_box = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left + 0.18), Inches(cur_y + 0.02),
                Inches(width - 0.36), Inches(kpi_h)
            )
            kpi_box.adjustments[0] = 0.08
            kpi_box.fill.solid()
            kpi_box.fill.fore_color.rgb = th.tint
            kpi_box.line.fill.background()
            tf_k = kpi_box.text_frame
            tf_k.word_wrap = True
            tf_k.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_k, kpi_val, size_pt=19.0, color=th.primary, bold=True, align=PP_ALIGN.CENTER,
                space_after=2, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            add_rich_paragraph(
                tf_k, kpi_sub, size_pt=12.5, color=BLACK, bold=False, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en()
            )
            cur_y += kpi_h + 0.16

        if body_lines:
            bottom_reserve = 0.42 if source_text else 0.16
            avail_w = width - 0.34
            avail_h = max(0.3, top + height - cur_y - bottom_reserve)
            fit_pt, fit_ls, fit_sa = self._fit_card_metrics(
                body_lines, avail_w, avail_h, base_pt=size_pt, base_ls=line_spacing, base_sa=6.0
            )
            tb = slide.shapes.add_textbox(
                Inches(left + 0.17), Inches(cur_y + 0.05), Inches(avail_w), Inches(avail_h)
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.TOP
            tf.margin_left = tf.margin_right = Inches(0.02)
            for i, line in enumerate(body_lines):
                use_bullet = bool(bullet) and not line.lstrip().startswith("•")
                txt = f"{bullet}{line}" if use_bullet else line
                p = add_rich_paragraph(
                    tf, txt, size_pt=fit_pt, color=BLACK, align=PP_ALIGN.LEFT,
                    space_after=fit_sa if i < len(body_lines) - 1 else 0,
                    line_spacing=fit_ls, zh_font=self.zh_font, en_font=self._sem_en(), first=(i == 0)
                )
                if use_bullet and bullet.strip().startswith("•"):
                    self._apply_hanging_bullet(p, th.primary)

        if source_text:
            src_pt = 10.5 if len(source_text) > 30 else 10.8
            tb_src = slide.shapes.add_textbox(
                Inches(left + 0.10), Inches(top + height - 0.38), Inches(width - 0.20), Inches(0.32)
            )
            tf_src = tb_src.text_frame
            tf_src.word_wrap = True
            tf_src.vertical_anchor = MSO_ANCHOR.BOTTOM
            tf_src.margin_left = tf_src.margin_right = Inches(0.01)
            add_rich_paragraph(
                tf_src, source_text, size_pt=src_pt, color=BLACK, align=PP_ALIGN.RIGHT,
                space_after=0, line_spacing=1.10, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
        return card

    def add_accent_card(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        label: str,
        body_text: str,
        label_style: str = "bar",
        size_pt: float = 14.5,
    ):
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        bg = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        bg.fill.solid()
        bg.fill.fore_color.rgb = th.tint
        bg.line.fill.background()

        if label_style == "tag":
            tag = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(1.60), Inches(0.36)
            )
            tag.fill.solid()
            tag.fill.fore_color.rgb = th.primary
            tag.line.fill.background()
            tf_tag = tag.text_frame
            tf_tag.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_tag, label, size_pt=14.0, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            tb = slide.shapes.add_textbox(
                Inches(left + 0.20), Inches(top + 0.44), Inches(width - 0.40), Inches(height - 0.52)
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf, body_text, size_pt=size_pt, color=BLACK, bold=True, line_spacing=1.35,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
        else:
            bar = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(0.07), Inches(height)
            )
            bar.fill.solid()
            bar.fill.fore_color.rgb = th.primary
            bar.line.fill.background()

            tb = slide.shapes.add_textbox(
                Inches(left + 0.22), Inches(top + 0.08), Inches(width - 0.36), Inches(height - 0.16)
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf, label, size_pt=14.0, color=th.primary, bold=True, space_after=4,
                zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            add_rich_paragraph(
                tf, body_text, size_pt=size_pt, color=BLACK, bold=True, line_spacing=1.32,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en()
            )
        return bg

    def add_top_assertion_banner(
        self,
        slide,
        headline: str,
        subtext: str = "",
        top: float = 0.90,
        height: float = 1.06,
        left: float = 0.45,
        width: float = 12.43,
    ):
        """100% SOLID deep academic blue assertion banner (IMG_0350 top)."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        box = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        box.fill.solid()
        box.fill.fore_color.rgb = th.primary
        box.line.fill.background()

        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.24)
        tf.margin_right = Inches(0.24)
        tf.margin_top = tf.margin_bottom = Inches(0.06)
        add_rich_paragraph(
            tf, headline, size_pt=17.0, color=WHITE, bold=True, align=PP_ALIGN.LEFT,
            space_after=4 if subtext else 0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )
        if subtext:
            add_rich_paragraph(
                tf, subtext, size_pt=13.5, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
                space_after=0, line_spacing=1.25, zh_font=self.zh_font, en_font=self._sem_en()
            )
        return box

    def add_section_lead_bar(
        self,
        slide,
        label: str,
        text: str,
        top: float = 0.90,
        height: float = 0.46,
        left: float = 0.45,
        width: float = 12.43,
    ):
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        bar = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = th.tint
        bar.line.fill.background()

        tf = bar.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.20)
        tf.margin_right = Inches(0.20)
        add_rich_paragraph(
            tf, f"**{label}  ▶**  {text}", size_pt=14.5, color=BLACK, bold=False, align=PP_ALIGN.LEFT,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )
        if tf.paragraphs and tf.paragraphs[0].runs:
            for r in tf.paragraphs[0].runs:
                if "▶" in r.text or r.text.strip() in label:
                    r.font.color.rgb = th.primary
                    if "▶" in r.text:
                        break
        return bar

    def add_takeaway_bar(
        self,
        slide,
        text: str,
        mode: str = "solid_banner",
        label: str = "总结",
        top: float = 6.52,
        height: float = 0.56,
        left: float = 0.45,
        width: float = 12.43,
        size_pt: float = 15.0,
    ):
        """Crisp SOLID bottom takeaway bar (sharp/micro-rounded corners, restrained weight)."""
        from ppt_style_kit import add_rich_paragraph, _strip_markup

        th = self._theme()
        if mode == "label_bar":
            label_w = 1.56 if len(label) >= 4 else 1.18
            # Subtle unifying hairline tint strip behind full bar (IMG_0352/0353 style, compact height)
            strip = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
            )
            strip.fill.solid()
            strip.fill.fore_color.rgb = th.tint
            strip.line.fill.background()

            # 100% SOLID primary label block
            lbl = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(label_w), Inches(height)
            )
            lbl.fill.solid()
            lbl.fill.fore_color.rgb = th.primary
            lbl.line.fill.background()
            tf_l = lbl.text_frame
            tf_l.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_l, label, size_pt=14.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )

            text_w = width - label_w - 0.24
            tb = slide.shapes.add_textbox(
                Inches(left + label_w + 0.18), Inches(top), Inches(text_w), Inches(height)
            )
            tf_b = tb.text_frame
            tf_b.word_wrap = True
            tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
            lines = text.split("\n")
            fit_pt = size_pt
            if len(lines) == 1:
                plain = _strip_markup(lines[0])
                w_units = sum(1.0 if ord(ch) > 127 else 0.54 for ch in plain)
                for cand in (size_pt, size_pt - 0.6, size_pt - 1.2, 13.5):
                    cpl = ((text_w - 0.10) * 72.0) / (cand * 1.03)
                    if w_units <= cpl:
                        fit_pt = cand
                        break
            fit_pt, fit_ls, _ = self._fit_card_metrics(
                lines, text_w - 0.08, height - 0.04, base_pt=fit_pt, base_ls=1.22, base_sa=2.0,
                auto_expand=False
            )
            for i, ln in enumerate(lines):
                add_rich_paragraph(
                    tf_b, ln, size_pt=fit_pt, color=BLACK, bold=False, align=PP_ALIGN.LEFT,
                    space_after=2 if i < len(lines) - 1 else 0, line_spacing=fit_ls,
                    zh_font=self.zh_font, en_font=self._sem_en(), first=(i == 0)
                )
            return strip

        if mode == "dashed_bar":
            bar = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
            )
            bar.adjustments[0] = 0.06
            bar.fill.solid()
            bar.fill.fore_color.rgb = WHITE
            self._apply_border(bar, th.dashed_border, 0.9, dashed=True)
            tf = bar.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = Inches(0.24)
            add_rich_paragraph(
                tf, text, size_pt=size_pt, color=th.primary, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            return bar

        # Default: 100% SOLID sleek academic deep blue bar (sharp micro-rounded corners)
        bar = self._add_clean_shape(
            slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        bar.adjustments[0] = 0.05
        bar.fill.solid()
        bar.fill.fore_color.rgb = th.primary
        bar.line.fill.background()
        tf = bar.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = Inches(0.26)
        for i, ln in enumerate(text.split("\n")):
            add_rich_paragraph(
                tf, ln, size_pt=size_pt, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                space_after=2, zh_font=self.zh_font, en_font=self._sem_en(), first=(i == 0)
            )
        return bar

    def add_keyword_strip(
        self,
        slide,
        keywords: Sequence[str],
        label: str = "关键词",
        top: float = 5.15,
        height: float = 0.46,
        left: float = 0.45,
        width: float = 12.43,
    ):
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        lbl_w = 1.36
        lbl = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(lbl_w), Inches(height)
        )
        lbl.fill.solid()
        lbl.fill.fore_color.rgb = th.primary
        lbl.line.fill.background()
        tf_l = lbl.text_frame
        tf_l.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(
            tf_l, label, size_pt=14.0, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )

        bg = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(left + lbl_w), Inches(top),
            Inches(width - lbl_w), Inches(height)
        )
        bg.fill.solid()
        bg.fill.fore_color.rgb = th.tint
        bg.line.fill.background()

        n = max(len(keywords), 1)
        pad = 0.16
        gap = 0.14
        avail = width - lbl_w - 2 * pad - gap * (n - 1)
        pill_w = min(2.15, avail / n)
        for i, kw in enumerate(keywords):
            px = left + lbl_w + pad + i * (pill_w + gap)
            pill = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(px), Inches(top + 0.07),
                Inches(pill_w), Inches(height - 0.14)
            )
            pill.adjustments[0] = 0.18
            pill.fill.solid()
            pill.fill.fore_color.rgb = WHITE
            self._apply_border(pill, th.border, 0.65)
            tf_p = pill.text_frame
            tf_p.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_p, kw, size_pt=13.5, color=th.primary, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
        return bg

    def add_metric_strip(
        self,
        slide,
        items: Sequence[Tuple[str, str]],
        top: float = 5.82,
        height: float = 1.05,
        left: float = 0.45,
        width: float = 12.43,
        with_icons: bool = False,
    ):
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        bg = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        bg.fill.solid()
        bg.fill.fore_color.rgb = WHITE
        self._apply_border(bg, th.border, 0.75)

        n = max(len(items), 1)
        col_w = width / n
        for i, (k, v) in enumerate(items):
            cx = left + i * col_w
            if i > 0:
                self._add_clean_line(
                    slide, Inches(cx), Inches(top + 0.20), Inches(cx), Inches(top + height - 0.20),
                    th.divider, 0.75
                )
            if with_icons:
                self._draw_badge(
                    slide, cx + 0.22, top + (height - 0.42) / 2.0, 0.42, f"{i+1:02d}",
                    shape="circle", fill_color=th.primary, text_color=WHITE, size_pt=13.0
                )
                tx = cx + 0.76
                tw = col_w - 0.88
                al = PP_ALIGN.LEFT
            else:
                tx = cx + 0.12
                tw = col_w - 0.24
                al = PP_ALIGN.CENTER

            tb = slide.shapes.add_textbox(Inches(tx), Inches(top + 0.12), Inches(tw), Inches(height - 0.24))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf, k, size_pt=12.5, color=BLACK, bold=False, align=al,
                space_after=4, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            add_rich_paragraph(
                tf, v, size_pt=19.0, color=th.primary, bold=True, align=al,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en()
            )
        return bg

    def add_dark_info_panel(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        title: str = "",
        rows: Optional[Sequence[Tuple[str, str]]] = None,
        image_path: Optional[str] = None,
    ):
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        panel = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        panel.fill.solid()
        panel.fill.fore_color.rgb = th.primary
        panel.line.fill.background()

        cur_y = top + 0.22
        if title:
            tb_t = slide.shapes.add_textbox(Inches(left + 0.20), Inches(cur_y), Inches(width - 0.40), Inches(0.40))
            tf_t = tb_t.text_frame
            add_rich_paragraph(
                tf_t, title, size_pt=16.0, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            cur_y += 0.48

        if image_path and Path(image_path).exists():
            img_w = width - 0.80
            img_h = min(2.90, height * 0.48)
            frame = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(left + 0.34), Inches(cur_y), Inches(width - 0.68), Inches(img_h + 0.14)
            )
            frame.fill.solid()
            frame.fill.fore_color.rgb = WHITE
            frame.line.fill.background()
            slide.shapes.add_picture(str(image_path), Inches(left + 0.40), Inches(cur_y + 0.07), width=Inches(img_w))
            cur_y += img_h + 0.34

        if rows:
            n = len(rows)
            avail = max(1.0, top + height - cur_y - 0.18)
            row_h = min(0.64, avail / max(n, 1))
            for i, (k, v) in enumerate(rows):
                ry = cur_y + i * row_h
                tb_k = slide.shapes.add_textbox(Inches(left + 0.22), Inches(ry), Inches(width * 0.42), Inches(row_h - 0.06))
                tf_k = tb_k.text_frame
                tf_k.vertical_anchor = MSO_ANCHOR.MIDDLE
                add_rich_paragraph(
                    tf_k, k, size_pt=13.5, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
                    space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
                )
                tb_v = slide.shapes.add_textbox(
                    Inches(left + width * 0.44), Inches(ry), Inches(width * 0.50), Inches(row_h - 0.06)
                )
                tf_v = tb_v.text_frame
                tf_v.vertical_anchor = MSO_ANCHOR.MIDDLE
                add_rich_paragraph(
                    tf_v, v, size_pt=14.5, color=WHITE, bold=True, align=PP_ALIGN.RIGHT,
                    space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
                )
                if i < n - 1:
                    self._add_clean_line(
                        slide, Inches(left + 0.22), Inches(ry + row_h - 0.03),
                        Inches(left + width - 0.22), Inches(ry + row_h - 0.03),
                        th.mid, 0.75
                    )
        return panel

    def add_circle_flow_steps(
        self,
        slide,
        steps: Sequence[Tuple[str, Sequence[str]]],
        top: float = 1.62,
        height: float = 4.62,
        left: float = 0.45,
        width: float = 12.43,
    ):
        """3-5 step horizontal flow: SOLID flat circles + arrows + crisp white cards (IMG_0351 middle)."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        n = max(len(steps), 1)
        gap = 0.20
        card_w = (width - gap * (n - 1)) / n
        circle_d = 0.54
        circle_cy = top + circle_d / 2.0

        if n > 1:
            self._add_clean_line(
                slide, Inches(left + card_w / 2.0), Inches(circle_cy),
                Inches(left + width - card_w / 2.0), Inches(circle_cy), th.mid, 1.25
            )
            for i in range(n - 1):
                mid_x = left + i * (card_w + gap) + card_w + gap / 2.0
                arr = self._add_clean_shape(
                    slide, MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(mid_x - 0.07), Inches(circle_cy - 0.07),
                    Inches(0.14), Inches(0.14)
                )
                arr.rotation = 90
                arr.fill.solid()
                arr.fill.fore_color.rgb = th.mid
                arr.line.fill.background()

        card_top = top + circle_d + 0.22
        card_h = max(1.5, height - circle_d - 0.22)
        for i, (st_title, bullets) in enumerate(steps):
            cx = left + i * (card_w + gap)
            # 100% SOLID flat primary circle
            self._draw_badge(
                slide, cx + (card_w - circle_d) / 2.0, top, circle_d, f"{i+1:02d}",
                shape="circle", fill_color=th.primary, text_color=WHITE, size_pt=16.0
            )
            card = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(card_top), Inches(card_w), Inches(card_h)
            )
            card.adjustments[0] = 0.03
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            self._apply_border(card, th.border, 0.75)

            tb_t = slide.shapes.add_textbox(Inches(cx + 0.10), Inches(card_top + 0.14), Inches(card_w - 0.20), Inches(0.56))
            tf_t = tb_t.text_frame
            tf_t.word_wrap = True
            tf_t.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_t, st_title, size_pt=15.0, color=th.primary, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            self._add_clean_line(
                slide, Inches(cx + 0.18), Inches(card_top + 0.76),
                Inches(cx + card_w - 0.18), Inches(card_top + 0.76),
                th.divider, 0.75
            )
            avail_w = card_w - 0.24
            avail_h = card_h - 0.96
            fit_pt, fit_ls, fit_sa = self._fit_card_metrics(
                bullets, avail_w, avail_h, base_pt=14.0, base_ls=1.36, base_sa=10.0
            )
            tb_b = slide.shapes.add_textbox(
                Inches(cx + 0.12), Inches(card_top + 0.86), Inches(avail_w), Inches(avail_h)
            )
            tf_b = tb_b.text_frame
            tf_b.word_wrap = True
            tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
            for j, b in enumerate(bullets):
                p = add_rich_paragraph(
                    tf_b, f"• {b}", size_pt=fit_pt, color=BLACK, align=PP_ALIGN.LEFT,
                    space_after=fit_sa if j < len(bullets) - 1 else 0, line_spacing=fit_ls,
                    zh_font=self.zh_font, en_font=self._sem_en(), first=(j == 0)
                )
                self._apply_hanging_bullet(p, th.primary)

    def add_chevron_flow(
        self,
        slide,
        steps: Sequence[Tuple[str, Sequence[str], Optional[str]]],
        top: float = 1.04,
        height: float = 5.05,
        left: float = 0.45,
        width: float = 12.43,
    ):
        """3-5 column SOLID primary chevron headers + pure-white cards (IMG_0352 bottom)."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        n = max(len(steps), 1)
        gap = 0.08
        col_w = (width - gap * (n - 1)) / n
        chev_h = 0.62
        has_any_img = any(len(it) > 2 and it[2] and Path(it[2]).exists() for it in steps)
        eff_height = height if has_any_img else min(height, 4.40)
        body_top = top + chev_h + 0.14
        body_h = eff_height - chev_h - 0.14

        for i, item in enumerate(steps):
            st_title = item[0]
            bullets = item[1]
            img_path = item[2] if len(item) > 2 else None
            cx = left + i * (col_w + gap)

            # 100% SOLID primary chevron
            chev = self._add_clean_shape(
                slide, MSO_SHAPE.CHEVRON, Inches(cx), Inches(top), Inches(col_w), Inches(chev_h)
            )
            chev.adjustments[0] = 0.14
            chev.fill.solid()
            chev.fill.fore_color.rgb = th.primary
            chev.line.fill.background()
            tf_c = chev.text_frame
            tf_c.word_wrap = True
            tf_c.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf_c.margin_left = Inches(0.24)
            tf_c.margin_right = Inches(0.24)
            add_rich_paragraph(
                tf_c, st_title, size_pt=14.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )

            card = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(cx), Inches(body_top), Inches(col_w), Inches(body_h)
            )
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            self._apply_border(card, th.border, 0.75)

            text_h = body_h * 0.48 if (img_path and Path(img_path).exists()) else body_h - 0.28
            avail_w = col_w - 0.26
            fit_pt, fit_ls, fit_sa = self._fit_card_metrics(
                bullets, avail_w, text_h, base_pt=14.5, base_ls=1.40, base_sa=12.0
            )
            tb = slide.shapes.add_textbox(
                Inches(cx + 0.13), Inches(body_top + 0.14), Inches(avail_w), Inches(text_h)
            )
            tf = tb.text_frame
            tf.word_wrap = True
            if not (img_path and Path(img_path).exists()):
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            for j, b in enumerate(bullets):
                p = add_rich_paragraph(
                    tf, f"• {b}", size_pt=fit_pt, color=BLACK, align=PP_ALIGN.LEFT,
                    space_after=fit_sa if j < len(bullets) - 1 else 0, line_spacing=fit_ls,
                    zh_font=self.zh_font, en_font=self._sem_en(), first=(j == 0)
                )
                self._apply_hanging_bullet(p, th.primary)

            if img_path and Path(img_path).exists():
                slide.shapes.add_picture(
                    str(img_path),
                    Inches(cx + 0.16),
                    Inches(body_top + text_h + 0.20),
                    width=Inches(col_w - 0.32),
                )

    def add_gradient_staircase_flow(
        self,
        slide,
        steps: Sequence[Tuple[str, str, Sequence[str]]],
        top: float = 0.92,
        height: float = 6.00,
        left: float = 0.45,
        width: float = 12.43,
    ):
        """Thick interlocked 4-step ascending SOLID shade staircase (IMG_0352 middle)."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        shades = [th.pale, th.light_mid, th.mid, th.primary]
        n = min(max(len(steps), 1), 4)
        gap = 0.05  # Tight interlocked visual rhythm
        col_w = (width - gap * (n - 1)) / n
        band_h = 0.78  # Substantial thick chevrons matching IMG_0352
        step_rise = 0.26
        base_band_y = top + height * 0.50

        for i in range(n):
            step_lbl, st_title, bullets = steps[i]
            cx = left + i * (col_w + gap)
            band_y = base_band_y - i * step_rise
            shade = shades[i] if i < len(shades) else th.primary
            txt_col = BLACK if i == 0 else WHITE

            blk = self._add_clean_shape(
                slide, MSO_SHAPE.CHEVRON, Inches(cx), Inches(band_y), Inches(col_w), Inches(band_h)
            )
            blk.adjustments[0] = 0.14
            blk.fill.solid()
            blk.fill.fore_color.rgb = shade
            blk.line.fill.background()
            tf_k = blk.text_frame
            tf_k.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_k, step_lbl, size_pt=17.0, color=txt_col, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )

            mid_x = cx + col_w / 2.0
            is_above = (i % 2 == 1)
            stem_len = 0.28
            box_w = col_w + 0.18
            box_x = max(0.38, min(12.95 - box_w, mid_x - box_w / 2.0))

            if is_above:
                dot_y = band_y - stem_len
                self._add_clean_line(
                    slide, Inches(mid_x), Inches(dot_y), Inches(mid_x), Inches(band_y - 0.03), th.primary, 1.25
                )
                dot = self._add_clean_shape(
                    slide, MSO_SHAPE.OVAL, Inches(mid_x - 0.055), Inches(dot_y - 0.055), Inches(0.11), Inches(0.11)
                )
                dot.fill.solid()
                dot.fill.fore_color.rgb = th.primary
                dot.line.fill.background()

                box_top = top + 0.04
                box_bottom = dot_y - 0.12
                box_h = max(0.9, box_bottom - box_top)
                anchor = MSO_ANCHOR.BOTTOM
            else:
                dot_y = band_y + band_h + stem_len
                self._add_clean_line(
                    slide, Inches(mid_x), Inches(band_y + band_h + 0.03), Inches(mid_x), Inches(dot_y), th.primary, 1.25
                )
                dot = self._add_clean_shape(
                    slide, MSO_SHAPE.OVAL, Inches(mid_x - 0.055), Inches(dot_y - 0.055), Inches(0.11), Inches(0.11)
                )
                dot.fill.solid()
                dot.fill.fore_color.rgb = th.primary
                dot.line.fill.background()

                box_top = dot_y + 0.10
                box_h = max(0.9, top + height - box_top)
                anchor = MSO_ANCHOR.TOP

            all_lines = [st_title] + list(bullets)
            fit_pt, fit_ls, fit_sa = self._fit_card_metrics(
                all_lines, box_w - 0.08, box_h - 0.08, base_pt=14.2, base_ls=1.30, base_sa=5.0, auto_expand=False
            )
            tb = slide.shapes.add_textbox(Inches(box_x), Inches(box_top), Inches(box_w), Inches(box_h))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = anchor
            tf.margin_left = tf.margin_right = Inches(0.03)
            tf.margin_top = tf.margin_bottom = Inches(0.02)
            add_rich_paragraph(
                tf, st_title, size_pt=min(16.0, fit_pt + 1.5), color=th.primary, bold=True, align=PP_ALIGN.LEFT,
                space_after=6, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            for j, b in enumerate(bullets):
                p = add_rich_paragraph(
                    tf, f"• {b}", size_pt=fit_pt, color=BLACK, align=PP_ALIGN.LEFT,
                    space_after=fit_sa if j < len(bullets) - 1 else 0, line_spacing=fit_ls,
                    zh_font=self.zh_font, en_font=self._sem_en()
                )
                self._apply_hanging_bullet(p, th.primary)

    def add_progress_steps(
        self,
        slide,
        steps: Sequence[Tuple[str, str, bool]],
        left: float = 0.45,
        top: float = 0.92,
        width: float = 8.65,
        height: float = 5.30,
        card_title: str = "研究工作流程与进度",
    ):
        """1:1 replica of IMG_0353 top: gentle gradient header + SOLID circles + compact small tinted task boxes + SOLID status rects."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        self.add_section_ribbon(slide, left, top, width, card_title, height=0.38, size_pt=14.5, gradient=True)
        ix, iy, iw, ih = left + 0.06, top + 0.56, width - 0.12, height - 0.58

        n = max(len(steps), 1)
        gap = 0.18
        col_w = (iw - gap * (n - 1)) / n
        circle_d = 0.48
        circle_y = iy + 0.16

        if n > 1:
            cy_mid = circle_y + circle_d / 2.0
            self._add_clean_line(
                slide, Inches(ix + col_w / 2.0), Inches(cy_mid),
                Inches(ix + iw - col_w / 2.0), Inches(cy_mid),
                th.mid, 1.25
            )
            for i in range(n - 1):
                mx = ix + i * (col_w + gap) + col_w + gap / 2.0
                arr = self._add_clean_shape(
                    slide, MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(mx - 0.065), Inches(cy_mid - 0.065),
                    Inches(0.13), Inches(0.13)
                )
                arr.rotation = 90
                arr.fill.solid()
                arr.fill.fore_color.rgb = th.mid
                arr.line.fill.background()

        for i, (st_title, desc, done) in enumerate(steps):
            cx = ix + i * (col_w + gap)
            # 100% SOLID flat primary circle
            self._draw_badge(
                slide, cx + (col_w - circle_d) / 2.0, circle_y, circle_d, f"{i+1:02d}",
                shape="circle", fill_color=th.primary if done else th.mid, text_color=WHITE, size_pt=14.5
            )

            avail_mid = ih - (circle_y + circle_d - iy) - 0.78
            task_h = min(2.45, max(1.80, avail_mid - 0.24))
            task_y = circle_y + circle_d + 0.22 + (avail_mid - task_h) * 0.36
            task_box = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(task_y), Inches(col_w), Inches(task_h)
            )
            task_box.adjustments[0] = 0.04
            task_box.fill.solid()
            task_box.fill.fore_color.rgb = th.tint
            self._apply_border(task_box, th.border, 0.65)

            tf_d = task_box.text_frame
            tf_d.word_wrap = True
            tf_d.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf_d.margin_left = tf_d.margin_right = Inches(0.08)
            tf_d.margin_top = tf_d.margin_bottom = Inches(0.10)
            add_rich_paragraph(
                tf_d, st_title, size_pt=14.5, color=th.primary, bold=True, align=PP_ALIGN.CENTER,
                space_after=10, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            fit_pt, fit_ls, _ = self._fit_card_metrics(
                [desc], col_w - 0.16, task_h * 0.62, base_pt=13.5, base_ls=1.34, base_sa=0.0, auto_expand=False
            )
            add_rich_paragraph(
                tf_d, desc, size_pt=fit_pt, color=BLACK, align=PP_ALIGN.CENTER,
                space_after=0, line_spacing=fit_ls, zh_font=self.zh_font, en_font=self._sem_en()
            )

            # 100% SOLID sleek micro-rounded status tag (IMG_0353 style)
            pill_y = task_y + task_h + 0.24
            pill = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx + 0.12), Inches(pill_y),
                Inches(col_w - 0.24), Inches(0.36)
            )
            pill.adjustments[0] = 0.10
            pill.fill.solid()
            if done:
                pill.fill.fore_color.rgb = th.primary
                pill.line.fill.background()
                p_txt, p_col = "已完成", WHITE
            else:
                pill.fill.fore_color.rgb = WHITE
                self._apply_border(pill, th.primary, 0.9, dashed=True)
                p_txt, p_col = "进行中", th.primary
            tf_p = pill.text_frame
            tf_p.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_p, p_txt, size_pt=13.0, color=p_col, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )

    def add_tree_conclusions(
        self,
        slide,
        root_title: str,
        items: Sequence[Tuple[str, str]],
        top: float = 0.92,
        height: float = 3.05,
        left: float = 0.45,
        width: float = 12.43,
    ):
        """SOLID root block + tree branches + SOLID half-straddling badges + pure-white cards."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        n = max(len(items), 1)
        root_w = 4.20
        root_h = 0.42
        root_x = left + (width - root_w) / 2.0

        root = self._add_clean_shape(
            slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(root_x), Inches(top), Inches(root_w), Inches(root_h)
        )
        root.adjustments[0] = 0.10
        root.fill.solid()
        root.fill.fore_color.rgb = th.primary
        root.line.fill.background()
        tf_r = root.text_frame
        tf_r.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(
            tf_r, root_title, size_pt=15.0, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
            space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
        )

        gap = 0.28
        col_w = (width - gap * (n - 1)) / n
        mid_x = left + width / 2.0
        branch_y = top + root_h + 0.18
        badge_d = 0.40
        card_top = branch_y + 0.32
        badge_y = card_top - badge_d / 2.0
        card_h = max(1.2, top + height - card_top)

        self._add_clean_line(slide, Inches(mid_x), Inches(top + root_h), Inches(mid_x), Inches(branch_y), th.primary, 1.25)
        first_cx = left + col_w / 2.0
        last_cx = left + width - col_w / 2.0
        if n > 1:
            self._add_clean_line(slide, Inches(first_cx), Inches(branch_y), Inches(last_cx), Inches(branch_y), th.primary, 1.25)

        for i, (headline, detail) in enumerate(items):
            cx = left + i * (col_w + gap)
            col_mid = cx + col_w / 2.0
            self._add_clean_line(slide, Inches(col_mid), Inches(branch_y), Inches(col_mid), Inches(badge_y), th.primary, 1.25)

            card = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(card_top), Inches(col_w), Inches(card_h)
            )
            card.adjustments[0] = 0.03
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            self._apply_border(card, th.border, 0.75)

            # 100% SOLID circle badge
            self._draw_badge(
                slide, col_mid - badge_d / 2.0, badge_y, badge_d, str(i + 1),
                shape="circle", fill_color=th.primary, text_color=WHITE, size_pt=14.0
            )

            inner_top = card_top + badge_d / 2.0 + 0.08
            inner_h = card_h - badge_d / 2.0 - 0.16
            fit_pt, fit_ls, _ = self._fit_card_metrics(
                [headline, detail], col_w - 0.36, inner_h, base_pt=14.0, base_ls=1.32, base_sa=6.0
            )
            tb = slide.shapes.add_textbox(
                Inches(cx + 0.18), Inches(inner_top), Inches(col_w - 0.36), Inches(inner_h)
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf, headline, size_pt=min(15.0, fit_pt + 1.0), color=th.primary, bold=True, align=PP_ALIGN.CENTER,
                space_after=6, line_spacing=1.24, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            add_rich_paragraph(
                tf, detail, size_pt=fit_pt, color=BLACK, align=PP_ALIGN.LEFT,
                space_after=0, line_spacing=fit_ls, zh_font=self.zh_font, en_font=self._sem_en()
            )

    def add_vertical_timeline_cards(
        self,
        slide,
        items: Sequence[Tuple[str, str]],
        top: float = 1.25,
        height: float = 5.30,
        left: float = 0.85,
        width: float = 11.63,
    ):
        """Left vertical axis + SOLID circular nodes + compact pure-white dashed long cards."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        n = max(len(items), 1)
        gap = 0.36
        card_h = min(1.30, (height - gap * (n - 1)) / n)
        total_h = card_h * n + gap * (n - 1)
        start_top = top + (height - total_h) / 2.0
        axis_x = left + 0.30
        badge_d = 0.52
        card_x = left + 1.12
        card_w = width - 1.12

        if n > 1:
            y1 = start_top + card_h / 2.0
            y2 = start_top + total_h - card_h / 2.0
            self._add_clean_line(slide, Inches(axis_x), Inches(y1), Inches(axis_x), Inches(y2), th.primary, 1.25)

        for i, (title, desc) in enumerate(items):
            cy = start_top + i * (card_h + gap)
            mid_y = cy + card_h / 2.0
            self._add_clean_line(
                slide, Inches(axis_x + badge_d / 2.0), Inches(mid_y), Inches(card_x), Inches(mid_y),
                th.primary, 1.25
            )
            self._draw_badge(
                slide, axis_x - badge_d / 2.0, mid_y - badge_d / 2.0, badge_d, str(i + 1),
                shape="circle", fill_color=th.primary, text_color=WHITE, size_pt=16.5
            )

            card = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(card_x), Inches(cy), Inches(card_w), Inches(card_h)
            )
            card.adjustments[0] = 0.04
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            self._apply_border(card, th.dashed_border, 0.9, dashed=True)

            tf = card.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.28)
            tf.margin_right = Inches(0.28)
            tf.margin_top = tf.margin_bottom = Inches(0.08)
            add_rich_paragraph(
                tf, title, size_pt=16.5, color=th.primary, bold=True, align=PP_ALIGN.LEFT,
                space_after=6, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            add_rich_paragraph(
                tf, desc, size_pt=15.0, color=BLACK, align=PP_ALIGN.LEFT,
                space_after=0, line_spacing=1.36, zh_font=self.zh_font, en_font=self._sem_en()
            )

    def add_stepped_takeaway_cards(
        self,
        slide,
        items: Sequence[Tuple[str, str]],
        lead_text: str = "",
        top: float = 0.98,
        bottom: float = 6.18,
        left: float = 0.45,
        width: float = 12.43,
        step_rise: float = 0.0,
    ):
        """Top centered compact lead box + 3 equal-height pure-white dashed cards (aligned cleanly by default)."""
        from ppt_style_kit import add_rich_paragraph

        th = self._theme()
        cur_top = top
        if lead_text:
            lead_w = min(9.8, width)
            lead_x = left + (width - lead_w) / 2.0
            lead = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(lead_x), Inches(top), Inches(lead_w), Inches(0.52)
            )
            lead.adjustments[0] = 0.08
            lead.fill.solid()
            lead.fill.fore_color.rgb = th.tint
            lead.line.fill.background()
            tf_l = lead.text_frame
            tf_l.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tf_l, lead_text, size_pt=15.0, color=BLACK, bold=True, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self._sem_en(), first=True
            )
            cur_top = top + 0.84

        n = max(len(items), 1)
        gap = 0.34
        col_w = (width - gap * (n - 1)) / n
        avail_h = max(2.2, bottom - cur_top)
        total_rise = step_rise * (n - 1)
        card_h = min(2.85, max(2.15, avail_h - total_rise - 0.30))
        base_top = cur_top + (avail_h - (card_h + total_rise)) / 2.0

        for i, (title, desc) in enumerate(items):
            rise_offset = (n - 1 - i) * step_rise
            c_top = base_top + rise_offset
            cx = left + i * (col_w + gap)
            self.add_dashed_card(
                slide, cx, c_top, col_w, card_h, title=title, badge=str(i + 1),
                body_lines=[desc], fill_tint=False, size_pt=15.0, line_spacing=1.42
            )
