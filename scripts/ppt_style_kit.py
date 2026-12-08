"""
Personal academic-ppt-style toolkit for python-pptx (v2).
Upgrades in v2:
- Balanced brace parser for nested {red:...} / {blue:...} / **...** / $...$ (no raw markup leakage)
- Upright math functions (sin, cos, tan, log, ln, exp, max, min, argmax, argmin) inside $...$
- Explicit Chinese vs English run font assignment (Microsoft YaHei / SimSun vs Times New Roman)
- Complete removal of default PowerPoint shape & text shadows (fixes text ghosting inside boxes)
- Strict academic three-line table (pure white header, no blue fill, crisp 1.5pt/1.0pt/1.5pt black rules)
- Upgraded formal TOC (deep navy left panel + crisp flat numbered badges)
- Upgraded stepper-style process bar (completed: navy, active: academic red, pending: white + navy border)
- East-Asian line break / hanging punctuation enabled (no orphan leading commas/periods)
- Smart balanced 1-or-2-line centered wrapping for conclusion bars
"""

from __future__ import annotations

import re
from typing import Optional, Sequence

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from seminar_template import SeminarMixin, get_seminar_theme

# ---------------- Palette ----------------
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x1A, 0x1A, 0x1A)
NAVY = RGBColor(0x1B, 0x3E, 0x6F)       # 学院深蓝
ACAD_BLUE = RGBColor(0x1F, 0x6A, 0xA5)  # 学术中蓝
ICE_BLUE = RGBColor(0xE8, 0xF0, 0xF8)   # 浅冰蓝（仅用于正式版底部结论条）
ACAD_RED = RGBColor(0xC0, 0x00, 0x00)   # 学术红
LIGHT_GRAY = RGBColor(0xF2, 0xF4, 0xF7) # 简约版纯文字总结卡片极浅灰
BORDER_GRAY = RGBColor(0xB8, 0xC4, 0xD4) # 细分隔线（投影清晰可见）
MUTED_GRAY = RGBColor(0x1A, 0x1A, 0x1A)  # 禁用浅灰文字（投影防模糊），统一使用纯黑，仅通过字号区分层级

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

_CJK_RE = re.compile(r"([\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]+)")
_MATH_FUNC_WORDS = {"sin", "cos", "tan", "cot", "sec", "csc", "log", "ln", "exp", "max", "min", "lim", "det", "arg"}


def _clear_shape_effects(shape):
    """Eliminate default PowerPoint theme shadows on BOTH shape outline and inner text (fixes ghosting)."""
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    el = shape._element
    # 1. Disable theme effectRef in <p:style> (this is what causes text ghosting in PowerPoint!)
    style_el = el.find(qn("p:style"))
    if style_el is not None:
        eff_ref = style_el.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    # 2. Ensure empty <a:effectLst/> in <p:spPr>
    spPr = el.find(qn("p:spPr"))
    if spPr is not None:
        existing = spPr.find(qn("a:effectLst"))
        if existing is not None:
            spPr.remove(existing)
        spPr.append(OxmlElement("a:effectLst"))


def _enable_ea_typography(p):
    """Enable strict Chinese kinsoku (避头尾) at paragraph + defRPr level to prevent leading punctuation."""
    pPr = p._p.get_or_add_pPr()
    pPr.set("eaLnBrk", "1")
    pPr.set("latinLnBrk", "0")
    pPr.set("hangingPunct", "1")
    defRPr = pPr.find(qn("a:defRPr"))
    if defRPr is None:
        defRPr = OxmlElement("a:defRPr")
        pPr.append(defRPr)
    defRPr.set("lang", "zh-CN")


def _set_run_fonts(run, zh_font: str, en_font: str, is_cjk: bool):
    """Assign exact font and language per split run so PowerPoint applies native CJK kinsoku (避头尾)."""
    target_face = zh_font if is_cjk else en_font
    run.font.name = target_face
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", "zh-CN" if is_cjk else "en-US")
    for tag, face in (("a:latin", target_face), ("a:ea", zh_font), ("a:cs", en_font)):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", face)


def _set_baseline(run, offset_pct: int):
    rPr = run._r.get_or_add_rPr()
    rPr.set("baseline", str(offset_pct))


def _emit_split_runs(
    p,
    text: str,
    size_pt: float,
    color: RGBColor,
    bold: bool,
    italic: bool,
    zh_font: str,
    en_font: str,
    baseline: int = 0,
):
    if not text:
        return
    parts = _CJK_RE.split(text)
    for part in parts:
        if not part:
            continue
        is_cjk = bool(_CJK_RE.fullmatch(part))
        run = p.add_run()
        run.text = part
        run.font.size = Pt(size_pt)
        run.font.color.rgb = color
        run.font.bold = bold
        run.font.italic = italic if not is_cjk else False
        _set_run_fonts(run, zh_font, en_font, is_cjk)
        if baseline != 0:
            _set_baseline(run, baseline)


def _emit_math_expr(
    p,
    expr: str,
    size_pt: float,
    color: RGBColor,
    bold: bool,
    zh_font: str,
    en_font: str,
):
    """Render inline math like $k_{B}$, $R^{2}$, $\\Delta f$, $2 f_{0} v \\cos\\theta / c$."""
    # Support common TeX escapes gracefully if passed
    expr = (
        expr.replace("\\Delta", "Δ")
        .replace("\\theta", "θ")
        .replace("\\eta", "η")
        .replace("\\tau", "τ")
        .replace("\\pi", "π")
        .replace("\\mu", "μ")
        .replace("\\times", "×")
        .replace("\\cdot", "·")
        .replace("\\pm", "±")
        .replace("\\cos", "cos")
        .replace("\\sin", "sin")
        .replace("\\tan", "tan")
    )
    sub_sup_re = re.compile(r"(_\{[^}]+\}|\^\{[^}]+\}|_[A-Za-z0-9]+|\^[A-Za-z0-9+-]+)")
    pieces = sub_sup_re.split(expr)
    for piece in pieces:
        if not piece:
            continue
        if piece.startswith("_"):
            inner = piece[2:-1] if piece.startswith("_{") else piece[1:]
            is_italic_sub = len(inner) == 1 and inner.islower() and inner.isalpha()
            _emit_split_runs(
                p, inner, size_pt, color, bold, is_italic_sub, zh_font, en_font, baseline=-25000
            )
        elif piece.startswith("^"):
            inner = piece[2:-1] if piece.startswith("^{") else piece[1:]
            _emit_split_runs(
                p, inner, size_pt, color, bold, False, zh_font, en_font, baseline=30000
            )
        else:
            # Separate upright Δ and math functions (cos/sin/ln...) even when adjacent to Greek/Latin vars like cosθ or Δf
            token_pat = r"(Δ|cos|sin|tan|cot|sec|csc|log|ln|exp|max|min|lim|det|[A-Za-z\u0370-\u03ff]+)"
            for seg in re.split(token_pat, piece):
                if not seg:
                    continue
                if seg == "Δ" or seg.lower() in _MATH_FUNC_WORDS:
                    _emit_split_runs(p, seg, size_pt, color, bold, False, zh_font, en_font)
                else:
                    is_var = bool(re.fullmatch(r"[A-Za-z\u0370-\u03ff]+", seg))
                    _emit_split_runs(p, seg, size_pt, color, bold, is_var, zh_font, en_font)


def _find_matching_brace(text: str, open_idx: int) -> int:
    """Find matching '}' for '{' at open_idx, respecting nested braces."""
    depth = 0
    for i in range(open_idx, len(text)):
        if text[i] == "{":
            depth += 1
        elif text[i] == "}":
            depth -= 1
            if depth == 0:
                return i
    return -1


def _parse_rich_tokens(
    p,
    text: str,
    size_pt: float,
    color: RGBColor,
    bold: bool,
    italic: bool,
    zh_font: str,
    en_font: str,
):
    """Balanced recursive parser: safely handles nested {red:**$R^{2}$ = 0.9986**} without truncation."""
    i = 0
    n = len(text)
    buf = []

    def flush():
        if buf:
            _emit_split_runs(p, "".join(buf), size_pt, color, bold, italic, zh_font, en_font)
            buf.clear()

    while i < n:
        # 1. {red:...} or {blue:...}
        if text.startswith("{red:", i) or text.startswith("{blue:", i):
            close_idx = _find_matching_brace(text, i)
            if close_idx != -1:
                flush()
                is_red = text.startswith("{red:", i)
                inner = text[i + (5 if is_red else 6) : close_idx]
                _parse_rich_tokens(
                    p, inner, size_pt, ACAD_RED if is_red else ACAD_BLUE, bold, italic, zh_font, en_font
                )
                i = close_idx + 1
                continue
        # 2. **bold**
        if text.startswith("**", i):
            end_bold = text.find("**", i + 2)
            if end_bold != -1:
                flush()
                inner = text[i + 2 : end_bold]
                _parse_rich_tokens(p, inner, size_pt, color, True, italic, zh_font, en_font)
                i = end_bold + 2
                continue
        # 3. $math$
        if text[i] == "$":
            end_math = text.find("$", i + 1)
            if end_math != -1:
                flush()
                _emit_math_expr(p, text[i + 1 : end_math], size_pt, color, bold, zh_font, en_font)
                i = end_math + 1
                continue
        # 4. Standalone ^{...} or _{...}
        if (text.startswith("^{", i) or text.startswith("_{", i)):
            close_idx = _find_matching_brace(text, i + 1)
            if close_idx != -1:
                flush()
                is_sup = text[i] == "^"
                inner = text[i + 2 : close_idx]
                _emit_split_runs(
                    p,
                    inner,
                    size_pt,
                    color,
                    bold,
                    False,
                    zh_font,
                    en_font,
                    baseline=30000 if is_sup else -25000,
                )
                i = close_idx + 1
                continue
        buf.append(text[i])
        i += 1
    flush()


def estimate_text_height_in(
    items: Sequence[str],
    width_in: float,
    size_pt: float,
    line_spacing: float = 1.5,
    space_after: float = 12,
    prefix_chars: float = 2.0,
) -> float:
    """Estimate actual rendered height (in inches) of rich-text paragraphs so textboxes hug text tightly."""
    usable_pt = max(60.0, (width_in - 0.16) * 72.0)
    total_pt = 6.0
    for idx, raw in enumerate(items):
        plain = _strip_markup(raw)
        text_pt = (prefix_chars * 0.55 + sum(0.98 if ord(c) > 127 else 0.48 for c in plain)) * size_pt
        n_lines = max(1, int((text_pt - 0.5) // usable_pt) + 1)
        total_pt += n_lines * size_pt * line_spacing
        if idx < len(items) - 1:
            total_pt += space_after
    return total_pt / 72.0


def add_rich_paragraph(
    tf,
    text: str,
    size_pt: float = 16,
    color: RGBColor = BLACK,
    bold: bool = False,
    italic: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    space_before: float = 0,
    space_after: float = 4,
    line_spacing: float = 1.2,
    zh_font: str = "Microsoft YaHei",
    en_font: str = "Times New Roman",
    first: bool = False,
):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    p.line_spacing = line_spacing
    _enable_ea_typography(p)
    # Prevent line breaks between number+unit ("2.1 s") and negative exponent ("cm^{-1}")
    text = re.sub(r"(\d)\s+([A-Za-z%°℃μΩ]+)", "\\1\u00a0\\2", text)
    text = re.sub(r"\^\{-([0-9]+)\}", "^{\u2212\\1}", text)
    _parse_rich_tokens(p, text, size_pt, color, bold, italic, zh_font, en_font)
    return p


def _strip_markup(text: str) -> str:
    s = re.sub(r"\{(?:red|blue):", "", text)
    s = s.replace("}", "").replace("**", "").replace("$", "").replace("^{", "").replace("_{", "")
    return s


def _smart_balance_lines(text: str, max_single_chars: int = 38) -> Sequence[str]:
    """Keep concise conclusion on 1 line; if longer, split cleanly into 2 balanced semantic lines."""
    if "\n" in text:
        return [ln.strip() for ln in text.split("\n") if ln.strip()]
    plain = _strip_markup(text)
    # Approximate CJK-equivalent width (2 ASCII ~ 1 CJK)
    eff_len = sum(1.0 if ord(ch) > 127 else 0.55 for ch in plain)
    if eff_len <= max_single_chars:
        return [text]
    # Find punctuation break (comma/semicolon) outside braces/math closest to midpoint
    candidates = []
    brace_depth = 0
    in_math = False
    for idx, ch in enumerate(text):
        if ch == "{":
            brace_depth += 1
        elif ch == "}":
            brace_depth = max(0, brace_depth - 1)
        elif ch == "$":
            in_math = not in_math
        elif brace_depth == 0 and not in_math and ch in ("，", "；", "、"):
            candidates.append(idx + 1)
    if candidates:
        mid = len(text) / 2.0
        split_at = min(candidates, key=lambda pos: abs(pos - mid))
        left, right = text[:split_at].strip(), text[split_at:].strip()
        if left and right:
            return [left, right]
    return [text]


def _clear_table_style(tbl):
    """Strip built-in PowerPoint tableStyleId so custom three-line borders render reliably."""
    tblPr = tbl._tbl.tblPr
    if tblPr is None:
        return
    for attr in ("bandRow", "bandCol", "firstRow", "lastRow", "firstCol", "lastCol"):
        if attr in tblPr.attrib:
            del tblPr.attrib[attr]
    style_el = tblPr.find(qn("a:tableStyleId"))
    if style_el is not None:
        tblPr.remove(style_el)


def _set_cell_borders(
    cell,
    top_pt: Optional[float] = None,
    bottom_pt: Optional[float] = None,
    left_pt: Optional[float] = None,
    right_pt: Optional[float] = None,
    color_hex: str = "1A1A1A",
):
    """Insert a:lnL, a:lnR, a:lnT, a:lnB in strict OOXML order BEFORE a:solidFill/a:noFill."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)

    def make_ln(tag: str, w_pt: Optional[float]):
        ln = OxmlElement(tag)
        if w_pt is None or w_pt <= 0:
            ln.append(OxmlElement("a:noFill"))
        else:
            ln.set("w", str(int(w_pt * 12700)))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            ln.set("algn", "ctr")
            sf = OxmlElement("a:solidFill")
            srgb = OxmlElement("a:srgbClr")
            srgb.set("val", color_hex)
            sf.append(srgb)
            ln.append(sf)
            dash = OxmlElement("a:prstDash")
            dash.set("val", "solid")
            ln.append(dash)
        return ln

    # Insert at start of tcPr in OOXML schema order: lnL, lnR, lnT, lnB
    nodes = [
        make_ln("a:lnL", left_pt),
        make_ln("a:lnR", right_pt),
        make_ln("a:lnT", top_pt),
        make_ln("a:lnB", bottom_pt),
    ]
    for idx, node in enumerate(nodes):
        tcPr.insert(idx, node)


def _set_line_dash(shape, dash: str = "dash"):
    spPr = shape._element.spPr
    ln = spPr.find(qn("a:ln"))
    if ln is None:
        ln = OxmlElement("a:ln")
        spPr.append(ln)
    prst = ln.find(qn("a:prstDash"))
    if prst is None:
        prst = OxmlElement("a:prstDash")
        ln.append(prst)
    prst.set("val", dash)


class StyleDeck(SeminarMixin):
    """High-level builder enforcing personal academic PPT standards (v2 + optional seminar template)."""

    def __init__(
        self,
        mode: str = "formal",
        zh_font: str = "Microsoft YaHei",
        theme: str = "blue",
        institution: str = "",
        logo_path: str = "",
    ):
        if mode not in ("formal", "concise", "seminar"):
            raise ValueError("mode must be 'formal', 'concise', or 'seminar'")
        self.mode = mode
        self.zh_font = zh_font
        self.en_font = "Times New Roman"
        self.seminar_theme = get_seminar_theme(theme)
        self.institution = institution
        self.logo_path = logo_path
        self.prs = Presentation()
        self.prs.slide_width = SLIDE_W
        self.prs.slide_height = SLIDE_H
        self._blank = self.prs.slide_layouts[6]
        self._page_num = 0

    def _new_slide(self, count_page: bool = True):
        slide = self.prs.slides.add_slide(self._blank)
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = WHITE
        if count_page:
            self._page_num += 1
        return slide

    def _add_clean_shape(self, slide, shape_type, left, top, width, height):
        sh = slide.shapes.add_shape(shape_type, left, top, width, height)
        _clear_shape_effects(sh)
        return sh

    def _add_clean_line(self, slide, x1, y1, x2, y2, color: RGBColor = NAVY, width_pt: float = 1.5, dash: str = "solid"):
        conn = slide.shapes.add_connector(1, x1, y1, x2, y2)
        _clear_shape_effects(conn)
        conn.line.color.rgb = color
        conn.line.width = Pt(width_pt)
        if dash != "solid":
            _set_line_dash(conn, dash)
        return conn

    def add_page_number(self, slide):
        tb = slide.shapes.add_textbox(Inches(12.25), Inches(7.06), Inches(0.82), Inches(0.30))
        tf = tb.text_frame
        tf.word_wrap = False
        add_rich_paragraph(
            tf,
            str(self._page_num),
            size_pt=12.5,
            color=MUTED_GRAY,
            align=PP_ALIGN.RIGHT,
            space_after=0,
            zh_font=self.zh_font,
            en_font=self.en_font,
            first=True,
        )

    # ---------------- Cover ----------------
    def add_cover(
        self,
        title: str,
        subtitle: str = "",
        meta_lines: Optional[Sequence[str]] = None,
        date_text: str = "",
        **kwargs,
    ):
        if self.mode == "seminar":
            return self._seminar_add_cover(
                title=title, subtitle=subtitle, meta_lines=meta_lines, date_text=date_text, **kwargs
            )
        slide = self._new_slide(count_page=True)
        if self.mode == "formal":
            if subtitle:
                tb_top = slide.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.73), Inches(0.9))
                tf_top = tb_top.text_frame
                tf_top.word_wrap = True
                add_rich_paragraph(
                    tf_top, subtitle, size_pt=30, color=BLACK, bold=True, align=PP_ALIGN.CENTER,
                    zh_font=self.zh_font, en_font=self.en_font, first=True
                )
            banner = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(2.95), SLIDE_W, Inches(4.55)
            )
            banner.fill.solid()
            banner.fill.fore_color.rgb = NAVY
            banner.line.fill.background()

            tb_title = slide.shapes.add_textbox(Inches(1.0), Inches(3.45), Inches(11.33), Inches(1.85))
            tf_t = tb_title.text_frame
            tf_t.word_wrap = True
            for i, line in enumerate(title.split("\n")):
                add_rich_paragraph(
                    tf_t, line, size_pt=38, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                    space_after=8, zh_font=self.zh_font, en_font=self.en_font, first=(i == 0)
                )

            self._add_clean_line(
                slide, Inches(3.7), Inches(5.45), Inches(9.63), Inches(5.45), WHITE, 1.5, "dash"
            )

            info_parts = list(meta_lines or [])
            if date_text:
                info_parts.append(date_text)
            if info_parts:
                tb_dt = slide.shapes.add_textbox(Inches(1.2), Inches(5.72), Inches(10.93), Inches(1.1))
                tf_dt = tb_dt.text_frame
                tf_dt.word_wrap = True
                if len(info_parts) <= 2:
                    add_rich_paragraph(
                        tf_dt, "   |   ".join(info_parts), size_pt=19, color=WHITE, bold=False,
                        align=PP_ALIGN.CENTER, zh_font=self.zh_font, en_font=self.en_font, first=True
                    )
                else:
                    add_rich_paragraph(
                        tf_dt, "   |   ".join(info_parts[:-1]), size_pt=18, color=WHITE,
                        align=PP_ALIGN.CENTER, space_after=6, zh_font=self.zh_font, en_font=self.en_font, first=True
                    )
                    add_rich_paragraph(
                        tf_dt, info_parts[-1], size_pt=19, color=WHITE, bold=True,
                        align=PP_ALIGN.CENTER, zh_font=self.zh_font, en_font=self.en_font
                    )
        else:
            self._add_clean_line(slide, Inches(0.45), Inches(0.92), Inches(12.88), Inches(0.92), NAVY, 2.0)

            tb_t = slide.shapes.add_textbox(Inches(0.8), Inches(1.85), Inches(11.73), Inches(1.25))
            tf_t = tb_t.text_frame
            tf_t.word_wrap = True
            add_rich_paragraph(
                tf_t, title.replace("\n", " "), size_pt=36, color=BLACK, bold=True, align=PP_ALIGN.CENTER,
                zh_font=self.zh_font, en_font=self.en_font, first=True
            )
            if subtitle:
                tb_sub = slide.shapes.add_textbox(Inches(1.2), Inches(3.15), Inches(10.93), Inches(0.75))
                tf_sub = tb_sub.text_frame
                add_rich_paragraph(
                    tf_sub, subtitle, size_pt=24, color=NAVY, align=PP_ALIGN.CENTER,
                    zh_font=self.zh_font, en_font=self.en_font, first=True
                )
            band = self._add_clean_shape(
                slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(4.35), SLIDE_W, Inches(2.05)
            )
            band.fill.solid()
            band.fill.fore_color.rgb = NAVY
            band.line.fill.background()

            items = list(meta_lines or [])
            if date_text:
                items.append(f"日期：{date_text}")
            if items:
                left_items = items[0::2]
                right_items = items[1::2]
                for col_idx, col_items in enumerate((left_items, right_items)):
                    x = Inches(1.85) if col_idx == 0 else Inches(7.35)
                    tb_m = slide.shapes.add_textbox(x, Inches(4.72), Inches(5.0), Inches(1.4))
                    tf_m = tb_m.text_frame
                    tf_m.word_wrap = True
                    for idx, item in enumerate(col_items):
                        add_rich_paragraph(
                            tf_m, f"•  {item}", size_pt=19, color=WHITE, space_after=14,
                            zh_font=self.zh_font, en_font=self.en_font, first=(idx == 0)
                        )
        return slide

    # ---------------- TOC (Upgraded Navy Formal TOC) ----------------
    def add_toc(self, sections: Sequence[str], subtitles: Optional[Sequence[str]] = None):
        if self.mode == "seminar":
            return self._seminar_add_toc(sections=sections, subtitles=subtitles)
        slide = self._new_slide(count_page=True)
        left_w = 4.45 if self.mode == "formal" else 4.6
        left_bg = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(left_w), SLIDE_H
        )
        left_bg.fill.solid()
        left_bg.fill.fore_color.rgb = NAVY
        left_bg.line.fill.background()

        if self.mode == "formal":
            # Subtle white accent bar inside navy panel
            tb_l = slide.shapes.add_textbox(Inches(0.5), Inches(2.55), Inches(left_w - 1.0), Inches(1.9))
            tf_l = tb_l.text_frame
            add_rich_paragraph(
                tf_l, "目录", size_pt=46, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                space_after=8, zh_font=self.zh_font, en_font=self.en_font, first=True
            )
            add_rich_paragraph(
                tf_l, "CONTENTS", size_pt=20, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                zh_font=self.zh_font, en_font=self.en_font
            )
            self._add_clean_line(
                slide, Inches(1.45), Inches(4.48), Inches(left_w - 1.45), Inches(4.48), WHITE, 1.5
            )

            n = max(len(sections), 1)
            start_y = 1.25 if n >= 5 else 1.55
            step_y = min(1.22, 5.15 / n)
            for idx, sec in enumerate(sections, 1):
                y = start_y + (idx - 1) * step_y
                # Flat crisp navy rounded square badge (no shadow)
                badge = self._add_clean_shape(
                    slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(5.15), Inches(y), Inches(0.68), Inches(0.58)
                )
                badge.adjustments[0] = 0.18
                badge.fill.solid()
                badge.fill.fore_color.rgb = NAVY
                badge.line.fill.background()
                tf_b = badge.text_frame
                tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
                add_rich_paragraph(
                    tf_b, f"{idx:02d}", size_pt=18, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                    space_after=0, zh_font=self.zh_font, en_font=self.en_font, first=True
                )

                tb_s = slide.shapes.add_textbox(Inches(6.05), Inches(y + 0.04), Inches(6.5), Inches(0.55))
                tf_s = tb_s.text_frame
                add_rich_paragraph(
                    tf_s, sec, size_pt=24, color=BLACK, bold=True, space_after=0,
                    zh_font=self.zh_font, en_font=self.en_font, first=True
                )
                if subtitles and idx - 1 < len(subtitles) and subtitles[idx - 1]:
                    tb_sub = slide.shapes.add_textbox(Inches(6.05), Inches(y + 0.56), Inches(6.5), Inches(0.35))
                    tf_sub = tb_sub.text_frame
                    add_rich_paragraph(
                        tf_sub, subtitles[idx - 1], size_pt=13.5, color=MUTED_GRAY, space_after=0,
                        zh_font=self.zh_font, en_font=self.en_font, first=True
                    )
                if idx < n:
                    self._add_clean_line(
                        slide, Inches(5.15), Inches(y + step_y - 0.22), Inches(12.45), Inches(y + step_y - 0.22),
                        BORDER_GRAY, 0.75
                    )
            self.add_page_number(slide)
        else:
            tb_l = slide.shapes.add_textbox(Inches(0.5), Inches(2.95), Inches(left_w - 1.0), Inches(1.4))
            tf_l = tb_l.text_frame
            add_rich_paragraph(
                tf_l, "目录", size_pt=48, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                zh_font=self.zh_font, en_font=self.en_font, first=True
            )
            self._add_clean_line(slide, Inches(left_w), Inches(1.05), Inches(12.88), Inches(1.05), NAVY, 1.75)

            n = max(len(sections), 1)
            step_y = min(1.15, 5.0 / n)
            for idx, sec in enumerate(sections, 1):
                y = 1.75 + (idx - 1) * step_y
                tb_s = slide.shapes.add_textbox(Inches(5.35), Inches(y), Inches(7.2), Inches(0.7))
                tf_s = tb_s.text_frame
                add_rich_paragraph(
                    tf_s, f"{{blue:**{idx:02d}**}}    **{sec}**", size_pt=25, color=BLACK, space_after=0,
                    zh_font=self.zh_font, en_font=self.en_font, first=True
                )
                if idx < n:
                    self._add_clean_line(
                        slide, Inches(5.35), Inches(y + step_y - 0.25), Inches(12.45), Inches(y + step_y - 0.25),
                        BORDER_GRAY, 0.75
                    )
            self.add_page_number(slide)
        return slide

    # ---------------- Section Divider (formal) ----------------
    def add_section_divider(self, part_label: str, title: str, key_points: Optional[Sequence[str]] = None):
        slide = self._new_slide(count_page=True)
        left_bg = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(4.8), SLIDE_H
        )
        left_bg.fill.solid()
        left_bg.fill.fore_color.rgb = NAVY
        left_bg.line.fill.background()

        circle = self._add_clean_shape(
            slide, MSO_SHAPE.OVAL, Inches(1.75), Inches(2.4), Inches(1.3), Inches(1.3)
        )
        circle.fill.solid()
        circle.fill.fore_color.rgb = WHITE
        circle.line.fill.background()
        tf_c = circle.text_frame
        tf_c.vertical_anchor = MSO_ANCHOR.MIDDLE
        num_match = re.search(r"\d+", part_label)
        badge_txt = f"{int(num_match.group(0)):02d}" if num_match else "§"
        add_rich_paragraph(
            tf_c, badge_txt, size_pt=30, color=NAVY, bold=True, align=PP_ALIGN.CENTER,
            space_after=0, zh_font=self.zh_font, en_font=self.en_font, first=True
        )

        tb_p = slide.shapes.add_textbox(Inches(0.5), Inches(3.95), Inches(3.8), Inches(0.65))
        tf_p = tb_p.text_frame
        add_rich_paragraph(
            tf_p, part_label, size_pt=22, color=WHITE, align=PP_ALIGN.CENTER,
            zh_font=self.zh_font, en_font=self.en_font, first=True
        )

        title_y = 2.65 if key_points else 3.05
        tb_t = slide.shapes.add_textbox(Inches(5.6), Inches(title_y), Inches(7.1), Inches(1.1))
        tf_t = tb_t.text_frame
        tf_t.word_wrap = True
        add_rich_paragraph(
            tf_t, title, size_pt=40, color=BLACK, bold=True,
            zh_font=self.zh_font, en_font=self.en_font, first=True
        )
        if key_points:
            self._add_clean_line(slide, Inches(5.6), Inches(title_y + 1.08), Inches(9.2), Inches(title_y + 1.08), NAVY, 2.0)
            self.add_bullets(slide, key_points, 5.6, title_y + 1.3, 6.8, 2.2, size_pt=17, bullet="• ", space_after=8)
        self.add_page_number(slide)
        return slide

    # ---------------- Content Slide Header ----------------
    def add_content_slide(
        self,
        section_title: str,
        subtitle: str = "",
        section_num: str = "",
        process_steps: Optional[Sequence[str]] = None,
        active_step: int = -1,
        show_page_num: bool = False,
    ):
        if self.mode == "seminar":
            return self._seminar_add_content_slide(
                section_title=section_title,
                subtitle=subtitle,
                section_num=section_num,
                show_page_num=show_page_num,
            )
        slide = self._new_slide(count_page=True)
        if self.mode == "formal":
            dot = self._add_clean_shape(
                slide, MSO_SHAPE.OVAL, Inches(0.50), Inches(0.35), Inches(0.22), Inches(0.22)
            )
            dot.fill.solid()
            dot.fill.fore_color.rgb = NAVY
            dot.line.fill.background()

            header_w = Inches(6.05) if process_steps else Inches(11.8)
            tb_h = slide.shapes.add_textbox(Inches(0.80), Inches(0.21), header_w, Inches(0.56))
            tf_h = tb_h.text_frame
            tf_h.word_wrap = False
            header_text = f"{{blue:**{section_title}**}}"
            if subtitle:
                header_text += f"  ➢  **{subtitle}**"
            # Keep header font size strictly consistent (21pt) across ALL slides — never shrink per slide
            add_rich_paragraph(
                tf_h, header_text, size_pt=21, color=BLACK, space_after=0,
                zh_font=self.zh_font, en_font=self.en_font, first=True
            )

            if process_steps:
                self._add_process_bar(slide, process_steps, active_step)

            self._add_clean_line(
                slide, Inches(0.5), Inches(0.88), Inches(12.83), Inches(0.88), BLACK, 1.25, "dash"
            )
            self.add_page_number(slide)
        else:
            title_str = f"{{blue:**{section_num}**}}  **{section_title}**" if section_num else f"**{section_title}**"
            header_w = Inches(5.8) if process_steps else Inches(12.3)
            tb_h = slide.shapes.add_textbox(Inches(0.5), Inches(0.22), header_w, Inches(0.58))
            tf_h = tb_h.text_frame
            add_rich_paragraph(
                tf_h, title_str, size_pt=25, color=BLACK, space_after=0,
                zh_font=self.zh_font, en_font=self.en_font, first=True
            )
            if process_steps:
                self._add_process_bar(slide, process_steps, active_step)

            self._add_clean_line(slide, Inches(0.45), Inches(0.92), Inches(12.88), Inches(0.92), NAVY, 1.75)

            if subtitle:
                tb_sub = slide.shapes.add_textbox(Inches(0.5), Inches(1.04), Inches(12.3), Inches(0.46))
                tf_sub = tb_sub.text_frame
                add_rich_paragraph(
                    tf_sub, f"➢  {subtitle}", size_pt=19.5, color=BLACK, space_after=0,
                    zh_font=self.zh_font, en_font=self.en_font, first=True
                )
            self.add_page_number(slide)
        return slide

    def _add_process_bar(self, slide, steps: Sequence[str], active_idx: int):
        """Upgraded flat academic stepper: completed=navy pill, active=academic red pill, pending=white pill."""
        n = len(steps)
        if n == 0:
            return
        total_w = 5.80
        start_x = 12.83 - total_w
        gap = 0.20
        pill_w = (total_w - gap * (n - 1)) / n
        pill_h = 0.40
        y = 0.26

        # Connecting horizontal spine line behind pills
        self._add_clean_line(
            slide,
            Inches(start_x + 0.1),
            Inches(y + pill_h / 2),
            Inches(12.83 - 0.1),
            Inches(y + pill_h / 2),
            NAVY,
            1.25,
        )

        for i, label in enumerate(steps):
            x = start_x + i * (pill_w + gap)
            pill = self._add_clean_shape(
                slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(pill_w), Inches(pill_h)
            )
            pill.adjustments[0] = 0.35
            pill.fill.solid()

            if i == active_idx:
                pill.fill.fore_color.rgb = ACAD_RED
                pill.line.fill.background()
                txt_color = WHITE
                is_bold = True
            elif i < active_idx:
                pill.fill.fore_color.rgb = NAVY
                pill.line.fill.background()
                txt_color = WHITE
                is_bold = False
            else:
                pill.fill.fore_color.rgb = WHITE
                pill.line.color.rgb = NAVY
                pill.line.width = Pt(1.0)
                txt_color = NAVY
                is_bold = False

            tf = pill.text_frame
            tf.word_wrap = False
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.03)
            tf.margin_right = Inches(0.03)
            tf.margin_top = Inches(0)
            tf.margin_bottom = Inches(0)
            add_rich_paragraph(
                tf,
                f"{i + 1}.{label}",
                size_pt=11.5,
                color=txt_color,
                bold=is_bold,
                align=PP_ALIGN.CENTER,
                space_after=0,
                zh_font=self.zh_font,
                en_font=self.en_font,
                first=True,
            )

    # ---------------- Reusable Components ----------------
    def add_conclusion_bar(self, slide, text: str, top_in: float = 6.26, height_in: float = 0.68):
        """Signature formal-mode bottom takeaway bar: prefer single line (up to ~45 CJK chars), wrap cleanly only when needed."""
        lines = _smart_balance_lines(text, max_single_chars=45)
        eff_h = height_in if len(lines) == 1 else max(height_in, 0.74)
        eff_size = 17.0 if len(lines) == 1 else 16.0

        bar = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(top_in), Inches(0.08), Inches(eff_h)
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = NAVY
        bar.line.fill.background()

        bg = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(0.58), Inches(top_in), Inches(12.25), Inches(eff_h)
        )
        bg.fill.solid()
        bg.fill.fore_color.rgb = ICE_BLUE
        bg.line.fill.background()

        tf = bg.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.18)
        tf.margin_right = Inches(0.18)
        tf.margin_top = Inches(0.04)
        tf.margin_bottom = Inches(0.04)
        for idx, ln in enumerate(lines):
            add_rich_paragraph(
                tf, ln, size_pt=eff_size, color=BLACK, bold=True, align=PP_ALIGN.CENTER,
                space_after=2 if idx < len(lines) - 1 else 0, line_spacing=1.12,
                zh_font=self.zh_font, en_font=self.en_font, first=(idx == 0)
            )
        return bg

    def add_concise_conclusion(self, slide, text: str, top_in: float = 6.52):
        """Concise-mode centered bottom conclusion: prefer single line (up to ~46 CJK chars)."""
        lines = _smart_balance_lines(text, max_single_chars=46)
        eff_size = 16.5 if len(lines) == 1 else 15.5
        tb = slide.shapes.add_textbox(Inches(0.45), Inches(top_in), Inches(12.43), Inches(0.62))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        for idx, ln in enumerate(lines):
            add_rich_paragraph(
                tf, ln, size_pt=eff_size, color=ACAD_RED, bold=True, align=PP_ALIGN.CENTER,
                space_after=2 if idx < len(lines) - 1 else 0, line_spacing=1.15,
                zh_font=self.zh_font, en_font=self.en_font, first=(idx == 0)
            )
        return tb

    def add_figure(
        self,
        slide,
        img_path: str,
        left_in: float,
        top_in: float,
        width_in: Optional[float] = None,
        height_in: Optional[float] = None,
        caption: str = "",
        note: str = "",
        caption_size_pt: float = 14,
    ):
        """Place image with mandatory caption strictly BELOW the image."""
        kwargs = {}
        if width_in is not None:
            kwargs["width"] = Inches(width_in)
        if height_in is not None:
            kwargs["height"] = Inches(height_in)
        pic = slide.shapes.add_picture(img_path, Inches(left_in), Inches(top_in), **kwargs)
        bottom_in = (pic.top + pic.height) / 914400.0
        pic_w_in = pic.width / 914400.0
        pic_l_in = pic.left / 914400.0

        cur_y = bottom_in + 0.06
        if caption:
            tb = slide.shapes.add_textbox(Inches(pic_l_in - 0.15), Inches(cur_y), Inches(pic_w_in + 0.3), Inches(0.36))
            tf = tb.text_frame
            tf.word_wrap = True
            add_rich_paragraph(
                tf, caption, size_pt=caption_size_pt, color=BLACK, align=PP_ALIGN.CENTER,
                space_after=2, zh_font=self.zh_font, en_font=self.en_font, first=True
            )
            cur_y += 0.34
        if note:
            tb_n = slide.shapes.add_textbox(Inches(pic_l_in - 0.15), Inches(cur_y), Inches(pic_w_in + 0.3), Inches(0.34))
            tf_n = tb_n.text_frame
            tf_n.word_wrap = True
            add_rich_paragraph(
                tf_n, note, size_pt=11.5, color=MUTED_GRAY, align=PP_ALIGN.CENTER,
                space_after=0, zh_font=self.zh_font, en_font=self.en_font, first=True
            )
        return pic

    def add_three_line_table(
        self,
        slide,
        headers: Sequence[str],
        rows: Sequence[Sequence[str]],
        left_in: float,
        top_in: float,
        width_in: float,
        title: str = "",
        col_widths_in: Optional[Sequence[float]] = None,
        font_size_pt: float = 14.5,
        row_height_in: Optional[float] = None,
        note: str = "",
    ):
        """Strict academic three-line table: pure white background, adaptive spacious row height for short tables, crisp gap below title."""
        cur_y = top_in
        if title:
            tb_t = slide.shapes.add_textbox(Inches(left_in), Inches(cur_y), Inches(width_in), Inches(0.38))
            tf_t = tb_t.text_frame
            tf_t.word_wrap = True
            add_rich_paragraph(
                tf_t, title, size_pt=15, color=BLACK, bold=True, align=PP_ALIGN.CENTER,
                space_after=2, zh_font=self.zh_font, en_font=self.en_font, first=True
            )
            cur_y += 0.44

        n_rows = len(rows) + 1
        n_cols = len(headers)
        if row_height_in is not None:
            row_h = row_height_in
        elif n_rows <= 5:
            row_h = 0.56
        elif n_rows <= 6:
            row_h = 0.46
        else:
            row_h = 0.36
        tbl_shape = slide.shapes.add_table(
            n_rows, n_cols, Inches(left_in), Inches(cur_y), Inches(width_in), Inches(row_h * n_rows)
        )
        tbl = tbl_shape.table
        _clear_table_style(tbl)

        if col_widths_in:
            for c_idx, w in enumerate(col_widths_in):
                tbl.columns[c_idx].width = Inches(w)

        for r_idx in range(n_rows):
            is_header = r_idx == 0
            is_last = r_idx == n_rows - 1
            data_row = headers if is_header else rows[r_idx - 1]
            for c_idx, val in enumerate(data_row):
                cell = tbl.cell(r_idx, c_idx)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.margin_left = Inches(0.05)
                cell.margin_right = Inches(0.05)
                cell.margin_top = Inches(0.04)
                cell.margin_bottom = Inches(0.04)

                # Strict white background (NO colored fill)
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE

                # Strict three-line rules (top 1.5pt, mid 1.0pt, bottom 1.5pt; no vertical or inner lines)
                if is_header:
                    _set_cell_borders(cell, top_pt=1.5, bottom_pt=1.0, left_pt=None, right_pt=None, color_hex="1A1A1A")
                elif is_last:
                    _set_cell_borders(cell, top_pt=None, bottom_pt=1.5, left_pt=None, right_pt=None, color_hex="1A1A1A")
                else:
                    _set_cell_borders(cell, top_pt=None, bottom_pt=None, left_pt=None, right_pt=None, color_hex="1A1A1A")

                tf = cell.text_frame
                tf.word_wrap = True
                add_rich_paragraph(
                    tf,
                    str(val),
                    size_pt=font_size_pt,
                    color=BLACK,
                    bold=is_header,
                    align=PP_ALIGN.CENTER,
                    space_after=0,
                    line_spacing=1.08,
                    zh_font=self.zh_font,
                    en_font=self.en_font,
                    first=True,
                )

        if note:
            tbl_bottom = cur_y + row_h * n_rows + 0.06
            tb_n = slide.shapes.add_textbox(Inches(left_in), Inches(tbl_bottom), Inches(width_in), Inches(0.34))
            tf_n = tb_n.text_frame
            tf_n.word_wrap = True
            add_rich_paragraph(
                tf_n, note, size_pt=11.5, color=MUTED_GRAY, align=PP_ALIGN.LEFT,
                space_after=0, zh_font=self.zh_font, en_font=self.en_font, first=True
            )
        return tbl_shape

    def add_wireframe_box(
        self,
        slide,
        text: str,
        left_in: float,
        top_in: float,
        width_in: float,
        height_in: float,
        border_color: RGBColor = BLACK,
        size_pt: float = 16,
        bold: bool = False,
        rounded: bool = True,
        align: PP_ALIGN = PP_ALIGN.CENTER,
        line_spacing: float = 1.5,
        space_after: float = 4,
    ):
        """Clean wireframe box: NO background fill, NO shadow, 1.5x spacious line spacing."""
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
        sh = self._add_clean_shape(
            slide, shape_type, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)
        )
        if rounded:
            sh.adjustments[0] = 0.08
        sh.fill.background()
        sh.line.color.rgb = border_color
        sh.line.width = Pt(1.25)
        tf = sh.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.14)
        tf.margin_right = Inches(0.14)
        tf.margin_top = Inches(0.08)
        tf.margin_bottom = Inches(0.08)
        for i, line in enumerate(text.split("\n")):
            add_rich_paragraph(
                tf, line, size_pt=size_pt, color=BLACK, bold=bold, align=align,
                space_after=space_after if i < len(text.split("\n")) - 1 else 0,
                line_spacing=line_spacing, zh_font=self.zh_font, en_font=self.en_font, first=(i == 0)
            )
        return sh

    def add_light_card(
        self,
        slide,
        lines: Sequence[str],
        left_in: float,
        top_in: float,
        width_in: float,
        height_in: float,
        size_pt: float = 15.5,
    ):
        """Concise-mode allowed flat light-gray rounded card (#F2F4F7, zero shadow/ghosting)."""
        sh = self._add_clean_shape(
            slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)
        )
        sh.adjustments[0] = 0.06
        sh.fill.solid()
        sh.fill.fore_color.rgb = LIGHT_GRAY
        sh.line.fill.background()
        tf = sh.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.18)
        tf.margin_right = Inches(0.18)
        tf.margin_top = Inches(0.1)
        tf.margin_bottom = Inches(0.1)
        for i, line in enumerate(lines):
            add_rich_paragraph(
                tf, line, size_pt=size_pt, color=BLACK, align=PP_ALIGN.LEFT,
                space_after=4, line_spacing=1.22, zh_font=self.zh_font, en_font=self.en_font,
                first=(i == 0)
            )
        return sh

    def add_bullets(
        self,
        slide,
        items: Sequence[str],
        left_in: float,
        top_in: float,
        width_in: float,
        height_in: float,
        size_pt: float = 16.5,
        bullet: str = "• ",
        numbered: bool = False,
        space_after: float = 12,
        line_spacing: float = 1.5,
        valign: str = "middle",
        tight: bool = True,
    ):
        """Body bullet list: defaults to 1.5x line spacing, tight-fitted box vertically centered inside [top_in, top_in+height_in]."""
        prefix_len = 2.2 if (numbered or bullet) else 0.0
        est_h = estimate_text_height_in(items, width_in, size_pt, line_spacing, space_after, prefix_len)
        if tight and est_h < height_in:
            box_h = est_h + 0.04
            if valign == "middle":
                box_top = top_in + (height_in - box_h) / 2.0
            elif valign == "bottom":
                box_top = top_in + (height_in - box_h)
            else:
                box_top = top_in
        else:
            box_top = top_in
            box_h = height_in

        tb = slide.shapes.add_textbox(Inches(left_in), Inches(box_top), Inches(width_in), Inches(box_h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE if valign == "middle" else MSO_ANCHOR.TOP
        tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT if tight else MSO_AUTO_SIZE.NONE
        tf.margin_top = Inches(0.04)
        tf.margin_bottom = Inches(0.04)
        for i, item in enumerate(items, 1):
            prefix = f"**{i}.** " if numbered else (bullet or "")
            add_rich_paragraph(
                tf, f"{prefix}{item}",
                size_pt=size_pt, color=BLACK, space_after=space_after if i < len(items) else 0,
                line_spacing=line_spacing, zh_font=self.zh_font, en_font=self.en_font,
                first=(i == 1)
            )
        return tb

    def add_references(
        self,
        slide,
        refs: Sequence[str],
        left_in: float = 0.60,
        top_in: float = 1.15,
        width_in: float = 12.13,
        max_bottom_in: float = 6.75,
    ):
        """Adaptive GB/T 7714 reference list: scales font & spacing so fewer refs fill the page cleanly."""
        n = len(refs)
        if n <= 6:
            size_pt, space_after, line_spacing = 15.0, 18.0, 1.35
        elif n <= 9:
            size_pt, space_after, line_spacing = 13.5, 11.0, 1.28
        else:
            size_pt, space_after, line_spacing = 12.0, 6.0, 1.22

        avail_h = max_bottom_in - top_in
        est_h = estimate_text_height_in(refs, width_in, size_pt, line_spacing, space_after, 0.0)
        box_h = min(avail_h, est_h + 0.12)
        box_top = top_in + max(0.0, (avail_h - box_h) / 2.0)

        tb = slide.shapes.add_textbox(Inches(left_in), Inches(box_top), Inches(width_in), Inches(box_h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
        for i, ref in enumerate(refs):
            p = add_rich_paragraph(
                tf, ref, size_pt=size_pt, color=BLACK, align=PP_ALIGN.LEFT,
                space_after=space_after if i < n - 1 else 0, line_spacing=line_spacing,
                zh_font=self.zh_font, en_font=self.en_font, first=(i == 0)
            )
            # Hanging indent for [1] style references
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(int(Inches(0.36))))
            pPr.set("indent", str(-int(Inches(0.36))))
        return tb

    def add_ending(self, main_text: str = "敬请各位老师批评指正！", sub_text: str = "THANKS", **kwargs):
        if self.mode == "seminar":
            return self._seminar_add_ending(main_text=main_text, sub_text=sub_text, **kwargs)
        slide = self._new_slide(count_page=False)
        band = self._add_clean_shape(
            slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(2.25), SLIDE_W, Inches(3.0)
        )
        band.fill.solid()
        band.fill.fore_color.rgb = NAVY
        band.line.fill.background()

        tb = slide.shapes.add_textbox(Inches(1.0), Inches(2.95), Inches(11.33), Inches(1.2))
        tf = tb.text_frame
        add_rich_paragraph(
            tf, main_text, size_pt=40, color=WHITE, bold=False, align=PP_ALIGN.CENTER,
            zh_font=self.zh_font, en_font=self.en_font, first=True
        )
        if sub_text and self.mode == "formal":
            tb_s = slide.shapes.add_textbox(Inches(1.0), Inches(4.1), Inches(11.33), Inches(0.6))
            tf_s = tb_s.text_frame
            add_rich_paragraph(
                tf_s, sub_text, size_pt=20, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
                zh_font=self.zh_font, en_font=self.en_font, first=True
            )
        return slide

    def save(self, path: str):
        self.prs.save(path)
