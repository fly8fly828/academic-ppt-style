"""
Automated hard-metric auditor and PNG renderer for academic-ppt-style (v2).
Now also catches:
- Raw rich-text markup leakage ($, **, {red:, {blue:, ^{, _{)
- Residual PowerPoint theme shadow/ghosting (<a:effectRef idx != 0>)
- Colored fills inside academic three-line tables
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List

from pptx import Presentation
from pptx.oxml.ns import qn

ALLOWED_ZH_FONTS = {"Microsoft YaHei", "微软雅黑", "SimSun", "宋体"}
ALLOWED_EN_FONTS = {"Times New Roman"}
ALLOWED_SEMINAR_EN_FONTS = {"Times New Roman", "Segoe UI", "Arial", "Calibri", "Microsoft YaHei"}
_RAW_MARKUP_RE = re.compile(r"(\{red:|\{blue:|\*\*|\$|\^\{|_\{)")
_FORBIDDEN_PHRASES = ("聆听", "THANKS FOR LISTENING", "Thanks for listening")
_LATIN_DIGIT_RE = re.compile(r"[A-Za-z0-9]")
_CJK_RE = re.compile(r"[\u4e00-\u9fff]")


_SEMINAR_THEME_TEXT_COLORS = {
    "0B4A8B", "073466", "2E7AC7",  # 学术蓝
    "005832", "003D22", "1E7E52",  # 雅典绿
    "660874", "470552", "8A2E99",  # 品质紫
    "8B0012", "63000D", "B02537",  # 端庄红
}


def _is_allowed_text_color(hex_rgb: str) -> bool:
    if not hex_rgb or len(hex_rgb) != 6:
        return True
    if hex_rgb.upper() in _SEMINAR_THEME_TEXT_COLORS:
        return True
    r, g, b = int(hex_rgb[0:2], 16), int(hex_rgb[2:4], 16), int(hex_rgb[4:6], 16)
    # Pure white (on dark banners) or dark black (<= 65); DISALLOW mid/light gray text (hard to read on projectors)
    if max(r, g, b) - min(r, g, b) <= 22:
        return r <= 65 or r >= 235
    if r >= 150 and g <= 70 and b <= 70:
        return True
    if b >= 90 and b >= r + 25:
        return True
    return False


def audit_pptx(pptx_path: str, mode: str = "default") -> Dict[str, Any]:
    prs = Presentation(pptx_path)
    slide_w = prs.slide_width
    slide_h = prs.slide_height
    allow_linear_grad = (mode == "seminar")
    allowed_en = ALLOWED_SEMINAR_EN_FONTS if mode == "seminar" else ALLOWED_EN_FONTS

    issues: List[Dict[str, Any]] = []
    stats = {
        "slide_count": len(prs.slides),
        "en_font_violations": 0,
        "zh_font_violations": 0,
        "color_violations": 0,
        "raw_markup_leaks": 0,
        "small_font_warnings": 0,
        "out_of_bounds_shapes": 0,
        "forbidden_effects": 0,
        "table_fill_violations": 0,
    }

    def check_run(slide_idx: int, run, context: str, para_text: str = ""):
        txt = (run.text or "").strip()
        if not txt:
            return
        if _RAW_MARKUP_RE.search(txt):
            stats["raw_markup_leaks"] += 1
            issues.append({
                "slide": slide_idx,
                "type": "raw_markup",
                "detail": f"[{context}] 检测到未解析的富文本源码标记: {txt[:40]}",
            })
        for bad in _FORBIDDEN_PHRASES:
            if bad in txt:
                stats["raw_markup_leaks"] += 1
                issues.append({
                    "slide": slide_idx,
                    "type": "forbidden_phrase",
                    "detail": f"[{context}] 检测到禁用礼仪词“{bad}”（答辩结尾请改用“敬请各位老师批评指正！”）",
                })

        rPr = run._r.find(qn("a:rPr"))
        latin_face = None
        ea_face = None
        if rPr is not None:
            l_el = rPr.find(qn("a:latin"))
            e_el = rPr.find(qn("a:ea"))
            latin_face = l_el.get("typeface") if l_el is not None else None
            ea_face = e_el.get("typeface") if e_el is not None else None
        font_name = run.font.name

        has_cjk = bool(_CJK_RE.search(txt))
        has_latin = bool(_LATIN_DIGIT_RE.search(txt))

        if has_latin and not has_cjk:
            effective_en = latin_face or font_name
            if effective_en not in allowed_en:
                stats["en_font_violations"] += 1
                if stats["en_font_violations"] <= 15:
                    issues.append({
                        "slide": slide_idx,
                        "type": "en_font",
                        "detail": f"[{context}] 英文/数字字体不在规范内 (当前: {effective_en}): {txt[:30]}",
                    })
        if has_cjk:
            effective_zh = ea_face or font_name
            if effective_zh not in ALLOWED_ZH_FONTS:
                stats["zh_font_violations"] += 1
                if stats["zh_font_violations"] <= 15:
                    issues.append({
                        "slide": slide_idx,
                        "type": "zh_font",
                        "detail": f"[{context}] 中文未使用微软雅黑/宋体 (当前: {effective_zh}): {txt[:30]}",
                    })

        try:
            if run.font.color and run.font.color.type == 1 and run.font.color.rgb:
                hx = str(run.font.color.rgb)
                if not _is_allowed_text_color(hx):
                    stats["color_violations"] += 1
                    issues.append({
                        "slide": slide_idx,
                        "type": "text_color",
                        "detail": f"[{context}] 文字颜色超出红黑蓝灰白规范 (#{hx}): {txt[:30]}",
                    })
        except Exception:
            pass

        if run.font.size:
            pt = run.font.size.pt
            p_head = (para_text or txt).strip()
            is_note_or_ref = (
                p_head.startswith("注")
                or p_head.startswith("来源")
                or p_head.startswith("[")
                or txt.isdigit()
            )
            if pt < 10.5 or (pt < 12.5 and not is_note_or_ref and context != "process_bar"):
                stats["small_font_warnings"] += 1
                if stats["small_font_warnings"] <= 10:
                    issues.append({
                        "slide": slide_idx,
                        "type": "small_font",
                        "detail": f"[{context}] 字号偏小 ({pt:.1f}pt): {txt[:30]}",
                    })

    for s_idx, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if (
                sh.left < -100000
                or sh.top < -100000
                or (sh.left + sh.width) > slide_w + 150000
                or (sh.top + sh.height) > slide_h + 150000
            ):
                stats["out_of_bounds_shapes"] += 1
                issues.append({
                    "slide": s_idx,
                    "type": "out_of_bounds",
                    "detail": f"元素超出画布边界: {sh.name}",
                })

            # Check explicit effects OR theme effectRef shadow/ghosting
            spPr = sh._element.find(qn("p:spPr"))
            if spPr is not None:
                el = spPr.find(qn("a:effectLst"))
                has_explicit_effect = el is not None and len(list(el)) > 0
                has_grad = spPr.find(qn("a:gradFill")) is not None
                if has_explicit_effect or (has_grad and not allow_linear_grad):
                    stats["forbidden_effects"] += 1
                    issues.append({
                        "slide": s_idx,
                        "type": "forbidden_effect",
                        "detail": f"检测到禁止的渐变或显式阴影效果: {sh.name}",
                    })
            style_el = sh._element.find(qn("p:style"))
            if style_el is not None:
                eff_ref = style_el.find(qn("a:effectRef"))
                if eff_ref is not None and eff_ref.get("idx", "0") != "0":
                    stats["forbidden_effects"] += 1
                    issues.append({
                        "slide": s_idx,
                        "type": "theme_shadow",
                        "detail": f"形状残留默认主题阴影(会导致框内文字重影): {sh.name}",
                    })

            if sh.has_text_frame:
                ctx = "process_bar" if sh.top < 750000 and sh.left > 5500000 else "text"
                for p in sh.text_frame.paragraphs:
                    p_txt = p.text or ""
                    for run in p.runs:
                        check_run(s_idx, run, ctx, p_txt)
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        # Check no colored fill in three-line table
                        tcPr = cell._tc.find(qn("a:tcPr"))
                        if tcPr is not None:
                            sf = tcPr.find(qn("a:solidFill"))
                            if sf is not None:
                                srgb = sf.find(qn("a:srgbClr"))
                                if srgb is not None and srgb.get("val", "FFFFFF").upper() != "FFFFFF":
                                    stats["table_fill_violations"] += 1
                                    if stats["table_fill_violations"] <= 5:
                                        issues.append({
                                            "slide": s_idx,
                                            "type": "table_fill",
                                            "detail": f"三线表存在非白色背景填充 (#{srgb.get('val')})",
                                        })
                        for p in cell.text_frame.paragraphs:
                            p_txt = p.text or ""
                            for run in p.runs:
                                check_run(s_idx, run, "table", p_txt)

    passed = (
        stats["en_font_violations"] == 0
        and stats["zh_font_violations"] == 0
        and stats["color_violations"] == 0
        and stats["raw_markup_leaks"] == 0
        and stats["out_of_bounds_shapes"] == 0
        and stats["forbidden_effects"] == 0
        and stats["table_fill_violations"] == 0
    )
    return {"file": str(pptx_path), "passed": passed, "stats": stats, "issues": issues}


def render_pptx_to_pngs(pptx_path: str, out_dir: str) -> List[str]:
    abs_pptx = str(Path(pptx_path).resolve())
    abs_out = Path(out_dir).resolve()
    abs_out.mkdir(parents=True, exist_ok=True)
    pdf_path = abs_out / "_preview.pdf"

    ps_script = f"""
$ErrorActionPreference = 'Stop'
$ppt = New-Object -ComObject PowerPoint.Application
try {{
    $pres = $ppt.Presentations.Open('{abs_pptx}', $true, $false, $false)
    $pres.SaveAs('{str(pdf_path)}', 32)
    $pres.Close()
}} finally {{
    $ppt.Quit()
}}
"""
    res = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_script],
        capture_output=True,
        text=True,
        timeout=90,
    )
    if res.returncode != 0 or not pdf_path.exists():
        raise RuntimeError(f"PowerPoint PDF export failed: {res.stderr or res.stdout}")

    import fitz

    doc = fitz.open(str(pdf_path))
    png_paths: List[str] = []
    for i, page in enumerate(doc, 1):
        pix = page.get_pixmap(dpi=150)
        png_file = abs_out / f"slide_{i:02d}.png"
        pix.save(str(png_file))
        png_paths.append(str(png_file))
    doc.close()
    return png_paths


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    parser = argparse.ArgumentParser(description="Audit academic PPTX and optionally render PNGs.")
    parser.add_argument("pptx", help="Path to .pptx file")
    parser.add_argument("--mode", default="default", choices=["default", "formal", "concise", "seminar"], help="Audit mode (seminar allows subtle linear title gradients)")
    parser.add_argument("--render-dir", default="", help="Output directory for slide PNGs")
    parser.add_argument("--json-out", default="", help="Optional path to save audit JSON")
    args = parser.parse_args()

    report = audit_pptx(args.pptx, mode=args.mode)
    if args.render_dir:
        try:
            pngs = render_pptx_to_pngs(args.pptx, args.render_dir)
            report["rendered_pngs"] = pngs
        except Exception as exc:
            report["render_error"] = str(exc)

    if args.json_out:
        Path(args.json_out).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(report, ensure_ascii=False, indent=2))
    sys.exit(0 if report["passed"] else 2)


if __name__ == "__main__":
    main()
