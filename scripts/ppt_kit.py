#!/usr/bin/env python3
"""
Lightweight atomic toolkit for China Comservice HeXin (中通服和信科技有限公司) PPTX decks.

Design philosophy:
- Locks ONLY brand frame (official master template, VI palette, dual fonts, footer/page numbers)
  and cross-platform rendering safeguards (no default shadows, bold '+' -> '＋', inset accents).
- Does NOT enforce rigid business-slide templates; slide content area (x=0.48..12.85, y=1.24..6.96)
  stays 100% open to bespoke visual layouts or raw python-pptx shapes/charts/illustrations.
"""

import os
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml import parse_xml
from pptx.oxml.xmlchemy import OxmlElement

SKILL_DIR = Path(__file__).resolve().parent.parent
DEFAULT_TEMPLATE = str(SKILL_DIR / "resources" / "ccs_hexin_template.pptx")

# Widescreen 16:9 canvas & safe content area (inches)
SLIDE_W = 13.333
SLIDE_H = 7.5
CONTENT_X = 0.48
CONTENT_Y = 1.24
CONTENT_W = 12.37
CONTENT_H = 5.72  # y=1.24..6.96, clear of header lead line and footer rule (y=7.08)

FONT_MAIN = "微软雅黑"
FONT_LATIN = "微软雅黑"
FONT_EA = "微软雅黑"
_PAGE_TOKEN = "__CCS_PAGE_NUM__"

# Official China Comservice & HeXin Crisp Executive Palette
C_RED = RGBColor(0xC0, 0x00, 0x00)
C_RED_DARK = RGBColor(0x9E, 0x00, 0x00)
C_RED_TINT = RGBColor(0xFD, 0xF6, 0xF6)
C_RED_BORDER = RGBColor(0xE6, 0xB8, 0xB8)

C_NAVY = RGBColor(0x1F, 0x4E, 0x79)
C_BLUE = RGBColor(0x2E, 0x75, 0xB6)
C_COBALT = RGBColor(0x32, 0x56, 0xC8)
C_COBALT_DARK = RGBColor(0x25, 0x48, 0xA6)
C_BLUE_TINT = RGBColor(0xF4, 0xF8, 0xFC)
C_BLUE_BD = RGBColor(0xBD, 0xD4, 0xEB)

C_ORANGE = RGBColor(0xD9, 0x6B, 0x27)
C_ORANGE_TINT = RGBColor(0xFF, 0xF7, 0xEF)
C_ORANGE_BD = RGBColor(0xF2, 0xC8, 0xA0)

C_DARK = RGBColor(0x1F, 0x29, 0x37)
C_BODY = RGBColor(0x37, 0x41, 0x51)
C_MUTED = RGBColor(0x6B, 0x72, 0x80)
C_GRAY_BG = RGBColor(0xF6, 0xF8, 0xFA)
C_BORDER = RGBColor(0xDC, 0xE2, 0xEA)
C_BORDER_DK = RGBColor(0xC5, 0xCE, 0xDB)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# Cross-Platform Font, Symbol & XML Safeguards
# ---------------------------------------------------------------------------
def norm_bold_plus(text, bold):
    """Avoid LibreOffice PingFang/Heiti bold '+' rendering as '✦' by using full-width '＋'."""
    return text.replace("+", "＋") if bold and "+" in text else text


def apply_run_font(run, latin=FONT_LATIN, ea=FONT_EA):
    """Unify Latin, East Asian, and CS fonts to Microsoft YaHei (微软雅黑) across PowerPoint/WPS/LibreOffice."""
    run.font.name = latin
    rPr = run._r.get_or_add_rPr()
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    for tag in ("ea", "cs"):
        for old_el in rPr.findall(f"{ns}{tag}"):
            rPr.remove(old_el)
    ea_el = OxmlElement("a:ea")
    ea_el.set("typeface", ea)
    cs_el = OxmlElement("a:cs")
    cs_el.set("typeface", latin)
    latin_el = rPr.find(f"{ns}latin")
    if latin_el is not None:
        idx = list(rPr).index(latin_el) + 1
        rPr.insert(idx, ea_el)
        rPr.insert(idx + 1, cs_el)
    else:
        rPr.append(ea_el)
        rPr.append(cs_el)


def normalize_slide_fonts(prs, font_name=FONT_MAIN, preserve_fonts=None):
    """Normalize slide font references to 微软雅黑, keeping any explicit artistic fonts in preserve_fonts."""
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    keep = set(preserve_fonts or ())
    for s in prs.slides:
        for el in s._element.iter():
            if el.tag in (f"{ns}latin", f"{ns}ea", f"{ns}cs", f"{ns}sym"):
                cur = el.get("typeface")
                if cur not in keep:
                    el.set("typeface", font_name)


def strip_shadow(shape):
    """Remove PowerPoint default shape shadows for crisp modern executive look."""
    shape.shadow.inherit = False
    sp = shape._element
    style = sp.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
    if style is not None:
        eff = style.find("{http://schemas.openxmlformats.org/drawingml/2006/main}effectRef")
        if eff is not None:
            eff.set("idx", "0")
    spPr = sp.spPr
    for old in spPr.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}effectLst"):
        spPr.remove(old)
    spPr.append(OxmlElement("a:effectLst"))


def delete_slide(prs, idx):
    sldIdLst = prs.slides._sldIdLst
    sldId = sldIdLst[idx]
    prs.part.drop_rel(sldId.rId)
    sldIdLst.remove(sldId)


def move_slide_to_end(prs, idx):
    sldIdLst = prs.slides._sldIdLst
    el = sldIdLst[idx]
    sldIdLst.remove(el)
    sldIdLst.append(el)


def add_notes(slide, text):
    if text:
        slide.notes_slide.notes_text_frame.text = text


def strip_all_transitions(prs):
    """Remove all <p:transition> and transition-wrapping <mc:AlternateContent> to prevent auto-advance."""
    p_trans = "{http://schemas.openxmlformats.org/presentationml/2006/main}transition"
    mc_alt = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"

    def _clean(el):
        for child in list(el):
            if child.tag == p_trans:
                el.remove(child)
            elif child.tag == mc_alt and child.find(f".//{p_trans}") is not None:
                el.remove(child)

    for m in prs.slide_masters:
        _clean(m._element)
        for lo in m.slide_layouts:
            _clean(lo._element)
    for s in prs.slides:
        _clean(s._element)


# ---------------------------------------------------------------------------
# Brand Shell Helpers (Cover, TOC, Body Header/Footer, Official End Slide)
# ---------------------------------------------------------------------------
def init_presentation(template_path=None):
    """Load the official China Comservice master template, strip auto-advance transitions, and align Layout 3 rule."""
    prs = Presentation(template_path or DEFAULT_TEMPLATE)
    strip_all_transitions(prs)
    for sh in prs.slide_layouts[3].shapes:
        if "连接符" in sh.name or sh.shape_type == 9:
            sh.width = Inches(11.18)
            sh.line.color.rgb = C_RED
            sh.line.width = Pt(1.8)
    return prs


def setup_cover(prs, title, subtitle="", org="中通服和信科技有限公司", date_str="",
                notes="", title_size=38, subtitle_size=19):
    """Populate Template Slide 1 (official red-band cover)."""
    s1 = prs.slides[0]
    for sh in s1.shapes:
        if sh.name == "文本框 3":
            tf = sh.text_frame
            tf.clear()
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p1 = tf.paragraphs[0]
            p1.alignment = PP_ALIGN.CENTER
            if subtitle:
                p1.space_after = Pt(14)
            r1 = p1.add_run()
            r1.text = norm_bold_plus(title, True)
            apply_run_font(r1)
            r1.font.size = Pt(title_size)
            r1.font.bold = True
            r1.font.color.rgb = C_WHITE

            if subtitle:
                p2 = tf.add_paragraph()
                p2.alignment = PP_ALIGN.CENTER
                r2 = p2.add_run()
                r2.text = subtitle
                apply_run_font(r2)
                r2.font.size = Pt(subtitle_size)
                r2.font.color.rgb = RGBColor(0xFD, 0xE8, 0xE8)

        elif sh.name == "文本框 4":
            sh.left = Inches(2.40)
            sh.top = Inches(5.36)
            sh.width = Inches(8.53)
            sh.height = Inches(1.15)
            tf = sh.text_frame
            tf.clear()
            p1 = tf.paragraphs[0]
            p1.alignment = PP_ALIGN.CENTER
            if date_str:
                p1.space_after = Pt(8)
            r1 = p1.add_run()
            r1.text = norm_bold_plus(org, True)
            apply_run_font(r1)
            r1.font.size = Pt(20)
            r1.font.bold = True
            r1.font.color.rgb = C_DARK

            if date_str:
                p2 = tf.add_paragraph()
                p2.alignment = PP_ALIGN.CENTER
                r2 = p2.add_run()
                r2.text = date_str
                apply_run_font(r2)
                r2.font.size = Pt(14)
                r2.font.color.rgb = C_MUTED

    add_notes(s1, notes)
    return s1


def add_toc_slide(prs, chapters, active_idx=0, notes=""):
    """
    Add official Layout 2 ('目录页2') chapter divider highlighting active_idx.
    chapters: list of (part_no, part_title), e.g. [("第一部分", "现状分析"), ...].
    Automatically adapts row height and vertical centering for 2 to 5 chapters.
    """
    s = prs.slides.add_slide(prs.slide_layouts[2])
    n = max(len(chapters), 1)
    row_h = 0.86 if n <= 3 else (0.76 if n == 4 else 0.68)
    row_gap = 0.46 if n <= 3 else (0.34 if n == 4 else 0.24)
    total_h = n * row_h + (n - 1) * row_gap
    start_y = max(1.65, (SLIDE_H - total_h) / 2.0 + 0.15)

    for idx, (part_no, part_title) in enumerate(chapters):
        is_hi = (idx == active_idx)
        y = start_y + idx * (row_h + row_gap)
        bg_l = C_RED if is_hi else C_NAVY
        bg_r = C_RED if is_hi else C_WHITE
        fg_r = C_WHITE if is_hi else C_DARK
        bd_r = None if is_hi else C_BORDER_DK

        b1 = add_rect(s, 2.35, y, 2.00, row_h, fill_color=bg_l)
        tf1 = b1.text_frame
        tf1.vertical_anchor = MSO_ANCHOR.MIDDLE
        p1 = tf1.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = norm_bold_plus(part_no, True)
        apply_run_font(r1)
        r1.font.size = Pt(18 if n <= 4 else 16)
        r1.font.bold = True
        r1.font.color.rgb = C_WHITE

        b2 = add_rect(s, 4.62, y, 6.36, row_h, fill_color=bg_r, line_color=bd_r, line_pt=1.0)
        tf2 = b2.text_frame
        tf2.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf2.margin_left = Inches(0.42)
        p2 = tf2.paragraphs[0]
        p2.alignment = PP_ALIGN.LEFT
        r2 = p2.add_run()
        r2.text = norm_bold_plus(part_title, True)
        apply_run_font(r2)
        r2.font.size = Pt(20 if n <= 4 else 18)
        r2.font.bold = True
        r2.font.color.rgb = fg_r

    add_notes(s, notes)
    return s


def add_body_slide(prs, tab_label, title_text, lead_line=None, page_num=None,
                   total_slides=None, footer_text="中通服和信科技有限公司", notes="",
                   title_fs=20):
    """
    Add official Layout 3 ('正文') with left red tab, red title, optional dark lead line,
    and crisp corporate footer. Leave page_num/total_slides as None for auto-numbering in finalize_deck().
    """
    s = prs.slides.add_slide(prs.slide_layouts[3])
    tab_fs = 18 if len(tab_label) <= 4 else 15.5
    add_textbox(s, 0.00, 0.14, 1.70, 0.45, tab_label,
                font_size=tab_fs, bold=True, color=C_WHITE,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_textbox(s, 1.86, 0.15, 9.35, 0.46, title_text,
                font_size=title_fs, bold=True, color=C_RED, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.0)

    if lead_line:
        add_textbox(s, CONTENT_X, 0.79, CONTENT_W, 0.40, lead_line,
                    font_size=16, bold=True, color=C_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.0)

    add_rect(s, CONTENT_X, 7.08, CONTENT_W, 0.012, fill_color=C_BORDER)
    add_textbox(s, CONTENT_X, 7.13, 9.80, 0.25, footer_text, font_size=9.5, color=C_MUTED)

    page_label = (
        f"{page_num:02d} / {total_slides:02d}"
        if (page_num is not None and total_slides is not None)
        else _PAGE_TOKEN
    )
    add_textbox(s, 11.40, 7.13, 1.45, 0.25, page_label,
                font_size=10, bold=True, color=C_NAVY, align=PP_ALIGN.RIGHT)
    add_notes(s, notes)
    return s


def finalize_deck(prs, output_path, end_slogan="同心而和  以信智远",
                  end_org="中通服和信科技有限公司", end_notes="",
                  post_end_count=0, auto_page_numbers=True,
                  enforce_font=FONT_MAIN, preserve_fonts=None):
    """
    Finalize presentation using official Template Slide 6 (red skyline ending),
    remove unused template samples (idx 1..4), optionally place `post_end_count`
    discussion/appendix slides AFTER the ending slide, stamp auto page numbers, and save.
    """
    move_slide_to_end(prs, 5)
    for idx in (4, 3, 2, 1):
        delete_slide(prs, idx)

    s_end = prs.slides[-1]
    for sh in s_end.shapes:
        if sh.name == "文本框 1":
            sh.left = Inches(1.20)
            sh.top = Inches(2.30)
            sh.width = Inches(10.93)
            sh.height = Inches(1.10)
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = norm_bold_plus(end_slogan, True)
            apply_run_font(r)
            r.font.size = Pt(34)
            r.font.bold = True
            r.font.color.rgb = C_RED

    add_rect(s_end, 4.90, 3.65, 3.53, 0.03, fill_color=C_NAVY)
    add_textbox(s_end, 1.50, 3.92, 10.33, 0.50, end_org,
                font_size=18, bold=True, color=C_DARK, align=PP_ALIGN.CENTER)
    add_notes(s_end, end_notes)

    if post_end_count > 0:
        sldIdLst = prs.slides._sldIdLst
        end_el = sldIdLst[-1]
        sldIdLst.remove(end_el)
        insert_pos = max(1, len(sldIdLst) - post_end_count)
        sldIdLst.insert(insert_pos, end_el)

    if auto_page_numbers:
        total = len(prs.slides)
        for idx, slide in enumerate(prs.slides, 1):
            for sh in slide.shapes:
                if sh.has_text_frame and _PAGE_TOKEN in sh.text_frame.text:
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            if _PAGE_TOKEN in r.text:
                                r.text = r.text.replace(_PAGE_TOKEN, f"{idx:02d} / {total:02d}")

    strip_all_transitions(prs)
    if enforce_font:
        normalize_slide_fonts(prs, enforce_font, preserve_fonts=preserve_fonts)
    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    prs.save(output_path)
    return output_path


# ---------------------------------------------------------------------------
# Atomic Drawing Primitives (Layout-Agnostic)
# ---------------------------------------------------------------------------
def add_rect(slide, left, top, width, height, fill_color=None, line_color=None,
             line_pt=1.0, rounded=False, corner_radius=0.06):
    st = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(st, Inches(left), Inches(top), Inches(width), Inches(height))
    if rounded and sh.adjustments:
        sh.adjustments[0] = corner_radius
    if fill_color is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    if line_color is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    strip_shadow(sh)
    return sh


def add_left_accent(slide, card_x, card_y, card_h, fill_color, bar_w=0.06, inset_x=0.045, inset_y=0.10):
    """Inset rounded vertical accent bar inside a rounded card (avoids corner collision)."""
    iy = min(inset_y, card_h * 0.16)
    return add_rect(slide, card_x + inset_x, card_y + iy, bar_w, card_h - 2 * iy,
                    fill_color=fill_color, rounded=True, corner_radius=0.50)


def add_oval(slide, left, top, width, height, fill_color=None, line_color=None, line_pt=1.5):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left), Inches(top), Inches(width), Inches(height))
    if fill_color is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    if line_color is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    strip_shadow(sh)
    return sh


def add_card_shell(slide, left, top, width, height, fill_color=C_WHITE, line_color=C_BORDER,
                   line_pt=1.0, corner_radius=0.06, accent_color=C_RED, accent_h=0.045,
                   accent_inset_x=None, header_divider_y=None, divider_color=None,
                   divider_inset_x=0.18):
    """
    Draw a rounded card shell WITHOUT overlaying rectangular header fills that clip top corners.
    Uses a pure rounded outer frame + centered top accent bar + optional inset horizontal divider.
    """
    card = add_rect(slide, left, top, width, height, fill_color=fill_color,
                    line_color=line_color, line_pt=line_pt, rounded=True,
                    corner_radius=corner_radius)
    if accent_color is not None and accent_h > 0:
        ins = accent_inset_x if accent_inset_x is not None else min(0.40, width * 0.18)
        bar_w = max(0.24, width - 2 * ins)
        add_rect(slide, left + (width - bar_w) / 2.0, top, bar_w, accent_h,
                 fill_color=accent_color, rounded=True, corner_radius=0.50)
    if header_divider_y is not None:
        add_rect(slide, left + divider_inset_x, top + header_divider_y,
                 max(0.10, width - 2 * divider_inset_x), 0.012,
                 fill_color=divider_color or line_color)
    return card


# ---------------------------------------------------------------------------
# Unified Outer Container Library (13 Executive Variants, Zero Shadow Drift)
# ---------------------------------------------------------------------------
CONTAINER_VARIANTS = (
    "top_bar",         # A: 圆角底 + 顶部居中细色条
    "left_bar",        # B: 圆角底 + 左侧内缩竖条
    "header_band",     # 01: 方正实色报头 + 可选左侧反白单字章
    "spine",           # 02: 左侧竖排脊柱栏（架构分层/纵轴）
    "open_top_bar",    # 03: 顶块实色横条 + 开放无框 + 底细线
    "tint_anchor",     # 04: 极淡底无硬描边 + 顶/底锚线
    "solid_hero",      # 05: 深色实底主角锚点卡
    "dashed_zone",     # 06: 虚线域框 + 压线标题
    "split_cap",       # 07: 上圆下直拼合头卡（ROUND_2_SAME_RECTANGLE）
    "ribbon_header",   # 09: 斜切阶段丝带头（CHEVRON）
    "floating_tab",    # 10: 悬浮铭牌标签卡（实色胶囊压边）
    "backplate",       # 11: 叠层背板卡（原生错位实体投影）
    "corner_bracket",  # 12: 四角 L 折角科技框
)


def _default_tint_for(accent_color):
    """Return harmonious soft tint & border pair for an accent color."""
    rgb = _rgb_tuple(accent_color) if accent_color is not None else _rgb_tuple(C_RED)
    if rgb == _rgb_tuple(C_NAVY) or rgb == _rgb_tuple(C_BLUE):
        return C_BLUE_TINT, C_BLUE_BD
    if rgb == _rgb_tuple(C_ORANGE):
        return C_ORANGE_TINT, C_ORANGE_BD
    if rgb == _rgb_tuple(C_DARK) or rgb == _rgb_tuple(C_MUTED):
        return C_GRAY_BG, C_BORDER_DK
    return C_RED_TINT, C_RED_BORDER


def add_container(slide, left, top, width, height, variant="top_bar", title="",
                  accent_color=C_RED, secondary_color=None, fill_color=None,
                  line_color=None, line_pt=1.0, header_h=0.38, title_size=12.0,
                  title_color=None, seal=None, icon_path=None, corner_radius=0.05,
                  spine_w=0.40, tab_pad_x=0.22, bracket_len=0.28,
                  bracket_thick=0.038, backplate_offset=0.07,
                  pad_x=0.16, pad_y=0.12):
    """
    Draw one of 13 HeXin-native outer containers with zero cross-platform shadow drift.
    Note: Excludes red-square+underline header idiom (08) to avoid clashing with master header.

    Returns dict: {"shape": outer_shape, "body": (bx, by, bw, bh)} giving the safe inner box.
    """
    if variant not in CONTAINER_VARIANTS:
        raise ValueError(f"Unknown container variant {variant!r}; expected one of {CONTAINER_VARIANTS}")

    def_tint, def_bd = _default_tint_for(accent_color)
    sec = secondary_color if secondary_color is not None else (
        C_NAVY if _rgb_tuple(accent_color) != _rgb_tuple(C_NAVY) else C_RED
    )

    if variant == "top_bar":
        sh = add_card_shell(
            slide, left, top, width, height,
            fill_color=fill_color or def_tint,
            line_color=line_color or def_bd,
            line_pt=line_pt, corner_radius=corner_radius,
            accent_color=accent_color,
        )
        by = top + 0.14
        if title:
            add_textbox(slide, left + pad_x, by, width - 2 * pad_x, 0.30, title,
                        font_size=title_size, bold=True,
                        color=title_color or accent_color, valign=MSO_ANCHOR.MIDDLE)
            by += 0.34
        return {"shape": sh, "body": (left + pad_x, by, max(0.1, width - 2 * pad_x), max(0.1, top + height - pad_y - by))}

    if variant == "left_bar":
        sh = add_rect(slide, left, top, width, height,
                      fill_color=fill_color or C_GRAY_BG,
                      line_color=line_color or C_BORDER_DK,
                      line_pt=line_pt, rounded=True, corner_radius=corner_radius)
        add_left_accent(slide, left, top, height, accent_color, bar_w=0.065, inset_x=0.055, inset_y=0.14)
        bx = left + 0.22
        by = top + pad_y
        bw = max(0.1, width - 0.22 - pad_x)
        if title:
            add_textbox(slide, bx, by, bw, 0.30, title, font_size=title_size, bold=True,
                        color=title_color or accent_color, valign=MSO_ANCHOR.MIDDLE)
            by += 0.34
        return {"shape": sh, "body": (bx, by, bw, max(0.1, top + height - pad_y - by))}

    if variant == "header_band":
        sh = add_rect(slide, left, top, width, height,
                      fill_color=fill_color or C_WHITE,
                      line_color=line_color or C_BORDER_DK,
                      line_pt=line_pt, rounded=False)
        add_rect(slide, left, top, width, header_h, fill_color=accent_color, rounded=False)
        tx = left + pad_x
        if icon_path and os.path.exists(icon_path):
            icon_sz = max(0.20, header_h - 0.17)
            ix = left + 0.14
            iy = top + (header_h - icon_sz) / 2.0
            slide.shapes.add_picture(icon_path, Inches(ix), Inches(iy), width=Inches(icon_sz))
            tx = ix + icon_sz + 0.10
        elif seal:
            sq = max(0.22, header_h - 0.12)
            sx = left + 0.09
            sy = top + (header_h - sq) / 2.0
            add_rect(slide, sx, sy, sq, sq, fill_color=C_WHITE, rounded=False)
            add_textbox(slide, sx, sy - 0.01, sq, sq, seal[:1],
                        font_size=max(9.5, title_size - 0.5), bold=True,
                        color=accent_color, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
            tx = sx + sq + 0.10
        if title:
            add_textbox(slide, tx, top + 0.02, max(0.1, left + width - pad_x - tx), header_h - 0.04,
                        title, font_size=title_size, bold=True,
                        color=title_color or C_WHITE, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
        by = top + header_h + pad_y
        return {"shape": sh, "body": (left + pad_x, by, max(0.1, width - 2 * pad_x), max(0.1, top + height - pad_y - by))}

    if variant == "spine":
        sh = add_rect(slide, left, top, width, height,
                      fill_color=fill_color or C_WHITE,
                      line_color=line_color or C_BORDER_DK,
                      line_pt=line_pt, rounded=False)
        add_rect(slide, left, top, spine_w, height, fill_color=accent_color, rounded=False)
        if title:
            vtxt = "\n".join(list(title)) if ("\n" not in title and len(title) <= 6) else title
            add_textbox(slide, left + 0.02, top + 0.08, max(0.1, spine_w - 0.04), max(0.1, height - 0.16),
                        vtxt, font_size=min(title_size, 11.5), bold=True,
                        color=title_color or C_WHITE, align=PP_ALIGN.CENTER,
                        valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
        bx = left + spine_w + pad_x
        return {"shape": sh, "body": (bx, top + pad_y, max(0.1, width - spine_w - 2 * pad_x), max(0.1, height - 2 * pad_y))}

    if variant == "open_top_bar":
        sh = add_rect(slide, left, top, width, header_h, fill_color=accent_color, rounded=False)
        if title:
            add_textbox(slide, left + pad_x, top + 0.02, max(0.1, width - 2 * pad_x), header_h - 0.04,
                        title, font_size=title_size, bold=True,
                        color=title_color or C_WHITE, valign=MSO_ANCHOR.MIDDLE)
        add_rect(slide, left, top + height - 0.022, width, 0.022,
                 fill_color=line_color or C_BORDER_DK)
        by = top + header_h + pad_y
        return {"shape": sh, "body": (left + 0.04, by, max(0.1, width - 0.08), max(0.1, top + height - 0.06 - by))}

    if variant == "tint_anchor":
        sh = add_rect(slide, left, top, width, height,
                      fill_color=fill_color or RGBColor(0xF5, 0xF7, 0xFA),
                      line_color=None, rounded=False)
        add_rect(slide, left, top, width, 0.045, fill_color=accent_color)
        add_rect(slide, left, top + height - 0.028, width, 0.028, fill_color=line_color or def_bd)
        by = top + 0.14
        if title:
            add_textbox(slide, left + pad_x, by, max(0.1, width - 2 * pad_x), 0.30, title,
                        font_size=title_size, bold=True, color=title_color or C_DARK,
                        valign=MSO_ANCHOR.MIDDLE)
            by += 0.34
        return {"shape": sh, "body": (left + pad_x, by, max(0.1, width - 2 * pad_x), max(0.1, top + height - 0.10 - by))}

    if variant == "solid_hero":
        sh = add_rect(slide, left, top, width, height,
                      fill_color=fill_color or accent_color,
                      line_color=None, rounded=True, corner_radius=corner_radius)
        by = top + pad_y
        if title:
            add_textbox(slide, left + pad_x, by, max(0.1, width - 2 * pad_x), 0.30, title,
                        font_size=title_size, bold=True, color=title_color or C_WHITE,
                        valign=MSO_ANCHOR.MIDDLE)
            add_rect(slide, left + pad_x, by + 0.33, min(0.62, width * 0.25), 0.032,
                     fill_color=secondary_color or C_ORANGE_BD)
            by += 0.42
        return {"shape": sh, "body": (left + pad_x, by, max(0.1, width - 2 * pad_x), max(0.1, top + height - pad_y - by))}

    if variant == "dashed_zone":
        edge_y = top + 0.11
        sh = add_rect(slide, left, edge_y, width, max(0.2, height - 0.11),
                      fill_color=fill_color or C_WHITE,
                      line_color=line_color or def_bd,
                      line_pt=max(1.2, line_pt), rounded=True, corner_radius=corner_radius)
        sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        if title:
            tw = min(width - 0.36, measure_text_width(title, title_size, bold=True) + 0.24)
            add_rect(slide, left + 0.14, edge_y - 0.13, tw, 0.26, fill_color=fill_color or C_WHITE)
            add_textbox(slide, left + 0.18, edge_y - 0.13, max(0.1, tw - 0.08), 0.26, title,
                        font_size=title_size, bold=True, color=title_color or accent_color,
                        valign=MSO_ANCHOR.MIDDLE)
        by = edge_y + 0.22
        return {"shape": sh, "body": (left + pad_x, by, max(0.1, width - 2 * pad_x), max(0.1, top + height - pad_y - by))}

    if variant == "split_cap":
        body = slide.shapes.add_shape(MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
                                      Inches(left), Inches(top + header_h - 0.02),
                                      Inches(width), Inches(max(0.2, height - header_h + 0.02)))
        body.adjustments[0] = 0.0
        body.adjustments[1] = min(0.14, corner_radius * 1.6)
        body.fill.solid()
        body.fill.fore_color.rgb = fill_color or def_tint
        body.line.color.rgb = line_color or def_bd
        body.line.width = Pt(line_pt)
        strip_shadow(body)

        hdr = slide.shapes.add_shape(MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
                                     Inches(left), Inches(top), Inches(width), Inches(header_h))
        hdr.adjustments[0] = min(0.32, corner_radius * 4.2)
        hdr.adjustments[1] = 0.0
        hdr.fill.solid()
        hdr.fill.fore_color.rgb = accent_color
        hdr.line.color.rgb = accent_color
        hdr.line.width = Pt(line_pt)
        strip_shadow(hdr)

        if title:
            add_textbox(slide, left + pad_x, top + 0.02, max(0.1, width - 2 * pad_x), header_h - 0.04,
                        title, font_size=title_size, bold=True, color=title_color or C_WHITE,
                        valign=MSO_ANCHOR.MIDDLE)
        by = top + header_h + pad_y
        return {"shape": body, "body": (left + pad_x, by, max(0.1, width - 2 * pad_x), max(0.1, top + height - pad_y - by))}

    if variant == "ribbon_header":
        sh = add_rect(slide, left, top + header_h, width, max(0.2, height - header_h),
                      fill_color=fill_color or C_GRAY_BG,
                      line_color=line_color or C_BORDER, line_pt=max(0.8, line_pt), rounded=False)
        chev = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(left), Inches(top),
                                      Inches(width), Inches(header_h - 0.02))
        if chev.adjustments:
            chev.adjustments[0] = 0.075
        chev.fill.solid()
        chev.fill.fore_color.rgb = accent_color
        chev.line.fill.background()
        strip_shadow(chev)
        if title:
            add_textbox(slide, left + 0.24, top + 0.01, max(0.1, width - 0.42), header_h - 0.04,
                        title, font_size=title_size, bold=True, color=title_color or C_WHITE,
                        valign=MSO_ANCHOR.MIDDLE)
        by = top + header_h + pad_y
        return {"shape": sh, "body": (left + pad_x, by, max(0.1, width - 2 * pad_x), max(0.1, top + height - pad_y - by))}

    if variant == "floating_tab":
        edge_y = top + 0.14
        sh = add_rect(slide, left, edge_y, width, max(0.2, height - 0.14),
                      fill_color=fill_color or def_tint,
                      line_color=line_color or def_bd,
                      line_pt=line_pt, rounded=True, corner_radius=corner_radius)
        if title:
            pw = min(width - 0.28, measure_text_width(title, max(10.0, title_size - 0.5), bold=True) + 2 * tab_pad_x)
            add_badge(slide, left + 0.14, top - 0.01, pw, 0.30, title,
                      bg_color=accent_color, text_color=title_color or C_WHITE,
                      font_size=max(10.0, title_size - 0.5), bold=True)
        by = edge_y + 0.26
        return {"shape": sh, "body": (left + pad_x, by, max(0.1, width - 2 * pad_x), max(0.1, top + height - pad_y - by))}

    if variant == "backplate":
        off = backplate_offset
        add_rect(slide, left + off, top + off, width - off, height - off,
                 fill_color=line_color or def_bd, line_color=None,
                 rounded=True, corner_radius=corner_radius)
        sh = add_rect(slide, left, top, width - off, height - off,
                      fill_color=fill_color or C_WHITE,
                      line_color=accent_color, line_pt=line_pt,
                      rounded=True, corner_radius=corner_radius)
        by = top + pad_y
        bw = max(0.1, width - off - 2 * pad_x)
        if title:
            add_textbox(slide, left + pad_x, by, bw, 0.28, title,
                        font_size=title_size, bold=True,
                        color=title_color or accent_color, valign=MSO_ANCHOR.MIDDLE)
            add_rect(slide, left + pad_x, by + 0.31, bw, 0.014, fill_color=C_BORDER)
            by += 0.38
        return {"shape": sh, "body": (left + pad_x, by, bw, max(0.1, top + height - off - pad_y - by))}

    # variant == "corner_bracket"
    sh = add_rect(slide, left, top, width, height,
                  fill_color=fill_color or RGBColor(0xFB, 0xFC, 0xFE),
                  line_color=line_color or RGBColor(0xEC, 0xF0, 0xF5),
                  line_pt=0.6, rounded=False)
    bl = min(bracket_len, width * 0.22, height * 0.28)
    bt = bracket_thick
    # Top-left & bottom-right = accent_color; top-right & bottom-left = secondary_color
    add_rect(slide, left, top, bl, bt, fill_color=accent_color)
    add_rect(slide, left, top, bt, bl, fill_color=accent_color)
    add_rect(slide, left + width - bl, top, bl, bt, fill_color=sec)
    add_rect(slide, left + width - bt, top, bt, bl, fill_color=sec)
    add_rect(slide, left, top + height - bt, bl, bt, fill_color=sec)
    add_rect(slide, left, top + height - bl, bt, bl, fill_color=sec)
    add_rect(slide, left + width - bl, top + height - bt, bl, bt, fill_color=accent_color)
    add_rect(slide, left + width - bt, top + height - bl, bt, bl, fill_color=accent_color)
    by = top + pad_y
    if title:
        add_textbox(slide, left + pad_x + 0.02, by, max(0.1, width - 2 * pad_x - 0.04), 0.30,
                    title, font_size=title_size, bold=True,
                    color=title_color or C_DARK, valign=MSO_ANCHOR.MIDDLE)
        by += 0.34
    return {"shape": sh, "body": (left + pad_x + 0.02, by, max(0.1, width - 2 * pad_x - 0.04), max(0.1, top + height - pad_y - by))}


def _set_linear_gradient(shape, color_top, color_bot, angle=270.0):
    """Apply crisp 2-stop vertical linear gradient (angle=270° renders top->bottom in OOXML/LibreOffice)."""
    shape.fill.gradient()
    shape.fill.gradient_angle = angle
    stops = shape.fill.gradient_stops
    stops[0].color.rgb = color_top
    stops[0].position = 0.0
    stops[1].color.rgb = color_bot
    stops[1].position = 1.0


def add_staggered_columns(slide, left, top, width, height, columns,
                          theme="crimson_cobalt", gap=0.30, stagger_dy=0.38,
                          corner_radius=0.045, icon_map=None,
                          eyebrow_size=12.5, title_size=20.0, body_size=11.5,
                          icon_size=0.36, dark_first=False, line_spacing=1.26):
    """
    Draw staggered-height alternating light/dark pillar columns with two-line eyebrow+title,
    icon rows, dashed horizontal dividers, and subtle layered backplate (zero shadow drift).

    columns: list of dicts [{"eyebrow": "...", "title": "...", "items": [(icon_key, text), ...]}, ...]
             (or plain text string items if no icon_map is provided).
    theme:   "crimson_cobalt" (default, royal cobalt + master #C00000 theme red),
             "cobalt", "crimson", or "navy".
    """
    # Theme tuples: (top_rgb, bot_rgb, title_accent_rgb, divider_rgb, eyebrow_rgb)
    # Note: red keeps bright #C80808 -> #B00000 centered tightly on official header red #C00000.
    crimson_spec = (RGBColor(0xC8, 0x08, 0x08), RGBColor(0xB0, 0x00, 0x00),
                    RGBColor(0xFF, 0xE2, 0x99), RGBColor(0xDF, 0x73, 0x73), RGBColor(0xFD, 0xE8, 0xE8))
    cobalt_spec = (C_COBALT, C_COBALT_DARK,
                   RGBColor(0xFF, 0xD1, 0x66), RGBColor(0x6C, 0x89, 0xDD), RGBColor(0xE0, 0xE7, 0xFF))
    navy_spec = (C_NAVY, RGBColor(0x16, 0x3A, 0x5B),
                 RGBColor(0xF6, 0xC1, 0x77), RGBColor(0x52, 0x7A, 0xA1), RGBColor(0xD8, 0xE4, 0xF0))

    theme_map = {
        "crimson_cobalt": ([cobalt_spec, crimson_spec], RGBColor(0x2B, 0x4F, 0xC0), RGBColor(0xDF, 0xE3, 0xEE)),
        "cobalt": ([cobalt_spec], RGBColor(0x2B, 0x4F, 0xC0), RGBColor(0xDC, 0xE4, 0xF5)),
        "crimson": ([crimson_spec], C_RED, RGBColor(0xEB, 0xDC, 0xDC)),
        "navy": ([navy_spec], C_NAVY, RGBColor(0xDC, 0xE2, 0xEA)),
    }
    if theme not in theme_map:
        raise ValueError(f"Unknown theme {theme!r}; expected one of {tuple(theme_map)}")

    dark_palettes, light_title_c, plate_tint = theme_map[theme]
    n = len(columns)
    cw = (width - gap * (n - 1)) / float(n)
    dark_idx = 0
    for i, col in enumerate(columns):
        is_dark = (i % 2 == 0) if dark_first else (i % 2 == 1)
        cy = top + (0.0 if is_dark else stagger_dy)
        ch = height - (0.0 if is_dark else stagger_dy)
        cx = left + i * (cw + gap)

        # Crisp layered offset backplate (cross-platform consistent depth)
        add_rect(slide, cx + 0.055, cy + 0.065, cw, ch,
                 fill_color=plate_tint, line_color=None, rounded=True, corner_radius=corner_radius)
        if is_dark:
            c_top, c_bot, title_acc, div_c, eye_c = dark_palettes[dark_idx % len(dark_palettes)]
            dark_idx += 1
            card = add_rect(slide, cx, cy, cw, ch, fill_color=c_top, line_color=None,
                            rounded=True, corner_radius=corner_radius)
            _set_linear_gradient(card, c_top, c_bot, angle=270.0)
            eyebrow_c, title_c, txt_c = eye_c, title_acc, C_WHITE
        else:
            add_rect(slide, cx, cy, cw, ch, fill_color=C_WHITE,
                     line_color=RGBColor(0xE0, 0xE7, 0xF5), line_pt=0.9,
                     rounded=True, corner_radius=corner_radius)
            eyebrow_c = RGBColor(0x4B, 0x55, 0x63)
            title_c, txt_c = light_title_c, C_BODY
            div_c = RGBColor(0xD3, 0xDC, 0xEC)

        add_textbox(slide, cx + 0.24, cy + 0.28, cw - 0.48, 0.26, col.get("eyebrow", ""),
                    font_size=eyebrow_size, color=eyebrow_c, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, cx + 0.24, cy + 0.56, cw - 0.48, 0.42, col.get("title", ""),
                    font_size=title_size, bold=True, color=title_c, valign=MSO_ANCHOR.MIDDLE)

        items = col.get("items", [])
        if not items:
            continue
        body_top = cy + 1.22
        body_h = ch - 1.46
        row_h = body_h / float(len(items))
        for j, item in enumerate(items):
            ry = body_top + j * row_h
            if isinstance(item, (tuple, list)) and len(item) == 2:
                ic_key, desc = item
            else:
                ic_key, desc = None, str(item)
            has_ic = bool(icon_map and ic_key and ic_key in icon_map)
            if has_ic:
                slide.shapes.add_picture(
                    icon_map[ic_key],
                    Inches(cx + 0.24),
                    Inches(ry + (row_h - icon_size) / 2.0),
                    width=Inches(icon_size),
                )
                tx = cx + 0.24 + icon_size + 0.12
            else:
                tx = cx + 0.24
            add_textbox(slide, tx, ry + 0.04, cx + cw - 0.22 - tx, row_h - 0.08, desc,
                        font_size=body_size, color=txt_c, valign=MSO_ANCHOR.MIDDLE,
                        line_spacing=line_spacing)
            if j < len(items) - 1:
                ln = slide.shapes.add_connector(
                    1, Inches(cx + 0.24), Inches(ry + row_h), Inches(cx + cw - 0.24), Inches(ry + row_h)
                )
                ln.line.color.rgb = div_c
                ln.line.width = Pt(0.9)
                ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
                strip_shadow(ln)


def add_arrow(slide, direction, left, top, width, height, fill_color=C_RED):
    shape_map = {
        "right": MSO_SHAPE.RIGHT_ARROW,
        "left": MSO_SHAPE.LEFT_ARROW,
        "up": MSO_SHAPE.UP_ARROW,
        "down": MSO_SHAPE.DOWN_ARROW,
    }
    sh = slide.shapes.add_shape(shape_map[direction], Inches(left), Inches(top), Inches(width), Inches(height))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_color
    sh.line.fill.background()
    strip_shadow(sh)
    return sh


def add_chevron(slide, left, top, width, height, fill_color, text="", font_size=13,
                bold=True, text_color=C_WHITE, text_shift_x=0.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(left), Inches(top), Inches(width), Inches(height))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_color
    sh.line.fill.background()
    strip_shadow(sh)
    if text:
        add_textbox(slide, left + text_shift_x, top, width - text_shift_x, height, text,
                    font_size=font_size, bold=bold, color=text_color,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.12)
    return sh


def add_textbox(slide, left, top, width, height, text="", font_size=12, bold=False,
                color=C_BODY, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
                line_spacing=None, margin=0.0):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(margin)
    is_single_middle = (valign == MSO_ANCHOR.MIDDLE and "\n" not in text and height <= 0.50)
    eff_ls = line_spacing if line_spacing is not None else (1.0 if is_single_middle else 1.22)
    for idx, line in enumerate(norm_bold_plus(text, bold).split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        if eff_ls != 1.0:
            p.line_spacing = eff_ls
        r = p.add_run()
        r.text = line
        apply_run_font(r)
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.color.rgb = color
    return tb


def add_rich_runs(slide, left, top, width, height, segments, align=PP_ALIGN.LEFT,
                  valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18, margin=0.0,
                  default_size=12.0, default_color=C_BODY, default_bold=False):
    """
    Create a textbox with mixed styled runs inside one paragraph (or multi-line via '\\n').
    segments: list of tuples (text, color, font_size, bold) or dicts with keys
    text/color/size/bold. Omit optional values to fall back to defaults.
    Example:
        add_rich_runs(s, 1, 2, 3, 0.35, [("25%–30% → ", C_MUTED, 11, False), ("50%＋", C_RED, 13, True)])
    """
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(margin)
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    if line_spacing != 1.0:
        p.line_spacing = line_spacing
    for seg in segments:
        if isinstance(seg, dict):
            txt = seg.get("text", "")
            clr = seg.get("color", default_color)
            sz = seg.get("size", default_size)
            bld = seg.get("bold", default_bold)
        else:
            txt = seg[0]
            clr = seg[1] if len(seg) > 1 and seg[1] is not None else default_color
            sz = seg[2] if len(seg) > 2 and seg[2] is not None else default_size
            bld = seg[3] if len(seg) > 3 and seg[3] is not None else default_bold
        parts = norm_bold_plus(str(txt), bld).split("\n")
        for pidx, part in enumerate(parts):
            if pidx > 0:
                p = tf.add_paragraph()
                p.alignment = align
                p.space_before = Pt(0)
                p.space_after = Pt(0)
                if line_spacing != 1.0:
                    p.line_spacing = line_spacing
            if not part:
                continue
            r = p.add_run()
            r.text = part
            apply_run_font(r)
            r.font.size = Pt(sz)
            r.font.bold = bld
            r.font.color.rgb = clr
    return tb


def add_badge(slide, left, top, width, height, text, bg_color=C_RED,
              text_color=C_WHITE, font_size=10, bold=True, border_color=None,
              rounded=True, corner_radius=0.22, link_to_slide=None):
    sh = add_rect(slide, left, top, width, height, fill_color=bg_color,
                  line_color=border_color, line_pt=0.9 if border_color else 0,
                  rounded=rounded, corner_radius=corner_radius)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = Inches(0.0)
    lines = norm_bold_plus(text, bold).split("\n")
    for lidx, line in enumerate(lines):
        p = tf.paragraphs[0] if lidx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        if len(lines) > 1:
            p.line_spacing = 1.12
        r = p.add_run()
        r.text = line
        apply_run_font(r)
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.color.rgb = text_color
    if link_to_slide is not None:
        sh.click_action.target_slide = link_to_slide
    return sh


def add_bullets(slide, left, top, width, height, items, font_size=11.5,
                color=C_BODY, bullet_char="■ ", bullet_color=C_RED,
                space_after=8, line_spacing=1.28, bold_prefix_sep=None):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing

        rb = p.add_run()
        rb.text = bullet_char
        apply_run_font(rb)
        rb.font.size = Pt(max(font_size - 1.5, 8))
        rb.font.bold = True
        rb.font.color.rgb = bullet_color

        if bold_prefix_sep and bold_prefix_sep in item:
            pre, rest = item.split(bold_prefix_sep, 1)
            r1 = p.add_run()
            r1.text = norm_bold_plus(pre + bold_prefix_sep, True)
            apply_run_font(r1)
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = C_DARK

            r2 = p.add_run()
            r2.text = rest
            apply_run_font(r2)
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = color
        else:
            r = p.add_run()
            r.text = item
            apply_run_font(r)
            r.font.size = Pt(font_size)
            r.font.color.rgb = color
    return tb


def add_takeaway_bar(slide, text, top=6.42, height=0.50, label="核心观点"):
    """Optional executive bottom takeaway strip (use sparingly; omit on dense slides)."""
    add_rect(slide, CONTENT_X, top, CONTENT_W, height, fill_color=C_GRAY_BG, line_color=C_BORDER_DK,
             line_pt=0.9, rounded=True, corner_radius=0.06)
    add_left_accent(slide, CONTENT_X, top, height, C_RED, bar_w=0.065, inset_x=0.055, inset_y=0.08)
    if label:
        add_badge(slide, 0.68, top + 0.10, 1.02, 0.30, label, bg_color=C_RED, text_color=C_WHITE,
                  font_size=12.0, bold=True, rounded=True)
        add_textbox(slide, 1.82, top + 0.04, 10.90, height - 0.08, text,
                    font_size=12.5, bold=True, color=C_DARK, valign=MSO_ANCHOR.MIDDLE)
    else:
        add_textbox(slide, 0.72, top + 0.04, 11.98, height - 0.08, text,
                    font_size=12.5, bold=True, color=C_DARK, valign=MSO_ANCHOR.MIDDLE)


def _place_media_rect(slide, left, top, w, h, border_color=C_BORDER_DK):
    if border_color is not None:
        add_rect(slide, left - 0.02, top - 0.02, w + 0.04, h + 0.04,
                 fill_color=C_WHITE, line_color=border_color, line_pt=0.8)


def _fit_media_rect(slide, ref_img_path, box_left, box_top, box_w, box_h, border_color=C_BORDER_DK):
    with Image.open(ref_img_path) as im:
        iw, ih = im.size
    scale = min(box_w / iw, box_h / ih)
    w = iw * scale
    h = ih * scale
    left = box_left + (box_w - w) / 2.0
    top = box_top + (box_h - h) / 2.0
    _place_media_rect(slide, left, top, w, h, border_color)
    return left, top, w, h


def add_image_fit(slide, img_path, box_left, box_top, box_w, box_h, border_color=C_BORDER_DK):
    """Center-fit image inside target box preserving exact aspect ratio."""
    left, top, w, h = _fit_media_rect(slide, img_path, box_left, box_top, box_w, box_h, border_color)
    return slide.shapes.add_picture(img_path, Inches(left), Inches(top), width=Inches(w), height=Inches(h))


def add_movie_fit(slide, video_path, poster_path, box_left, box_top, box_w, box_h,
                  border_color=C_BORDER_DK, mime_type="video/mp4"):
    """Embed an MP4 video with poster frame centered inside box preserving aspect ratio."""
    left, top, w, h = _fit_media_rect(slide, poster_path, box_left, box_top, box_w, box_h, border_color)
    return slide.shapes.add_movie(
        video_path,
        Inches(left),
        Inches(top),
        Inches(w),
        Inches(h),
        poster_frame_image=poster_path,
        mime_type=mime_type,
    )


def add_media_card(slide, x, y, w, h, img_or_video_path, caption, card_border_color=C_BORDER_DK,
                   poster_path=None, card_bg_color=C_GRAY_BG, media_border_color=C_BORDER_DK,
                   pad_x=0.08, pad_y=0.08, gap_mid=0.09, cap_h=0.24, cap_font_size=11.0,
                   cap_color=C_MUTED, corner_radius=0.06):
    """Draw a rounded card and jointly vertically center its image/video frame and bottom caption."""
    add_rect(slide, x, y, w, h, fill_color=card_bg_color, line_color=card_border_color,
             line_pt=0.9, rounded=True, corner_radius=corner_radius)
    is_video = poster_path is not None
    ref_path = poster_path if is_video else img_or_video_path

    max_w = w - 2 * pad_x
    max_h = h - 2 * pad_y - gap_mid - cap_h
    with Image.open(ref_path) as im:
        iw, ih = im.size
    scale = min(max_w / iw, max_h / ih)
    mw = iw * scale
    mh = ih * scale

    group_h = mh + gap_mid + cap_h
    mleft = x + (w - mw) / 2.0
    mtop = y + (h - group_h) / 2.0
    cap_top = mtop + mh + gap_mid

    _place_media_rect(slide, mleft, mtop, mw, mh, media_border_color)
    if is_video:
        media_shape = slide.shapes.add_movie(
            img_or_video_path, Inches(mleft), Inches(mtop), Inches(mw), Inches(mh),
            poster_frame_image=ref_path, mime_type="video/mp4",
        )
    else:
        media_shape = slide.shapes.add_picture(
            img_or_video_path, Inches(mleft), Inches(mtop), width=Inches(mw), height=Inches(mh),
        )
    add_textbox(slide, x + 0.06, cap_top, w - 0.12, cap_h, caption,
                font_size=cap_font_size, bold=True, color=cap_color,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    return media_shape


def enable_interactive_video_playback(prs):
    """Ensure every embedded <p:video> auto-plays inline on entry, mutes audio, loops, and supports click-to-pause."""
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    for s in prs.slides:
        sld_el = s._element
        timing = sld_el.find(f"{{{p_ns}}}timing")
        if timing is None:
            continue
        spids = []
        for vid in timing.findall(f".//{{{p_ns}}}video"):
            tgt = vid.find(f".//{{{p_ns}}}spTgt")
            if tgt is not None and tgt.get("spid"):
                spids.append(tgt.get("spid"))
        if not spids:
            continue

        nid = 5
        auto_effects = []
        for spid in spids:
            e0, e1 = nid, nid + 1
            nid += 2
            auto_effects.append(
                f'<p:par>'
                f'<p:cTn id="{e0}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="withEffect">'
                f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f'<p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>'
                f'<p:cTn id="{e1}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                f'</p:cBhvr></p:cmd></p:childTnLst>'
                f'</p:cTn></p:par>'
            )

        main_seq = (
            f'<p:seq concurrent="1" nextAc="seek">'
            f'<p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
            f'<p:childTnLst><p:par><p:cTn id="3" fill="hold">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst><p:par><p:cTn id="4" fill="hold">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst>{"".join(auto_effects)}</p:childTnLst>'
            f'</p:cTn></p:par></p:childTnLst>'
            f'</p:cTn></p:par></p:childTnLst>'
            f'</p:cTn>'
            f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
            f'</p:seq>'
        )

        vid_nodes = []
        for spid in spids:
            vid_nodes.append(
                f'<p:video><p:cMediaNode vol="0" mute="1">'
                f'<p:cTn id="{nid}" repeatCount="indefinite" fill="hold" display="0">'
                f'<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
                f'</p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                f'</p:cMediaNode></p:video>'
            )
            nid += 1

        seq_nodes = []
        for spid in spids:
            s0, s1, s2, s3, s4 = nid, nid + 1, nid + 2, nid + 3, nid + 4
            nid += 5
            seq_nodes.append(
                f'<p:seq concurrent="1" nextAc="seek">'
                f'<p:cTn id="{s0}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">'
                f'<p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cond></p:stCondLst>'
                f'<p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>'
                f'<p:childTnLst><p:par><p:cTn id="{s1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f'<p:childTnLst><p:par><p:cTn id="{s2}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f'<p:childTnLst><p:par><p:cTn id="{s3}" presetID="2" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect">'
                f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f'<p:childTnLst><p:cmd type="call" cmd="togglePause"><p:cBhvr additive="base">'
                f'<p:cTn id="{s4}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                f'</p:cBhvr></p:cmd></p:childTnLst>'
                f'</p:cTn></p:par></p:childTnLst>'
                f'</p:cTn></p:par></p:childTnLst>'
                f'</p:cTn></p:par></p:childTnLst>'
                f'</p:cTn>'
                f'<p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cond></p:nextCondLst>'
                f'</p:seq>'
            )

        new_timing = parse_xml(
            f'<p:timing xmlns:p="{p_ns}">'
            f'<p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
            f'<p:childTnLst>{main_seq}{"".join(vid_nodes)}{"".join(seq_nodes)}</p:childTnLst>'
            f'</p:cTn></p:par></p:tnLst></p:timing>'
        )
        sld_el.replace(timing, new_timing)


def check_rgba_visual_center(img_path, alpha_threshold=20, max_offset=0.06):
    """
    Measure the visual bounding-box center (cx, cy in [0, 1]) of an RGBA PNG's visible content.
    Returns (cx, cy, is_centered). Helps catch feathered dark-tech assets pulled off-center by faint glow.
    """
    with Image.open(img_path) as im:
        rgba = im.convert("RGBA")
        w, h = rgba.size
        alpha = rgba.getchannel("A")
        mask = alpha.point(lambda p: 255 if p > alpha_threshold else 0)
        bbox = mask.getbbox()
    if not bbox:
        return 0.5, 0.5, True
    x0, y0, x1, y1 = bbox
    cx = (x0 + x1) / (2.0 * w)
    cy = (y0 + y1) / (2.0 * h)
    ok = abs(cx - 0.5) <= max_offset and abs(cy - 0.5) <= max_offset
    return round(cx, 3), round(cy, 3), ok


def dark_bg_to_rgba_feathered(src_path, dst_path, pad=18, edge_fade_px=24, alpha_crop=52):
    """
    Convert a dark/black-background 3D tech illustration into a borderless transparent RGBA PNG,
    tight-crop to its visible subject so add_image_fit() stays visually centered, and feather outer edges.
    Requires numpy. Returns ((w, h), (cx, cy)).
    """
    import numpy as np

    im = Image.open(src_path).convert("RGB")
    arr = np.asarray(im, dtype=np.float32) / 255.0
    corners = np.concatenate([
        arr[:20, :20].reshape(-1, 3),
        arr[:20, -20:].reshape(-1, 3),
        arr[-20:, :20].reshape(-1, 3),
        arr[-20:, -20:].reshape(-1, 3),
    ])
    bg = np.percentile(corners, 95, axis=0)
    diff = np.clip(arr - bg[None, None, :], 0.0, 1.0)
    mx = diff.max(axis=2)
    alpha = np.clip((mx - 0.015) / 0.25, 0.0, 1.0) ** 0.78
    denom = np.maximum(alpha[:, :, None], 0.14)
    rgb = np.clip(diff / denom, 0.0, 1.0)
    hi = np.clip((alpha - 0.32) / 0.50, 0.0, 1.0)[:, :, None]
    rgb = rgb * (1.0 - hi) + arr * hi

    rgba = np.zeros((arr.shape[0], arr.shape[1], 4), dtype=np.uint8)
    rgba[:, :, :3] = (rgb * 255.0).round().astype(np.uint8)
    rgba[:, :, 3] = (alpha * 255.0).round().astype(np.uint8)

    ys, xs = np.where(rgba[:, :, 3] > alpha_crop)
    if len(ys) > 0:
        y0 = max(0, int(ys.min()) - pad)
        y1 = min(rgba.shape[0], int(ys.max()) + pad + 1)
        x0 = max(0, int(xs.min()) - pad)
        x1 = min(rgba.shape[1], int(xs.max()) + pad + 1)
        sub = rgba[y0:y1, x0:x1].astype(np.float32)
    else:
        sub = rgba.astype(np.float32)

    if edge_fade_px > 0:
        sh_h, sh_w = sub.shape[:2]
        fy = np.minimum(np.arange(sh_h), np.arange(sh_h)[::-1]) / float(edge_fade_px)
        fx = np.minimum(np.arange(sh_w), np.arange(sh_w)[::-1]) / float(edge_fade_px)
        edge_mask = np.clip(np.minimum(fy[:, None], fx[None, :]), 0.0, 1.0)
        sub[:, :, 3] = np.clip(sub[:, :, 3] * edge_mask, 0, 255)

    out_im = Image.fromarray(sub.round().astype(np.uint8))
    os.makedirs(os.path.dirname(os.path.abspath(dst_path)), exist_ok=True)
    out_im.save(dst_path, "PNG")
    cx, cy, _ = check_rgba_visual_center(dst_path)
    return out_im.size, (cx, cy)


def set_cell_border(cell, border_color="D0D7E2", border_width="6350"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", border_width)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solidFill = OxmlElement("a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", border_color)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)


def style_cell(cell, text, font_size=11.0, bold=False, color=C_BODY,
               bg_color=None, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE,
               pad_lr=0.10, pad_tb=0.04):
    if bg_color is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg_color
    cell.vertical_anchor = valign
    cell.margin_left = cell.margin_right = Inches(pad_lr)
    cell.margin_top = cell.margin_bottom = Inches(pad_tb)
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    if "\n" in text or len(text) > 16:
        p.line_spacing = 1.16
    r = p.add_run()
    r.text = norm_bold_plus(text, bold)
    apply_run_font(r)
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.color.rgb = color
    set_cell_border(cell)


# ---------------------------------------------------------------------------
# Supersampled Micro-Visuals & Precision Text-Measurement Helpers
# ---------------------------------------------------------------------------
def _find_yahei_font_path(bold=True):
    """Locate Microsoft YaHei TTC/TTF across standard macOS user/system font dirs."""
    candidates = (
        ["Microsoft_YaHei_Bold.ttc", "Microsoft YaHei Bold.ttf", "msyhbd.ttc", "msyhbd.ttf"]
        if bold
        else ["Microsoft_YaHei.ttc", "Microsoft YaHei.ttf", "msyh.ttc", "msyh.ttf"]
    )
    roots = [
        Path.home() / "Library" / "Fonts",
        Path("/Library/Fonts"),
        Path("/System/Library/Fonts"),
    ]
    for root in roots:
        for name in candidates:
            p = root / name
            if p.exists():
                return str(p)
    return None


def _rgb_tuple(color):
    """Convert RGBColor or (r, g, b) tuple to a plain (r, g, b) tuple."""
    return (int(color[0]), int(color[1]), int(color[2]))


def measure_text_width(text, font_size=12.0, bold=False):
    """
    Estimate rendered text width (inches) using Microsoft YaHei metrics when available.
    Helps prevent unintended LibreOffice wraps / mid-word breaks and center [dot + text] pills.
    """
    from PIL import ImageFont

    font_path = _find_yahei_font_path(bold=bold)
    if font_path:
        scale = 10
        font = ImageFont.truetype(font_path, max(12, int(round(font_size * scale))))
        bb = font.getbbox(str(text))
        return (bb[2] - bb[0]) / (72.0 * scale)
    # Conservative fallback: CJK ~ 1.0 em, ASCII ~ 0.56 em
    em = font_size / 72.0
    return sum(em if ord(ch) > 127 else em * 0.56 for ch in str(text))


def generate_corner_ribbon(out_path, text, bg_rgb, fg_rgb, card_w_in, card_h_in,
                           corner_radius_ratio=0.12, ribbon_in=0.48, dpi=360):
    """
    Generate a high-DPI transparent RGBA 45-degree top-right diagonal corner ribbon PNG,
    clipped cleanly to the parent rounded rectangle corner (never displaces centered icon/title).
    Returns out_path.
    """
    from PIL import ImageChops, ImageDraw, ImageFont

    bg = _rgb_tuple(bg_rgb)
    fg = _rgb_tuple(fg_rgb)
    rw_px = int(round(ribbon_in * dpi))
    rh_px = rw_px
    min_side_px = int(round(min(card_w_in, card_h_in) * dpi))
    rad_px = max(4, int(round(min_side_px * corner_radius_ratio)))

    band_im = Image.new("RGBA", (rw_px, rh_px), (0, 0, 0, 0))
    d = ImageDraw.Draw(band_im)
    outer_leg = int(round(rw_px * 0.96))
    inner_leg = int(round(rw_px * 0.34))
    d.polygon(
        [
            (rw_px - outer_leg, 0),
            (rw_px - inner_leg, 0),
            (rw_px, inner_leg),
            (rw_px, outer_leg),
        ],
        fill=(bg[0], bg[1], bg[2], 255),
    )

    font_path = _find_yahei_font_path(bold=True)
    fs_px = int(round((33 if len(text) <= 3 else 27) * (dpi / 360.0)))
    font = ImageFont.truetype(font_path, fs_px) if font_path else ImageFont.load_default()

    txt_canvas = Image.new("RGBA", (rw_px * 2, rh_px * 2), (0, 0, 0, 0))
    td = ImageDraw.Draw(txt_canvas)
    bbox = td.textbbox((0, 0), text, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    cx_t, cy_t = rw_px, rh_px
    td.text(
        (cx_t - tw / 2.0 - bbox[0], cy_t - th / 2.0 - bbox[1]),
        text, font=font, fill=(fg[0], fg[1], fg[2], 255),
    )
    rot = txt_canvas.rotate(-45, resample=Image.BICUBIC, expand=False)

    mid_leg = (outer_leg + inner_leg) / 2.0
    paste_x = int(round((rw_px - mid_leg / 2.0) - cx_t))
    paste_y = int(round((mid_leg / 2.0) - cy_t))
    band_im.alpha_composite(rot, (paste_x, paste_y))

    mask = Image.new("L", (rw_px, rh_px), 0)
    md = ImageDraw.Draw(mask)
    md.rounded_rectangle([-rw_px, 0, rw_px - 1, rh_px * 2], radius=rad_px, fill=255)
    r_ch, g_ch, b_ch, a_ch = band_im.split()
    clipped = Image.merge("RGBA", (r_ch, g_ch, b_ch, ImageChops.multiply(a_ch, mask)))

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    clipped.save(out_path, "PNG")
    return out_path


def generate_micro_badge(out_path, text, bg_rgb, fg_rgb, w_in=0.35, h_in=0.145,
                         dpi=720, rim_px=8, rim_rgb=(255, 255, 255)):
    """
    Generate a 4x-supersampled transparent RGBA micro pill badge with a crisp outer halo rim,
    ideal for floating straddling labels on tag-pill borders (e.g., '智能体', 'AI＋').
    Avoids < 9pt native PPTX text warnings while staying razor-sharp at print/PDF DPI.
    Returns out_path.
    """
    from PIL import ImageDraw, ImageFont

    bg = _rgb_tuple(bg_rgb)
    fg = _rgb_tuple(fg_rgb)
    rim = _rgb_tuple(rim_rgb)
    pw = int(round(w_in * dpi))
    ph = int(round(h_in * dpi))
    im = Image.new("RGBA", (pw + 2 * rim_px, ph + 2 * rim_px), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    if rim_px > 0:
        d.rounded_rectangle(
            [0, 0, pw + 2 * rim_px - 1, ph + 2 * rim_px - 1],
            radius=(ph + 2 * rim_px) // 2,
            fill=(rim[0], rim[1], rim[2], 255),
        )
    d.rounded_rectangle(
        [rim_px, rim_px, rim_px + pw - 1, rim_px + ph - 1],
        radius=ph // 2,
        fill=(bg[0], bg[1], bg[2], 255),
    )

    font_path = _find_yahei_font_path(bold=True)
    fs_px = max(8, int(round(ph * 0.62)))
    font = ImageFont.truetype(font_path, fs_px) if font_path else ImageFont.load_default()
    bb = d.textbbox((0, 0), text, font=font)
    tw, th = bb[2] - bb[0], bb[3] - bb[1]
    tx = rim_px + (pw - tw) / 2.0 - bb[0]
    ty = rim_px + (ph - th) / 2.0 - bb[1]
    d.text((tx, ty), text, font=font, fill=(fg[0], fg[1], fg[2], 255))

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    im.save(out_path, "PNG")
    return out_path


def add_tag_pill(slide, left, top, width, height, text, bg_color=C_WHITE, text_color=C_DARK,
                 border_color=C_BLUE_BD, line_pt=0.85, font_size=9.5, bold=True,
                 corner_radius=0.28, dot_color=None, dot_size=0.052, dot_gap=0.044,
                 corner_badge=None):
    """
    Draw a rounded tag pill whose [dot + gap + text] group is mathematically centered inside.
    corner_badge: optional (img_path, w_in, h_in) floating on the top-right border (from generate_micro_badge).
    """
    pill = add_rect(
        slide, left, top, width, height,
        fill_color=bg_color, line_color=border_color, line_pt=line_pt,
        rounded=True, corner_radius=corner_radius,
    )
    if dot_color is not None:
        tw_in = measure_text_width(text, font_size=font_size, bold=bold)
        group_w = dot_size + dot_gap + tw_in
        gx = left + max(0.05, (width - group_w) / 2.0)
        add_rect(
            slide, gx, top + (height - dot_size) / 2.0, dot_size, dot_size,
            fill_color=dot_color, line_color=None, rounded=True, corner_radius=0.5,
        )
        add_textbox(
            slide, gx + dot_size + dot_gap, top,
            max(0.10, width - (gx - left + dot_size + dot_gap) - 0.015), height, text,
            font_size=font_size, bold=bold, color=text_color,
            align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.0,
        )
    else:
        add_textbox(
            slide, left + 0.04, top, max(0.10, width - 0.08), height, text,
            font_size=font_size, bold=bold, color=text_color,
            align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.0,
        )
    if corner_badge is not None:
        b_path, bw_in, bh_in = corner_badge
        slide.shapes.add_picture(
            b_path,
            Inches(left + width - bw_in - 0.04),
            Inches(top - bh_in * 0.56),
            width=Inches(bw_in),
            height=Inches(bh_in),
        )
    return pill


# ---------------------------------------------------------------------------
# Self-Contained Tabler Icon Library (6,193 MIT SVGs in resources/icons/)
# ---------------------------------------------------------------------------
ICONS_ZIP = str(SKILL_DIR / "resources" / "icons" / "tabler_icons.zip")
_ICON_INDEX_CACHE = None


def _load_icon_index():
    global _ICON_INDEX_CACHE
    if _ICON_INDEX_CACHE is None:
        import json
        import zipfile

        with zipfile.ZipFile(ICONS_ZIP, "r") as zf:
            _ICON_INDEX_CACHE = json.loads(zf.read("index.json").decode("utf-8"))
    return _ICON_INDEX_CACHE


def search_icons(query, library=None, limit=12):
    """
    Instant offline keyword search across bundled Tabler icons (tabler-outline / tabler-filled).
    Returns list of dicts: {id, lib, name, category, tags}.
    """
    q = str(query).strip().lower()
    if not q:
        return []
    tokens = [t for t in q.replace("-", " ").split() if t]
    scored = []
    for item in _load_icon_index():
        if library and item["lib"] != library:
            continue
        name = item["name"].lower()
        cat = item.get("category", "").lower()
        tags = [t.lower() for t in item.get("tags", [])]
        score = 0
        if name == q:
            score += 100
        elif name.startswith(q):
            score += 60
        elif q in name:
            score += 35
        for tok in tokens:
            if tok == name:
                score += 40
            elif tok in name:
                score += 18
            if tok in tags:
                score += 16
            elif any(tok in t for t in tags):
                score += 8
            if tok in cat:
                score += 4
        if score > 0:
            # Prefer outline slightly on ties (crisp on white slides)
            tie = 1 if item["lib"] == "tabler-outline" else 0
            scored.append((score, tie, item))
    scored.sort(key=lambda x: (-x[0], -x[1], x[2]["name"]))
    return [x[2] for x in scored[:limit]]


def _rgb_to_hex(color):
    if isinstance(color, str):
        s = color.strip().lstrip("#")
        return f"#{s.upper()}"
    r, g, b = _rgb_tuple(color)
    return f"#{r:02X}{g:02X}{b:02X}"


def _hex_to_rgb(hex_str):
    s = hex_str.strip().lstrip("#")
    return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def _render_svg_alpha_to_rgba(raw_png_path, out_png_path, fg_rgb, bg_circle_rgb=None,
                              size=256, pad_ratio=0.22):
    """
    Convert a black-on-white rendered SVG icon PNG into a razor-sharp transparent RGBA PNG
    tinted to fg_rgb, optionally placed dead-center inside a solid anti-aliased bg_circle_rgb badge.
    """
    import numpy as np
    from PIL import ImageDraw

    im = Image.open(raw_png_path).convert("L")
    if im.size != (size, size):
        im = im.resize((size, size), Image.LANCZOS)
    gray = np.asarray(im, dtype=np.float32) / 255.0
    alpha = np.clip(1.0 - gray, 0.0, 1.0)
    rgba = np.zeros((size, size, 4), dtype=np.uint8)
    rgba[:, :, 0] = fg_rgb[0]
    rgba[:, :, 1] = fg_rgb[1]
    rgba[:, :, 2] = fg_rgb[2]
    rgba[:, :, 3] = np.round(alpha * 255.0).astype(np.uint8)
    fg_im = Image.fromarray(rgba, mode="RGBA")

    if bg_circle_rgb is not None:
        # 2x supersampled circle badge for razor-sharp edge
        ss = size * 2
        badge = Image.new("RGBA", (ss, ss), (0, 0, 0, 0))
        d = ImageDraw.Draw(badge)
        margin = int(round(ss * 0.03))
        d.ellipse(
            [margin, margin, ss - margin - 1, ss - margin - 1],
            fill=(bg_circle_rgb[0], bg_circle_rgb[1], bg_circle_rgb[2], 255),
        )
        badge = badge.resize((size, size), Image.LANCZOS)
        inner = max(8, int(round(size * (1.0 - 2.0 * pad_ratio))))
        fg_scaled = fg_im.resize((inner, inner), Image.LANCZOS)
        off = (size - inner) // 2
        badge.alpha_composite(fg_scaled, (off, off))
        out_im = badge
    else:
        out_im = fg_im

    os.makedirs(os.path.dirname(os.path.abspath(out_png_path)), exist_ok=True)
    out_im.save(out_png_path, "PNG")
    return out_png_path


def render_icons_png(specs, out_dir, size=256, stroke_width=2.0):
    """
    Batch-render bundled Tabler SVG icons into transparent RGBA PNGs using ONE LibreOffice call
    (zero extra Python dependencies). Supports optional circular filled badges.

    specs: list of dicts, each with:
      - id: "tabler-outline/cpu" or "tabler-filled/bolt" (bare name defaults to tabler-outline)
      - color: RGBColor / (r, g, b) / "#RRGGBB" (default C_NAVY)
      - name: output basename without .png (optional, defaults to sanitized id)
      - bg_circle: optional badge circle fill color (RGBColor / tuple / hex)
      - pad_ratio: optional inner padding inside bg_circle (default 0.22)
      - stroke_width: optional per-icon stroke width override

    Returns dict mapping `name` -> absolute PNG path.
    """
    import re
    import shutil
    import subprocess
    import tempfile
    import zipfile

    os.makedirs(out_dir, exist_ok=True)
    tmp_dir = tempfile.mkdtemp(prefix="hx_icons_")
    results = {}
    staged = []
    try:
        with zipfile.ZipFile(ICONS_ZIP, "r") as zf:
            available = set(zf.namelist())
            for spec in specs:
                icon_id = spec["id"]
                if "/" not in icon_id:
                    icon_id = f"tabler-outline/{icon_id}"
                member = f"{icon_id}.svg"
                if member not in available:
                    raise KeyError(f"Icon not found in tabler_icons.zip: {icon_id}")
                raw_svg = zf.read(member).decode("utf-8")
                # Render pure black on white so anti-aliased alpha is mathematically exact for ANY fg color (even white!)
                svg = raw_svg.replace("currentColor", "#000000")
                svg = re.sub(r'width="24"', f'width="{size}"', svg, count=1)
                svg = re.sub(r'height="24"', f'height="{size}"', svg, count=1)
                sw = spec.get("stroke_width", stroke_width)
                if sw != 2.0 and 'stroke-width="2"' in svg:
                    svg = svg.replace('stroke-width="2"', f'stroke-width="{sw:g}"', 1)

                safe_name = spec.get("name") or icon_id.replace("/", "_")
                svg_path = os.path.join(tmp_dir, f"{safe_name}.svg")
                with open(svg_path, "w", encoding="utf-8") as f:
                    f.write(svg)
                staged.append((safe_name, svg_path, spec))

        if not staged:
            return results

        lo_prof = "file:///tmp/lo_prof_ppt"
        cmd = ["soffice", "--headless", "--norestore", "--nodefault",
               f"-env:UserInstallation={lo_prof}", "--convert-to", "png",
               "--outdir", tmp_dir] + [p for _, p, _ in staged]
        proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
        if proc.returncode != 0:
            raise RuntimeError(f"LibreOffice icon render failed: {proc.stderr.strip() or proc.stdout.strip()}")

        for safe_name, _, spec in staged:
            raw_png = os.path.join(tmp_dir, f"{safe_name}.png")
            out_png = os.path.join(out_dir, f"{safe_name}.png")
            fg = _hex_to_rgb(_rgb_to_hex(spec.get("color") or spec.get("fg") or C_NAVY))
            bg_c = spec.get("bg_circle")
            bg_rgb = _hex_to_rgb(_rgb_to_hex(bg_c)) if bg_c is not None else None
            _render_svg_alpha_to_rgba(
                raw_png, out_png, fg, bg_circle_rgb=bg_rgb,
                size=size, pad_ratio=spec.get("pad_ratio", 0.22),
            )
            results[safe_name] = out_png
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    return results


# ---------------------------------------------------------------------------
# Native Excel-Backed PowerPoint Charts (HeXin VI Styled)
# ---------------------------------------------------------------------------
def _apply_chart_xml_font(element, font_name=FONT_MAIN, size_pt=None, bold=None, color_hex=None):
    """Apply unified 微软雅黑 font attributes to an OOXML chart text run/defRPr node."""
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    if element is None:
        return
    if size_pt is not None:
        element.set("sz", str(int(round(size_pt * 100))))
    if bold is not None:
        element.set("b", "1" if bold else "0")
    if color_hex is not None:
        ch = color_hex.lstrip("#").upper()
        for old in element.findall(f"{ns_a}solidFill"):
            element.remove(old)
        sf = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", ch)
        sf.append(clr)
        element.insert(0, sf)
    for tag in ("latin", "ea", "cs"):
        for old in element.findall(f"{ns_a}{tag}"):
            element.remove(old)
        el = OxmlElement(f"a:{tag}")
        el.set("typeface", font_name)
        element.append(el)


def add_native_chart(slide, chart_type, left, top, width, height, categories, series,
                     title=None, colors=None, show_data_labels=True, show_legend=None,
                     number_format=None, gap_width=90, label_font_size=10.5,
                     axis_font_size=10.5, hole_size=55):
    """
    Insert a true Excel-backed editable PowerPoint chart styled in HeXin VI palette & 微软雅黑.

    chart_type: 'column' | 'bar' | 'column_stacked' | 'bar_stacked' | 'line' | 'pie' | 'doughnut'
    categories: list of category labels
    series: list of (series_name, values_list) tuples
    colors: optional list of RGBColor / hex colors (defaults to [C_RED, C_NAVY, C_ORANGE, C_BLUE, C_MUTED])
    """
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION

    type_map = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
        "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "pie": XL_CHART_TYPE.PIE,
        "doughnut": XL_CHART_TYPE.DOUGHNUT,
    }
    if chart_type not in type_map:
        raise ValueError(f"Unsupported chart_type '{chart_type}'. Choose from {sorted(type_map)}")

    palette = list(colors) if colors else [C_RED, C_NAVY, C_ORANGE, C_BLUE, C_MUTED, C_BORDER_DK]
    palette_rgb = [c if isinstance(c, RGBColor) else RGBColor(*_hex_to_rgb(c)) for c in palette]

    data = CategoryChartData()
    data.categories = list(categories)
    for s_name, s_vals in series:
        data.add_series(str(s_name), list(s_vals))

    graphic_frame = slide.shapes.add_chart(
        type_map[chart_type],
        Inches(left), Inches(top), Inches(width), Inches(height),
        data,
    )
    chart = graphic_frame.chart
    chart.has_title = bool(title)
    if title:
        chart.chart_title.text_frame.text = norm_bold_plus(str(title), True)
        for p in chart.chart_title.text_frame.paragraphs:
            for r in p.runs:
                apply_run_font(r)
                r.font.size = Pt(13.0)
                r.font.bold = True
                r.font.color.rgb = C_DARK

    is_circular = chart_type in ("pie", "doughnut")
    eff_legend = (len(series) > 1 or is_circular) if show_legend is None else bool(show_legend)
    chart.has_legend = eff_legend
    if eff_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = FONT_MAIN
        chart.legend.font.size = Pt(axis_font_size)
        chart.legend.font.color.rgb = C_BODY

    plot = chart.plots[0]
    plot.has_data_labels = bool(show_data_labels)
    if chart_type in ("column", "bar", "column_stacked", "bar_stacked"):
        plot.gap_width = int(gap_width)
    if chart_type == "doughnut":
        plot._element.append(parse_xml(f'<c:holeSize xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="{int(hole_size)}"/>'))

    if show_data_labels:
        dl = plot.data_labels
        dl.font.name = FONT_MAIN
        dl.font.size = Pt(label_font_size)
        dl.font.bold = True
        dl.font.color.rgb = C_DARK
        if number_format:
            dl.number_format = number_format
            dl.number_format_is_linked = False
        if chart_type in ("column", "bar"):
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
        elif chart_type == "line":
            dl.position = XL_LABEL_POSITION.ABOVE
        elif chart_type in ("pie", "doughnut"):
            dl.show_percentage = True
            dl.show_value = False
            dl.font.color.rgb = C_WHITE

    # Color series (or slices for circular charts)
    if is_circular:
        ser = plot.series[0]
        for idx_pt in range(len(categories)):
            pt = ser.points[idx_pt]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = palette_rgb[idx_pt % len(palette_rgb)]
            pt.format.line.color.rgb = C_WHITE
            pt.format.line.width = Pt(1.2)
    else:
        for idx_s, ser in enumerate(plot.series):
            clr = palette_rgb[idx_s % len(palette_rgb)]
            if chart_type == "line":
                ser.format.line.color.rgb = clr
                ser.format.line.width = Pt(2.4)
                ser.marker.style = 8  # circle
                ser.marker.size = 7
                ser.marker.format.fill.solid()
                ser.marker.format.fill.fore_color.rgb = clr
                ser.marker.format.line.color.rgb = C_WHITE
                ser.marker.format.line.width = Pt(1.0)
            else:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = clr
                ser.format.line.fill.background()

        # Subtle clean axes & gridlines
        cat_ax = chart.category_axis
        cat_ax.tick_labels.font.name = FONT_MAIN
        cat_ax.tick_labels.font.size = Pt(axis_font_size)
        cat_ax.tick_labels.font.color.rgb = C_BODY
        cat_ax.format.line.color.rgb = C_BORDER_DK
        cat_ax.format.line.width = Pt(0.75)
        cat_ax.has_major_gridlines = False

        val_ax = chart.value_axis
        val_ax.tick_labels.font.name = FONT_MAIN
        val_ax.tick_labels.font.size = Pt(max(9.5, axis_font_size - 0.5))
        val_ax.tick_labels.font.color.rgb = C_MUTED
        val_ax.format.line.fill.background()
        val_ax.has_major_gridlines = True
        val_ax.major_gridlines.format.line.color.rgb = RGBColor(0xE5, 0xEA, 0xF0)
        val_ax.major_gridlines.format.line.width = Pt(0.6)
        if number_format:
            val_ax.tick_labels.number_format = number_format
            val_ax.tick_labels.number_format_is_linked = False

    # Strip outer chart frame border & unify East Asian font across chart XML
    ns_c = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    cSpace = chart._chartSpace
    spPr = cSpace.find(f"{ns_c}spPr")
    if spPr is None:
        spPr = parse_xml(
            f'<c:spPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
            f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
        )
        cSpace.append(spPr)
    for def_rpr in cSpace.iter(f"{ns_a}defRPr"):
        _apply_chart_xml_font(def_rpr, FONT_MAIN)
    for r_pr in cSpace.iter(f"{ns_a}rPr"):
        _apply_chart_xml_font(r_pr, FONT_MAIN)
    return graphic_frame


# ---------------------------------------------------------------------------
# Built-in Pure-Vector Diagram Library (20 Curated Editable Components)
# ---------------------------------------------------------------------------
DIAGRAM_LIBRARY_PPTX = SKILL_DIR / "resources" / "diagram_library.pptx"
DIAGRAM_INDEX_JSON = SKILL_DIR / "resources" / "diagram_index.json"


def list_diagrams(category=None):
    """Return metadata dicts for curated built-in native vector diagrams."""
    import json
    if not DIAGRAM_INDEX_JSON.exists():
        return []
    with open(DIAGRAM_INDEX_JSON, "r", encoding="utf-8") as f:
        items = json.load(f)
    if category:
        items = [x for x in items if x.get("cat") == category]
    return items


def _remap_diagram_colors(el, scheme_map, srgb_map=None):
    """Resolve schemeClr -> explicit srgbClr (keeping alpha/tint/shade/lumMod children) and remap srgb hues."""
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    srgb_map = srgb_map or {}
    for node in list(el.iter()):
        if node.tag == f"{ns_a}schemeClr":
            val = node.get("val", "")
            if val in scheme_map:
                node.tag = f"{ns_a}srgbClr"
                node.set("val", scheme_map[val])
        elif node.tag == f"{ns_a}srgbClr" and srgb_map:
            uv = (node.get("val") or "").upper()
            if uv in srgb_map:
                node.set("val", srgb_map[uv])


def import_diagram(prs, key, tab_label, title_text, lead_line=None,
                   theme="cobalt_crimson", target_box=None,
                   notes="", title_fs=20, font_name=FONT_MAIN):
    """
    Create an official HeXin body slide and clone a curated pure-vector diagram component
    from resources/diagram_library.pptx into its safe content area.

    All shapes remain 100% native editable PowerPoint shapes (edit text, swap icons, adjust
    colors freely). Uses exact designer Bezier/arc geometry with zero hand-coding distortion.

    theme:
      - "cobalt_crimson": Royal cobalt (#3256C8) primary + HeXin theme red (#C00000) accent (default)
      - "cobalt":         Royal cobalt (#3256C8) + luminous sky blue (#4B8DF8)
      - "crimson":        HeXin theme red (#C80808) + coral accent (#E04A4A)
      - "keep":           Preserve source vibrant blue (#0165FF) + cyan (#00BEFF)

    Returns (slide, imported_elements).
    """
    import copy
    import io
    from pptx.shapes.autoshape import Shape as _AutoShape

    items = list_diagrams()
    match = next((x for x in items if x["key"] == key or str(x["src"]) == str(key)), None)
    if match is None:
        avail = ", ".join(x["key"] for x in items)
        raise KeyError(f"Unknown diagram key {key!r}. Available: {avail}")

    if target_box is None:
        top_y = 1.32 if lead_line else 0.94
        target_box = (CONTENT_X, top_y, CONTENT_W, 6.94 - top_y)
    tx, ty, tw, th = target_box

    dst_slide = add_body_slide(
        prs, tab_label, title_text, lead_line=lead_line, notes=notes, title_fs=title_fs
    )
    lib_prs = Presentation(str(DIAGRAM_LIBRARY_PPTX))
    src_slide = lib_prs.slides[match["lib_idx"]]

    # Measure combined bounding box of all top-level shapes on source diagram slide
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    ns_p = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    allowed_tags = {f"{ns_p}sp", f"{ns_p}grpSp", f"{ns_p}cxnSp", f"{ns_p}pic", f"{ns_p}graphicFrame"}

    src_shapes = []
    slide_w_emu = int(Inches(SLIDE_W))
    slide_h_emu = int(Inches(SLIDE_H))
    for sh in src_slide.shapes:
        if sh._element.tag not in allowed_tags:
            continue
        # Strip full-slide decorative background rectangle (no text, covers canvas) so diagram floats cleanly on white
        if sh.left is not None and sh.top is not None and sh.width is not None and sh.height is not None:
            has_txt = bool(sh.has_text_frame and sh.text_frame.text.strip())
            if not has_txt and sh.width >= slide_w_emu * 0.92 and sh.height >= slide_h_emu * 0.90:
                continue
        src_shapes.append(sh)
    if not src_shapes:
        return dst_slide, []

    min_x = min(sh.left for sh in src_shapes)
    min_y = min(sh.top for sh in src_shapes)
    max_x = max(sh.left + sh.width for sh in src_shapes)
    max_y = max(sh.top + sh.height for sh in src_shapes)
    src_w = max(1, max_x - min_x)
    src_h = max(1, max_y - min_y)

    # Also compute uniform scale for grouped shapes' internal font/stroke fidelity
    tgt_x = int(Inches(tx))
    tgt_y = int(Inches(ty))
    tgt_w = int(Inches(tw))
    tgt_h = int(Inches(th))
    scale = min(tgt_w / float(src_w), tgt_h / float(src_h), 1.0)
    off_x = tgt_x + (tgt_w - int(src_w * scale)) // 2 - int(min_x * scale)
    off_y = tgt_y + (tgt_h - int(src_h * scale)) // 2 - int(min_y * scale)

    # Theme color tables (resolves source theme accent1=0165FF, accent2=00BEFF deterministically)
    base_scheme = {
        "dk1": "1F2937", "tx1": "1F2937",
        "lt1": "FFFFFF", "bg1": "FFFFFF",
        "dk2": "374151", "tx2": "374151",
        "lt2": "F3F5F8", "bg2": "F3F5F8",
        "accent3": "EEF2FA", "accent4": "FFD166",
        "accent5": "4C79D9", "accent6": "2E75B6",
    }
    if theme == "cobalt_crimson":
        scheme_map = {**base_scheme, "accent1": "3256C8", "accent2": "C00000"}
        srgb_map = {"0165FF": "3256C8", "0066FF": "3256C8", "00BEFF": "C81018", "00B0F0": "C00000", "2548A6": "2548A6"}
    elif theme == "cobalt":
        scheme_map = {**base_scheme, "accent1": "3256C8", "accent2": "4B8DF8"}
        srgb_map = {"0165FF": "3256C8", "0066FF": "3256C8", "00BEFF": "4B8DF8", "00B0F0": "4B8DF8"}
    elif theme == "crimson":
        scheme_map = {**base_scheme, "accent1": "C80808", "accent2": "E24B4B"}
        srgb_map = {"0165FF": "C80808", "0066FF": "C00000", "00BEFF": "E24B4B", "00B0F0": "D93838"}
    elif theme == "keep":
        scheme_map = {**base_scheme, "accent1": "0165FF", "accent2": "00BEFF"}
        srgb_map = {}
    else:
        raise ValueError(f"Unknown theme {theme!r}; expected cobalt_crimson/cobalt/crimson/keep")

    # Assign unique shape IDs on dst_slide
    spTree = dst_slide.shapes._spTree
    used_ids = {int(el.get("id")) for el in spTree.iter(f"{ns_p}cNvPr") if (el.get("id") or "").isdigit()}
    next_id = (max(used_ids) + 1) if used_ids else 100

    # Copy any referenced image rels (skip external links)
    rel_map = {}
    for rid, rel in src_slide.part.rels.items():
        if "image" in rel.reltype and not rel.is_external:
            blob = rel.target_part.blob
            _, new_rid = dst_slide.part.get_or_add_image_part(io.BytesIO(blob))
            rel_map[rid] = new_rid

    def _rescale_top_xfrm(el):
        if el.tag == f"{ns_p}grpSp":
            xfrm = el.find(f"{ns_p}grpSpPr/{ns_a}xfrm")
        elif el.tag == f"{ns_p}graphicFrame":
            xfrm = el.find(f"{ns_p}xfrm")
        else:
            xfrm = el.find(f"{ns_p}spPr/{ns_a}xfrm")
        if xfrm is None:
            return
        off = xfrm.find(f"{ns_a}off")
        ext = xfrm.find(f"{ns_a}ext")
        if off is not None and ext is not None:
            ox = int(off.get("x", "0"))
            oy = int(off.get("y", "0"))
            ex = int(ext.get("cx", "0"))
            ey = int(ext.get("cy", "0"))
            off.set("x", str(int(ox * scale) + off_x))
            off.set("y", str(int(oy * scale) + off_y))
            ext.set("cx", str(max(1, int(ex * scale))))
            ext.set("cy", str(max(1, int(ey * scale))))

    imported = []
    for sh in src_shapes:
        new_el = copy.deepcopy(sh._element)
        _rescale_top_xfrm(new_el)
        _remap_diagram_colors(new_el, scheme_map, srgb_map)
        # Re-assign unique cNvPr ids, remap image rIds, and unify fonts to 微软雅黑
        for sub in new_el.iter():
            if sub.tag == f"{ns_p}cNvPr":
                sub.set("id", str(next_id))
                next_id += 1
            elif sub.tag in (f"{ns_a}latin", f"{ns_a}ea", f"{ns_a}cs", f"{ns_a}sym"):
                sub.set("typeface", font_name)
            # Remap embedded image relationships
            emb = sub.get(f"{ns_r}embed")
            if emb and emb in rel_map:
                sub.set(f"{ns_r}embed", rel_map[emb])
        # Trim tight horizontal margins so YaHei labels inside badges/pills/spheres never wrap early
        for body_pr in new_el.iter(f"{ns_a}bodyPr"):
            for attr in ("lIns", "rIns"):
                cur_ins = body_pr.get(attr)
                if cur_ins is None or (cur_ins.isdigit() and int(cur_ins) > 12700):
                    body_pr.set(attr, "12700")  # ~1pt
        # Scale text sizes strictly proportionally (0.82 compensates YaHei width vs condensed source fonts)
        for rpr in new_el.iter(f"{ns_a}rPr"):
            sz = rpr.get("sz")
            if sz and sz.isdigit():
                new_sz = max(850, int(int(sz) * scale * 0.82))
                rpr.set("sz", str(new_sz))
        for def_rpr in new_el.iter(f"{ns_a}defRPr"):
            sz = def_rpr.get("sz")
            if sz and sz.isdigit():
                new_sz = max(850, int(int(sz) * scale * 0.82))
                def_rpr.set("sz", str(new_sz))
        spTree.append(new_el)
        imported.append(new_el)

    return dst_slide, imported


# ---------------------------------------------------------------------------
# Lightweight Native Layout Primitives (Brushes, Not Rigid Templates)
# ---------------------------------------------------------------------------
def add_hex_quad(slide, center_x, center_y, core_text, quads,
                 top_label="", bottom_label="",
                 core_top=RGBColor(0xC8, 0x08, 0x08), core_bot=RGBColor(0xB0, 0x00, 0x00),
                 card_left_x=CONTENT_X + 0.06, card_right_end=CONTENT_X + CONTENT_W - 0.06,
                 card_h=1.20):
    """
    Draw a symmetric radial hub with a central hexagon core, dashed orbit ring, 4 gradient
    satellite circles, chevron indicators («/»), and 4 layered floating white callout cards.

    quads: list of 4 tuples [(side 'L'|'R', row 0|1, circle_label, card_title, card_desc, circle_rgb), ...]
    """
    cx, cy = center_x, center_y
    add_oval(slide, cx - 2.38, cy - 2.38, 4.76, 4.76, fill_color=RGBColor(0xF5, 0xF7, 0xFD), line_color=None)
    ring = add_oval(slide, cx - 2.26, cy - 2.26, 4.52, 4.52, fill_color=None,
                    line_color=RGBColor(0xC5, 0xD2, 0xEE), line_pt=1.3)
    ring.line.dash_style = MSO_LINE_DASH_STYLE.DASH

    hx = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(cx - 1.08), Inches(cy - 0.94), Inches(2.16), Inches(1.88))
    if hx.adjustments:
        hx.adjustments[0] = 0.25
    _set_linear_gradient(hx, core_top, core_bot, angle=270.0)
    hx.line.color.rgb = C_WHITE
    hx.line.width = Pt(3.0)
    strip_shadow(hx)
    add_textbox(slide, cx - 0.88, cy - 0.56, 1.76, 1.12, core_text,
                font_size=18.0, bold=True, color=C_WHITE,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)

    arr_c = RGBColor(0xC9, 0xD4, 0xEC)
    add_arrow(slide, "left",  cx - 1.72, cy - 0.14, 0.44, 0.28, fill_color=arr_c)
    add_arrow(slide, "right", cx + 1.28, cy - 0.14, 0.44, 0.28, fill_color=arr_c)
    add_arrow(slide, "up",    cx - 0.14, cy - 1.62, 0.28, 0.44, fill_color=arr_c)
    add_arrow(slide, "down",  cx - 0.14, cy + 1.18, 0.28, 0.44, fill_color=arr_c)

    if top_label:
        add_textbox(slide, cx - 1.20, cy - 2.66, 2.40, 0.28, top_label,
                    font_size=12.0, bold=True, color=RGBColor(0x8C, 0xA0, 0xC8), align=PP_ALIGN.CENTER)
    if bottom_label:
        add_textbox(slide, cx - 1.20, cy + 2.38, 2.40, 0.28, bottom_label,
                    font_size=12.0, bold=True, color=RGBColor(0x8C, 0xA0, 0xC8), align=PP_ALIGN.CENTER)

    for side, row, clbl, ct, cd, cc in quads:
        ym = cy - 1.22 if row == 0 else cy + 1.22
        if side == "L":
            ccx = cx - 1.88
            card_x = card_left_x
            card_w = ccx - 0.88 - card_x
            arr_x, arr_txt = ccx - 0.82, "«"
        else:
            ccx = cx + 1.88
            card_x = ccx + 0.88
            card_w = card_right_end - card_x
            arr_x, arr_txt = ccx + 0.62, "»"

        ov = add_oval(slide, ccx - 0.60, ym - 0.60, 1.20, 1.20, fill_color=cc, line_color=C_WHITE, line_pt=2.5)
        bot_c = RGBColor(0xB0, 0x00, 0x00) if _rgb_tuple(cc) == _rgb_tuple(C_RED) else C_COBALT_DARK
        _set_linear_gradient(ov, cc, bot_c, angle=270.0)
        add_textbox(slide, ccx - 0.50, ym - 0.36, 1.00, 0.72, clbl,
                    font_size=13.0, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        add_textbox(slide, arr_x, ym - 0.22, 0.26, 0.44, arr_txt,
                    font_size=22.0, bold=True, color=cc,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_rect(slide, card_x + 0.05, ym - card_h / 2.0 + 0.055, card_w, card_h,
                 fill_color=RGBColor(0xE3, 0xE9, 0xF5), rounded=True, corner_radius=0.06)
        add_rect(slide, card_x, ym - card_h / 2.0, card_w, card_h,
                 fill_color=C_WHITE, line_color=RGBColor(0xDC, 0xE3, 0xF2), line_pt=0.9,
                 rounded=True, corner_radius=0.06)
        add_textbox(slide, card_x + 0.22, ym - card_h / 2.0 + 0.16, card_w - 0.44, 0.30, ct,
                    font_size=13.5, bold=True, color=cc, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, card_x + 0.22, ym - card_h / 2.0 + 0.50, card_w - 0.44, card_h - 0.60, cd,
                    font_size=11.5, color=C_BODY, valign=MSO_ANCHOR.TOP, line_spacing=1.24)


def add_diagonal_steps(slide, left, top, tiers, step_dx=1.12, step_dy=0.80,
                       item_w=3.20, bar_h=0.66, title_size=12.5, desc_size=11.0,
                       icon_path=None, icon_size=0.95):
    """
    Draw a minimalist borderless diagonal tier stack (great for security levels / layered governance).
    tiers: list of (title, desc, accent_color)
    """
    if icon_path:
        slide.shapes.add_picture(icon_path, Inches(left + 0.12), Inches(top + max(0.6, (len(tiers) - 1) * step_dy * 0.65)),
                                 width=Inches(icon_size))
    for i, (tt, td, tc) in enumerate(tiers):
        tx = left + i * step_dx
        ty = top + i * step_dy
        add_rect(slide, tx, ty, 0.055, bar_h, fill_color=tc)
        add_textbox(slide, tx + 0.16, ty, item_w, 0.28, tt,
                    font_size=title_size, bold=True, color=tc, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, tx + 0.16, ty + 0.28, item_w, bar_h - 0.28, td,
                    font_size=desc_size, color=C_BODY, valign=MSO_ANCHOR.TOP, line_spacing=1.20)


def add_bezier_curve(slide, start_xy, ctrl1_xy, ctrl2_xy, end_xy,
                     color=C_COBALT, line_pt=2.2, dashed=False, arrow_end=False):
    """
    Draw a silky-smooth native OOXML cubic Bezier curve (<a:custGeom><a:cubicBezTo>) between
    start_xy and end_xy (all coordinates in inches). Crisp vector in PowerPoint/WPS/LibreOffice.
    """
    xs = [start_xy[0], ctrl1_xy[0], ctrl2_xy[0], end_xy[0]]
    ys = [start_xy[1], ctrl1_xy[1], ctrl2_xy[1], end_xy[1]]
    min_x, max_x = min(xs), max(xs)
    min_y, max_y = min(ys), max(ys)
    pad = 0.08
    bx = min_x - pad
    by = min_y - pad
    bw = max(0.05, (max_x - min_x) + 2 * pad)
    bh = max(0.05, (max_y - min_y) + 2 * pad)
    pw, ph = 100000, 100000

    def _pt(xy):
        px = int(round((xy[0] - bx) / bw * pw))
        py = int(round((xy[1] - by) / bh * ph))
        return f'<a:pt x="{px}" y="{py}"/>'

    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(bx), Inches(by), Inches(bw), Inches(bh))
    sh.fill.background()
    sh.line.color.rgb = color
    sh.line.width = Pt(line_pt)
    if dashed:
        sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    strip_shadow(sh)

    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    spPr = sh._element.spPr
    for old_g in spPr.findall(f"{{{ns_a}}}prstGeom"):
        spPr.remove(old_g)
    cust_xml = (
        f'<a:custGeom xmlns:a="{ns_a}">'
        f'<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
        f'<a:rect l="0" t="0" r="{pw}" b="{ph}"/>'
        f'<a:pathLst><a:path w="{pw}" h="{ph}">'
        f'<a:moveTo>{_pt(start_xy)}</a:moveTo>'
        f'<a:cubicBezTo>{_pt(ctrl1_xy)}{_pt(ctrl2_xy)}{_pt(end_xy)}</a:cubicBezTo>'
        f'</a:path></a:pathLst></a:custGeom>'
    )
    spPr.insert(1, parse_xml(cust_xml))

    if arrow_end:
        ln = spPr.find(f"{{{ns_a}}}ln")
        if ln is not None:
            ln.append(parse_xml(f'<a:tailEnd xmlns:a="{ns_a}" type="triangle" w="med" len="med"/>'))
    return sh
