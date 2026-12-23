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
