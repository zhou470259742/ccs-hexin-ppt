#!/usr/bin/env python3
"""
On-screen text & deck-cohesion auditor for 中通服和信科技有限公司 PPTX decks.

Scans all visible text (shapes + tables, strictly excluding speaker notes) for:
  1) 5 categories of formal presentation violations ("meta-leakage", prompt
     residue, planner self-commentary, WIP construction labels, and AI slop/tone tells).
  2) Deck-level cohesion & anti-bloat checks ([DECK_COHESION_WARN]):
     - Cross-slide repeated phrases (catch copy-paste / multi-slide rehashing)
     - Overview / summary / closing slide character bloat ([OVERVIEW_BLOAT])

Usage:
    python3 audit_text.py <path/to/deck.pptx> [--warn-only] [--strict-cohesion] [--dump-all]
"""

import argparse
from collections import defaultdict
import re
import sys
from pptx import Presentation

RULES = [
    (
        "META_BRACKET",
        "结构/编辑括号标签（应删除或移入备注）",
        [
            r"（对外[^）]*对内）",
            r"（衔接[^）]*）",
            r"（非卡片[^）]*）",
            r"（[左中右]）",
            r"（如图）",
            r"（图中[^）]*）",
            r"（如\s*\d+[^）]*）",
            r"（点击播放）",
            r"（视频可点播）",
            r"（待补充）",
        ],
    ),
    (
        "DIALOG_LEAK",
        "对话要求/沟通口吻残影（不应印在正式大屏）",
        [
            r"不堆砌[^，。；]*口号",
            r"不漂浮",
            r"前后真实对比",
            r"以前客户怎么[做干]",
            r"我们落地了什么创新",
            r"拿不准",
            r"请教",
            r"虚浮",
            r"不注水",
            r"真有积累",
        ],
    ),
    (
        "PLANNER_SELF_EXPLAIN",
        "策划自我解释/元叙事（直接说结论，不解释结构）",
        [
            r"破[^，。；]{1,8}坎",
            r"破解瓶颈",
            r"对应瓶颈",
            r"一句话看",
            r"一[页图张表](?:总览|看懂|看清|读懂|览全|尽览)",
            r"本页聚焦",
            r"本页先",
            r"思考结论：",
            r"复盘结论：",
            r"衔接下页",
        ],
    ),
    (
        "WIP_SCAFFOLD",
        "施工痕迹/半成品占位语（空位请留白，不印提示语）",
        [
            r"补充位",
            r"素材位",
            r"素材预留",
            r"预留说明",
            r"待补充",
            r"后续填入",
            r"后续替换",
            r"后续将持续充实",
            r"占位",
        ],
    ),
    (
        "AI_SLOP_TONE",
        "空洞 AI 套话或失衡语气",
        [
            r"降维打击",
            r"全面碾压",
            r"全方位赋能",
            r"深耕细作",
            r"多维发力",
            r"起步态",
        ],
    ),
    (
        "TELEGRAPHIC_SLANG",
        "生硬报文体/看不懂的硬缩略（请改为完整顺口的自然中文）",
        [
            r"教一次[自动]*复刻",
            r"管权",
            r"接业务口",
            r"桌控",
            r"经分(?!析)",
            r"跨体协作",
            r"多体(?:协作|协同|联动)",
            r"按权直连",
            r"人审(?:确认|签字)",
            r"高敏人工",
            r"测试造数",
            r"单测构造",
            r"同\s*MR\s*(?:追溯|同步)",
            r"定名爆火",
            r"人工跑表",
            r"算分出稿",
            r"元素首发",
            r"闭环用",
            r"无人外操",
            r"高套(?!餐)",
        ],
    ),
    (
        "JARGON_TRANSLATIONESE",
        "AI 味黑话/程序员翻译腔（请改为一秒听懂的平实商务中文）",
        [
            r"原语",
            r"真实位置",
            r"三层位置",
            r"元规划",
            r"算子",
            r"无状态",
            r"守护进程",
            r"前台进程",
            r"范式解构",
            r"穿透[^\n，。；]{1,10}(?:实践|热词)",
            r"代码熵增",
            r"防熵增",
            r"热插拔",
            r"控制权转移",
            r"难穷举",
        ],
    ),
    (
        "COINED_COMPRESSION",
        "生造硬压缩词（请改为真人汇报会说的自然正式中文）",
        [
            r"人控(?:对话|步骤|流程)",
            r"底座管(?:运行|执行)",
            r"底座之内",
            r"人盯屏",
            r"死绑",
            r"操电脑",
            r"并出卡",
            r"画死",
            r"写死",
        ],
    ),
    (
        "OVERLY_CASUAL_SLANG",
        "过土口语/极客俚语（不符央国企正式大屏汇报语域）",
        [
            r"手搓",
            r"(?:上岗|替人|标准|底座)干活",
            r"把活干完",
            r"派活",
            r"打扰人",
            r"防胡编|胡编",
            r"踩(?:一样的)?坑",
            r"凑数",
            r"改码互踩",
            r"刚性卡死",
            r"供血站",
            r"抄作业",
        ],
    ),
]


def extract_slide_texts(slide):
    """Return all visible on-screen text lines for one slide (excluding notes)."""
    items = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            txt = sh.text_frame.text.strip().replace("\n", " / ")
            if txt:
                items.append(txt)
        if sh.has_table:
            for row in sh.table.rows:
                row_txt = " | ".join(c.text.strip().replace("\n", " ") for c in row.cells)
                if row_txt.strip():
                    items.append(row_txt)
    return items


BOILERPLATE_LINES = {
    "中通服和信科技有限公司",
    "中国通信服务",
    "china comservice",
    "目录",
    "第一部分",
    "第二部分",
    "第三部分",
}
PAGE_FOOTER_RX = re.compile(r"^\d{2}\s*/\s*\d{2}$")
OVERVIEW_TITLE_RX = re.compile(r"(总览|全景|思考|判断|协同|复盘)")
STRIP_NOISE_RX = re.compile(r"[^\u4e00-\u9fffA-Za-z0-9]+")


def is_boilerplate(line: str) -> bool:
    s = line.strip()
    if not s or PAGE_FOOTER_RX.match(s):
        return True
    if s.lower() in BOILERPLATE_LINES:
        return True
    return False


def find_slide_title(lines) -> str:
    for line in lines:
        if is_boilerplate(line):
            continue
        if re.match(r"^(?:[1-3]\.\d+|面向)", line):
            return line
    for line in lines:
        if not is_boilerplate(line) and len(line) >= 6:
            return line
    return ""


def check_deck_cohesion(slide_records, overview_budget=520):
    """
    Detect cross-slide repeated phrases and bloated overview/closing slides.
    slide_records: list of (slide_idx, title, total_chars, filtered_lines)
    """
    # Step 1: Identify overview/closing bloat
    overview_bloats = []
    for s_idx, title, total_chars, _ in slide_records:
        if total_chars < 60:
            continue
        if title and OVERVIEW_TITLE_RX.search(title) and total_chars > overview_budget:
            overview_bloats.append((s_idx, title, total_chars))

    # Step 2: Cross-slide repeated maximal substrings via 8-char sliding anchors
    # Work per non-boilerplate segment within each non-TOC slide
    slide_segments = {}
    anchor_map = defaultdict(set)  # 8-char normalized anchor -> set of slide_idx
    ANCHOR_LEN = 8

    for s_idx, _, total_chars, lines in slide_records:
        if total_chars < 80:  # skip cover, TOC, ending slides
            continue
        segs = []
        for line in lines:
            for part in re.split(r"[。；！？”“、：:\s/\|｜•▪·▶◀→↓↑—\-（）()]+", line):
                norm = STRIP_NOISE_RX.sub("", part)
                if len(norm) >= ANCHOR_LEN:
                    segs.append((part.strip(), norm))
        slide_segments[s_idx] = segs
        for _, norm in segs:
            for k in range(len(norm) - ANCHOR_LEN + 1):
                gram = norm[k : k + ANCHOR_LEN]
                # Skip purely numeric or trivial date-like strings
                if gram.isdigit():
                    continue
                anchor_map[gram].add(s_idx)

    # Expand frequent/repeated anchors into maximal phrases seen cleanly inside source segments
    phrase_slides = defaultdict(set)
    # Candidate seeds: 8+ char substrings shared by >=3 slides, or >=12 char substrings shared by >=2 slides
    pair_seeds = [g for g, sset in anchor_map.items() if len(sset) >= 2]

    # Map normalized substring -> original clean surface form & slide occurrences
    for seed in pair_seeds:
        sset = sorted(anchor_map[seed])
        # Collect exact segments containing this seed
        hits = []
        for s_idx in sset:
            for raw, norm in slide_segments[s_idx]:
                pos = norm.find(seed)
                if pos != -1:
                    hits.append((s_idx, raw, norm, pos))
        if len({h[0] for h in hits}) < 2:
            continue
        # Grow rightward from each pair of hits on different slides to find maximal shared normalized span
        for idx_a in range(len(hits)):
            sa, raw_a, na, pa = hits[idx_a]
            for idx_b in range(idx_a + 1, len(hits)):
                sb, raw_b, nb, pb = hits[idx_b]
                if sa == sb:
                    continue
                # Expand left and right
                l = 0
                while pa - l - 1 >= 0 and pb - l - 1 >= 0 and na[pa - l - 1] == nb[pb - l - 1]:
                    l += 1
                r = ANCHOR_LEN
                while pa + r < len(na) and pb + r < len(nb) and na[pa + r] == nb[pb + r]:
                    r += 1
                sub = na[pa - l : pa + r]
                # Count distinct slides containing `sub`
                matched_slides = {
                    sx
                    for sx, segs in slide_segments.items()
                    if any(sub in nm for _, nm in segs)
                }
                if len(matched_slides) >= 3 or (len(matched_slides) >= 2 and len(sub) >= 12):
                    phrase_slides[sub] |= matched_slides

    # Filter generic domain terms and deduplicate substrings covered by longer ones
    GENERIC_SKIP = {
        "中通服和信",
        "中国电信",
        "技术研发事业部",
        "人工智能",
        "一体化智能体平台",
        "独立本体平台",
        "自主规划Agent",
    }
    # Sort longest & widest slide coverage first
    candidates = sorted(
        phrase_slides.items(),
        key=lambda kv: (len(kv[1]), len(kv[0])),
        reverse=True,
    )
    kept_repeats = []
    for phrase, sset in candidates:
        if any(g in phrase and len(phrase) <= len(g) + 2 for g in GENERIC_SKIP):
            continue
        # Require at least 4 CJK characters so pure English identifiers alone don't clutter
        if len(re.findall(r"[\u4e00-\u9fff]", phrase)) < 4:
            continue
        # Skip if strictly contained in an already kept phrase covering the same or superset slides
        if any(phrase in kp and sset.issubset(kss) for kp, kss in kept_repeats):
            continue
        kept_repeats.append((phrase, sset))
        if len(kept_repeats) >= 12:
            break

    return overview_bloats, kept_repeats


KEY_METRIC_RX = re.compile(
    r"(?:\d+(?:\.\d+)?\s*(?:万元|万|亿元|亿|元|%|个百分点|人天|人|台|项|家|笔)(?:\s*[＋+])?)"
)
TRIVIAL_METRIC_RX = re.compile(r"^(?:0|1|2|3|100)(?:项|台|人|家|%)$")


def check_same_slide_repeats(slide_records, min_count=3):
    """Flag key metrics/amounts repeated >= min_count times on the same slide (non-blocking warning)."""
    warnings = []
    for s_idx, _, total_chars, lines in slide_records:
        if total_chars < 60:
            continue
        counts = defaultdict(int)
        for line in lines:
            for m in KEY_METRIC_RX.finditer(line):
                token = re.sub(r"\s+", "", m.group(0)).replace("+", "＋")
                if TRIVIAL_METRIC_RX.match(token):
                    continue
                counts[token] += 1
        for tok, cnt in sorted(counts.items(), key=lambda kv: -kv[1]):
            if cnt >= min_count:
                warnings.append((s_idx, tok, cnt))
    return warnings


def check_typography(prs):
    """
    Audit typography rules across all visible shapes & tables (skipping footer y >= 7.05"):
      - [LEAD_TOO_SMALL] (blocking): header lead line (0.72 <= y <= 1.18, len >= 10) < 16.0pt
      - [MICRO_FONT] (blocking): any non-footer visible run < 9.0pt
      - [BODY_FONT_SMALL]: any body paragraph (y >= 1.20, stripped len >= 16) with a run < 12.0pt
    """
    lead_issues = []
    micro_issues = []
    body_small_issues = []

    def inspect_text_frame(s_idx, top_in, tf, is_table=False):
        for p in tf.paragraphs:
            p_txt = p.text.strip()
            if not p_txt:
                continue
            run_sizes = []
            for r in p.runs:
                rt = r.text.strip()
                if not rt:
                    continue
                sz = r.font.size.pt if r.font.size else None
                if sz is not None:
                    run_sizes.append((sz, rt))
            if not run_sizes:
                continue
            min_sz = min(sz for sz, _ in run_sizes)
            if not is_table and 0.72 <= top_in <= 1.18 and len(p_txt) >= 10 and min_sz < 16.0:
                lead_issues.append((s_idx, min_sz, p_txt))
            if min_sz < 9.0:
                micro_issues.append((s_idx, min_sz, p_txt))
            if top_in >= 1.20 and len(p_txt) >= 16 and min_sz < 12.0:
                body_small_issues.append((s_idx, min_sz, p_txt))

    for s_idx, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            top_in = sh.top.inches if sh.top is not None else 0.0
            if top_in >= 7.05:
                continue
            if sh.has_text_frame:
                inspect_text_frame(s_idx, top_in, sh.text_frame, is_table=False)
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        inspect_text_frame(s_idx, top_in, cell.text_frame, is_table=True)

    return lead_issues, micro_issues, body_small_issues


def _try_load_measure():
    """Import measure_text_width from sibling ppt_kit if available."""
    import os
    here = os.path.dirname(os.path.abspath(__file__))
    if here not in sys.path:
        sys.path.insert(0, here)
    try:
        from ppt_kit import measure_text_width
        return measure_text_width
    except Exception:
        return None


def _estimate_wrapped_lines(text, box_w_in, font_size_pt, bold, measure_fn):
    """Estimate wrapped display lines for a single paragraph (conservative greedy char wrap)."""
    if not text:
        return []
    if box_w_in <= 0.15:
        return [text]
    lines = []
    cur = ""
    cur_w = 0.0
    usable_w = box_w_in * 0.98
    for ch in text:
        cw = measure_fn(ch, font_size_pt, bold) if measure_fn else (
            (font_size_pt / 72.0) if ord(ch) > 127 else (font_size_pt / 72.0) * 0.56
        )
        if cur and cur_w + cw > usable_w:
            lines.append(cur)
            cur = ch
            cur_w = cw
        else:
            cur += ch
            cur_w += cw
    if cur:
        lines.append(cur)
    return lines


def check_layout_and_structure(prs):
    """
    Lightweight pre-render geometry & structure diagnostics:
      - [TEXT_OVERFLOW_EST]: estimated wrapped height exceeds text box height (> 1.18x)
      - [CJK_ORPHAN_WRAP]: wrapped tail line leaves only 1-2 CJK chars alone
      - [DECK_TABLE_OVERUSE]: >= 3 slides contain large tables (>= 4 rows x >= 3 cols)
    """
    measure_fn = _try_load_measure()
    overflows = []
    orphans = []
    row_drifts = []
    table_slides = []

    for s_idx, slide in enumerate(prs.slides, 1):
        has_big_table = False
        for sh in slide.shapes:
            if sh.has_table:
                if len(sh.table.rows) >= 4 and len(sh.table.columns) >= 3:
                    has_big_table = True
                continue
            if not sh.has_text_frame:
                continue
            top_in = sh.top.inches if sh.top is not None else 0.0
            if top_in >= 7.05:
                continue
            box_w = sh.width.inches if sh.width is not None else 0.0
            box_h = sh.height.inches if sh.height is not None else 0.0
            if box_w < 0.7 or box_h < 0.20:
                continue
            tf = sh.text_frame
            ml = (tf.margin_left.inches if tf.margin_left is not None else 0.0)
            mr = (tf.margin_right.inches if tf.margin_right is not None else 0.0)
            mt = (tf.margin_top.inches if tf.margin_top is not None else 0.0)
            mb = (tf.margin_bottom.inches if tf.margin_bottom is not None else 0.0)
            eff_w = max(0.2, box_w - ml - mr)
            eff_h = max(0.15, box_h - mt - mb)
            total_est_h = 0.0
            checked_orphan_for_shape = False
            for p in tf.paragraphs:
                p_txt = p.text.strip()
                if not p_txt:
                    continue
                sizes = [r.font.size.pt for r in p.runs if r.font.size and r.text.strip()]
                bolds = [bool(r.font.bold) for r in p.runs if r.text.strip()]
                fs = max(sizes) if sizes else 12.0
                bld = any(bolds)
                ls = p.line_spacing if isinstance(p.line_spacing, (int, float)) else 1.22
                wrapped = _estimate_wrapped_lines(p_txt, eff_w, fs, bld, measure_fn)
                line_h_in = (fs * ls * 1.12) / 72.0  # cross-platform CJK YaHei line-height headroom
                total_est_h += len(wrapped) * line_h_in
                if (
                    not checked_orphan_for_shape
                    and len(wrapped) >= 2
                    and fs >= 10.5
                    and len(p_txt) >= 12
                ):
                    tail = re.sub(r"[。；，、！？：,.!?;:）)】」”\"'\s]+$", "", wrapped[-1])
                    if 1 <= len(tail) <= 2 and re.search(r"[\u4e00-\u9fff]", tail):
                        orphans.append((s_idx, tail, p_txt))
                        checked_orphan_for_shape = True
            if total_est_h > eff_h * 1.04 and len(tf.text.strip()) >= 14:
                preview = tf.text.strip().replace("\n", " / ")
                overflows.append((s_idx, total_est_h, eff_h, preview))
        # Check horizontal pair centering drift (short left badge/pill vs adjacent multi-line description)
        tb_items = []
        for sh in slide.shapes:
            if sh.has_table or not sh.has_text_frame:
                continue
            txt = sh.text_frame.text.strip()
            if not txt or (sh.top.inches if sh.top is not None else 0.0) >= 7.05:
                continue
            tb_items.append((sh.left.inches, sh.top.inches, sh.width.inches, sh.height.inches, txt.replace("\n", " ")))
        for lx, ly, lw, lh, lt in tb_items:
            if lw <= 2.2 and lh <= 0.48 and len(lt) <= 12:
                lmid = ly + lh / 2.0
                for rx, ry, rw, rh, rt in tb_items:
                    if rx > lx + lw - 0.05 and (rx - (lx + lw)) < 0.45 and rw >= 2.5 and rh >= 0.45:
                        if abs(ry - ly) < 0.25:
                            rmid = ry + rh / 2.0
                            if abs(rmid - lmid) > 0.055:
                                row_drifts.append((s_idx, lmid - rmid, lt[:16], rt[:28]))
        if has_big_table:
            table_slides.append(s_idx)

    return overflows, orphans, table_slides, row_drifts


HTML_ENTITY_RX = re.compile(r"&(?:nbsp|mdash|ndash|rarr|larr|uarr|darr|amp|lt|gt|quot|apos|hellip|middot|#\d+|#x[0-9a-fA-F]+);")
RAW_SUB_SUP_RX = re.compile(r"[₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹]")
SCENARIO_RX = re.compile(r"(?:示例数据|模拟数据|预估数据|示意数据|（示例）|\(示例\))")
CJK_ASCII_COMMA_RX = re.compile(r"[\u4e00-\u9fff],[\u4e00-\u9fff]")


def _shape_solid_rgb(shape):
    """Return (r, g, b) if shape has an explicit solid RGB fill (not transparent/inherited/picture)."""
    try:
        fill = shape.fill
        if fill.type != 1:  # MSO_FILL.SOLID == 1
            return None
        clr = fill.fore_color
        if clr is None or clr.rgb is None:
            return None
        rgb = clr.rgb
        return (int(rgb[0]), int(rgb[1]), int(rgb[2]))
    except Exception:
        return None


def _run_rgb(run):
    try:
        clr = run.font.color
        if clr is None or clr.rgb is None:
            return None
        rgb = clr.rgb
        return (int(rgb[0]), int(rgb[1]), int(rgb[2]))
    except Exception:
        return None


def _rel_luminance(rgb):
    def _ch(v):
        x = v / 255.0
        return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4
    return 0.2126 * _ch(rgb[0]) + 0.7152 * _ch(rgb[1]) + 0.0722 * _ch(rgb[2])


def _contrast_ratio(c1, c2):
    l1, l2 = _rel_luminance(c1), _rel_luminance(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _is_light_neutral(rgb):
    r, g, b = rgb
    return min(r, g, b) >= 232 and (max(r, g, b) - min(r, g, b)) <= 16


def _slide_bg_rgb(slide):
    try:
        if slide.background.fill.type == 1 and slide.background.fill.fore_color.rgb is not None:
            rgb = slide.background.fill.fore_color.rgb
            return (int(rgb[0]), int(rgb[1]), int(rgb[2]))
    except Exception:
        pass
    return (255, 255, 255)


def _estimate_text_bbox(shape, measure_fn):
    """Return tight estimated rendered text bbox (tx0, ty0, tx1, ty1) in inches, or None."""
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

    if not shape.has_text_frame:
        return None
    tf = shape.text_frame
    full_txt = tf.text.strip()
    if not full_txt:
        return None
    x0 = shape.left.inches if shape.left is not None else 0.0
    y0 = shape.top.inches if shape.top is not None else 0.0
    w = shape.width.inches if shape.width is not None else 0.0
    h = shape.height.inches if shape.height is not None else 0.0
    ml = tf.margin_left.inches if tf.margin_left is not None else 0.0
    mr = tf.margin_right.inches if tf.margin_right is not None else 0.0
    mt = tf.margin_top.inches if tf.margin_top is not None else 0.0
    mb = tf.margin_bottom.inches if tf.margin_bottom is not None else 0.0
    eff_w = max(0.15, w - ml - mr)
    eff_h = max(0.12, h - mt - mb)

    max_line_w = 0.0
    total_h = 0.0
    first_align = None
    for p in tf.paragraphs:
        pt = p.text.strip()
        if not pt:
            continue
        if first_align is None:
            first_align = p.alignment
        sizes = [r.font.size.pt for r in p.runs if r.font.size and r.text.strip()]
        bolds = [bool(r.font.bold) for r in p.runs if r.text.strip()]
        fs = max(sizes) if sizes else 12.0
        bld = any(bolds)
        ls = p.line_spacing if isinstance(p.line_spacing, (int, float)) else 1.15
        wrapped = _estimate_wrapped_lines(pt, eff_w, fs, bld, measure_fn)
        for wl in wrapped:
            lw = measure_fn(wl, fs, bld) if measure_fn else sum(
                (fs / 72.0) if ord(c) > 127 else (fs / 72.0) * 0.56 for c in wl
            )
            if lw > max_line_w:
                max_line_w = lw
        total_h += len(wrapped) * (fs * ls) / 72.0

    tw = min(eff_w, max_line_w)
    th = min(eff_h, total_h)
    if first_align == PP_ALIGN.CENTER:
        tx0 = x0 + ml + (eff_w - tw) / 2.0
    elif first_align == PP_ALIGN.RIGHT:
        tx0 = x0 + ml + (eff_w - tw)
    else:
        tx0 = x0 + ml

    va = tf.vertical_anchor
    if va == MSO_ANCHOR.MIDDLE:
        ty0 = y0 + mt + max(0.0, (eff_h - th) / 2.0)
    elif va == MSO_ANCHOR.BOTTOM:
        ty0 = y0 + mt + max(0.0, eff_h - th)
    else:
        ty0 = y0 + mt
    return (tx0, ty0, tx0 + tw, ty0 + th)


def check_char_hygiene(prs):
    """
    Character & markup hygiene checks across visible shapes/tables (excluding footer y >= 7.05"):
      - [HTML_ENTITY_LEAK] (hard error): literal HTML named/numeric entities rendered on screen
      - [BOLD_HALFWIDTH_PLUS]: bold run containing ASCII '+' (renders as '✦' in LibreOffice)
      - [RAW_UNICODE_SUBSCRIPT]: bare Unicode sub/superscripts prone to missing glyphs in tables/hosts
      - [PUNCT_MIX]: mixed half-width/full-width parentheses or ASCII comma between CJK chars
      - [SCENARIO_DATA_NOTE]: reminder when '示例/模拟/预估' appears without explicit source/note
    """
    html_leaks = []
    bold_plus = []
    raw_subs = []
    punct_mix = []
    scenario_hits = []

    def _scan_tf(s_idx, tf, is_table=False):
        for p in tf.paragraphs:
            pt = p.text.strip()
            if not pt:
                continue
            for m in HTML_ENTITY_RX.finditer(pt):
                html_leaks.append((s_idx, m.group(0), pt))
            if RAW_SUB_SUP_RX.search(pt):
                raw_subs.append((s_idx, "table" if is_table else "text", pt))
            if CJK_ASCII_COMMA_RX.search(pt) or (
                ("（" in pt and ")" in pt) or ("(" in pt and "）" in pt)
            ):
                punct_mix.append((s_idx, pt))
            if SCENARIO_RX.search(pt):
                scenario_hits.append((s_idx, pt))
            for r in p.runs:
                if r.font.bold and "+" in r.text:
                    bold_plus.append((s_idx, r.text.strip(), pt))

    for s_idx, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            top_in = sh.top.inches if sh.top is not None else 0.0
            if top_in >= 7.05:
                continue
            if sh.has_text_frame:
                _scan_tf(s_idx, sh.text_frame, is_table=False)
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        _scan_tf(s_idx, cell.text_frame, is_table=True)

    return html_leaks, bold_plus, raw_subs, punct_mix, scenario_hits


def compute_typography_summary(prs):
    """Return per-slide (slide_idx, p50_pt, pct_below_12, char_count) & smallest 3 content slides."""
    rows = []
    for s_idx, slide in enumerate(prs.slides, 1):
        weighted = []
        below_12 = 0
        total = 0
        for sh in slide.shapes:
            top_in = sh.top.inches if sh.top is not None else 0.0
            if top_in >= 7.05 or top_in <= 0.65:
                continue
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        rt = re.sub(r"\s+", "", r.text)
                        if not rt or r.font.size is None:
                            continue
                        sz = r.font.size.pt
                        n = len(rt)
                        weighted.extend([sz] * n)
                        total += n
                        if sz < 12.0:
                            below_12 += n
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                rt = re.sub(r"\s+", "", r.text)
                                if not rt or r.font.size is None:
                                    continue
                                sz = r.font.size.pt
                                n = len(rt)
                                weighted.extend([sz] * n)
                                total += n
                                if sz < 12.0:
                                    below_12 += n
        if total < 30:  # skip covers/TOC/ending
            continue
        weighted.sort()
        p50 = weighted[len(weighted) // 2]
        pct = 100.0 * below_12 / total
        rows.append((s_idx, p50, pct, total))
    smallest = sorted(rows, key=lambda x: (x[1], -x[2]))[:3]
    return rows, smallest


def check_geometry_and_contrast(prs):
    """
    Geometry, contrast & visual-craft checks inspired by ppt-master visual-review / svg_quality:
      - [CONTRAST_LOW]: WCAG contrast ratio < 4.5 (body) / < 3.0 (large >= 18pt or bold >= 14pt)
      - [TEXT_OVERLAP]: two distinct visible text boxes' rendered areas collide
      - [RULE_CROSSES_TEXT]: thin horizontal/vertical rule slices through text interior
      - [DANGLING_ACCENT_BAR]: vertical left accent bar hangs noticeably past adjacent copy
      - [TOP_HEAVY_BOX]: large filled text-only card leaves ~half its bottom height empty
      - [NEAR_AXIS_SLANTED_LINE]: connector/line accidentally skewed 0.5°..8° off axis
    """
    import math
    measure_fn = _try_load_measure()
    contrast_warns = []
    overlaps = []
    rule_hits = []
    dangling_bars = []
    top_heavy = []
    slanted_lines = []

    for s_idx, slide in enumerate(prs.slides, 1):
        bg_default = _slide_bg_rgb(slide)
        filled_rects = []  # (z, x0, y0, x1, y1, rgb, w, h, shape)
        text_boxes = []    # (z, tx0, ty0, tx1, ty1, sx0, sy0, sx1, sy1, txt, shape)
        rules = []         # (z, x0, y0, x1, y1, orient)
        has_media_or_table = []  # (x0, y0, x1, y1)

        shapes = list(slide.shapes)
        for z, sh in enumerate(shapes):
            if sh.left is None or sh.top is None or sh.width is None or sh.height is None:
                continue
            x0, y0 = sh.left.inches, sh.top.inches
            w, h = sh.width.inches, sh.height.inches
            x1, y1 = x0 + w, y0 + h
            if y0 >= 7.05:
                continue

            # Track pictures / tables / charts for top-heavy exemption
            if sh.has_table or sh.has_chart or sh.shape_type in (13, 16):  # PICTURE / MEDIA
                has_media_or_table.append((x0, y0, x1, y1))

            # Connector / straight line angle check
            if sh.shape_type == 9 and max(w, h) >= 0.45:
                deg = math.degrees(math.atan2(h, max(w, 1e-6)))
                if 0.6 <= deg <= 8.0 or 82.0 <= deg <= 89.4:
                    slanted_lines.append((s_idx, deg, x0, y0, w, h))
                if h <= 0.035 and w >= 0.6:
                    rules.append((z, x0, y0, x1, y1, "h"))
                elif w <= 0.035 and h >= 0.4:
                    rules.append((z, x0, y0, x1, y1, "v"))
                continue

            rgb = _shape_solid_rgb(sh)
            if rgb is not None and w > 0.01 and h > 0.01:
                filled_rects.append((z, x0, y0, x1, y1, rgb, w, h, sh))
                if h <= 0.035 and w >= 0.6 and not _is_light_neutral(rgb):
                    rules.append((z, x0, y0, x1, y1, "h"))
                elif w <= 0.035 and h >= 0.4 and not _is_light_neutral(rgb):
                    rules.append((z, x0, y0, x1, y1, "v"))

            if sh.has_text_frame and sh.text_frame.text.strip():
                tb = _estimate_text_bbox(sh, measure_fn)
                if tb is not None:
                    text_boxes.append((z, tb[0], tb[1], tb[2], tb[3], x0, y0, x1, y1, sh.text_frame.text.strip(), sh))

        # 1) Contrast check against topmost filled shape strictly behind text center
        for z_t, tx0, ty0, tx1, ty1, sx0, sy0, sx1, sy1, txt, sh in text_boxes:
            cx, cy = (tx0 + tx1) / 2.0, (ty0 + ty1) / 2.0
            bg_rgb = bg_default
            for z_r, rx0, ry0, rx1, ry1, rgb, rw, rh, rsh in filled_rects:
                if z_r <= z_t and rx0 <= cx <= rx1 and ry0 <= cy <= ry1:
                    bg_rgb = rgb
            # If the shape itself has a solid fill, use its own fill as background
            own_rgb = _shape_solid_rgb(sh)
            if own_rgb is not None:
                bg_rgb = own_rgb
            # Skip white-on-red header tab zone (y < 0.62 and x < 1.80) which comes from master layout
            if sy0 < 0.62 and sx0 < 1.80 and bg_rgb == (255, 255, 255):
                continue
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    rt = r.text.strip()
                    if not rt:
                        continue
                    fg = _run_rgb(r)
                    if fg is None or fg == bg_rgb:
                        continue
                    sz = r.font.size.pt if r.font.size else 12.0
                    is_large = (sz >= 18.0) or (sz >= 14.0 and bool(r.font.bold))
                    thresh = 3.0 if is_large else 4.5
                    cr = _contrast_ratio(fg, bg_rgb)
                    # Honor official HeXin brand orange token (217, 107, 39) on white/tint when >= 3.2:1
                    is_brand_orange_pair = (fg == (217, 107, 39) or bg_rgb == (217, 107, 39)) and cr >= 3.2
                    if cr < thresh and not is_brand_orange_pair:
                        contrast_warns.append((s_idx, cr, fg, bg_rgb, sz, rt))
                        break  # one warning per shape paragraph suffices

        # 2) Text-vs-text overlap check (skip header tab vs title if cleanly disjoint)
        n_tb = len(text_boxes)
        for i in range(n_tb):
            zi, ax0, ay0, ax1, ay1, _, _, _, _, ta, _ = text_boxes[i]
            aa = max(1e-6, (ax1 - ax0) * (ay1 - ay0))
            for j in range(i + 1, n_tb):
                zj, bx0, by0, bx1, by1, _, _, _, _, tb, _ = text_boxes[j]
                ox = min(ax1, bx1) - max(ax0, bx0)
                oy = min(ay1, by1) - max(ay0, by0)
                if ox >= 0.06 and oy >= 0.06:
                    oa = ox * oy
                    ba = max(1e-6, (bx1 - bx0) * (by1 - by0))
                    if oa / min(aa, ba) >= 0.14:
                        overlaps.append((s_idx, ta.replace("\n", " "), tb.replace("\n", " "), ox, oy))

        # 3) Rule crosses text interior (skip rules drawn *behind* solid-filled badges/pills)
        for z_l, lx0, ly0, lx1, ly1, orient in rules:
            for z_t, tx0, ty0, tx1, ty1, _, _, _, _, txt, sh in text_boxes:
                if orient == "h":
                    ly = (ly0 + ly1) / 2.0
                    if (ty0 + 0.025) < ly < (ty1 - 0.025) and min(lx1, tx1) - max(lx0, tx0) >= 0.25:
                        if z_l > z_t or _shape_solid_rgb(sh) is None:
                            rule_hits.append((s_idx, "h", txt.replace("\n", " / ")))
                else:
                    lx = (lx0 + lx1) / 2.0
                    if (tx0 + 0.025) < lx < (tx1 - 0.025) and min(ly1, ty1) - max(ly0, ty0) >= 0.18:
                        if z_l > z_t or _shape_solid_rgb(sh) is None:
                            rule_hits.append((s_idx, "v", txt.replace("\n", " / ")))

        # 4) Dangling vertical accent bar
        for z_r, rx0, ry0, rx1, ry1, rgb, rw, rh, _ in filled_rects:
            if not (0.02 <= rw <= 0.10 and rh >= 0.45 and not _is_light_neutral(rgb)):
                continue
            adj = [
                t for t in text_boxes
                if -0.02 <= (t[1] - rx1) <= 0.40 and min(t[4], ry1) - max(t[2], ry0) > 0.05
            ]
            if not adj:
                continue
            t_bot = max(t[4] for t in adj)
            t_top = min(t[2] for t in adj)
            t_h = max(0.05, t_bot - t_top)
            if (ry1 - t_bot) >= 0.35 and rh > t_h * 1.55:
                dangling_bars.append((s_idx, rh, t_h, ry1 - t_bot))

        # 5) Top-heavy large text-only card
        for z_r, rx0, ry0, rx1, ry1, rgb, rw, rh, _ in filled_rects:
            if rw < 2.2 or rh < 1.3 or (rw >= 12.8 and rh >= 6.8):
                continue
            # Skip if card contains any image/table/chart
            if any(
                mx0 >= rx0 - 0.05 and mx1 <= rx1 + 0.05 and my0 >= ry0 - 0.05 and my1 <= ry1 + 0.05
                for mx0, my0, mx1, my1 in has_media_or_table
            ):
                continue
            inside = [
                t for t in text_boxes
                if t[0] > z_r and rx0 <= (t[1] + t[3]) / 2.0 <= rx1 and ry0 <= (t[2] + t[4]) / 2.0 <= ry1
            ]
            if not inside:
                continue
            max_bot = max(t[4] for t in inside)
            fill_ratio = (max_bot - ry0) / rh
            # Flag only clearly empty lower half (> 48% dead bottom)
            if fill_ratio < 0.52 and (ry1 - max_bot) >= 0.72:
                sample = inside[0][9].replace("\n", " / ")
                top_heavy.append((s_idx, fill_ratio, ry1 - max_bot, sample))

    return contrast_warns, overlaps, rule_hits, dangling_bars, top_heavy, slanted_lines


def check_visual_richness(prs):
    """
    Anti-laziness / anti-Word-dump checks (ensures even lightweight models actually use
    ccs-hexin-ppt's charts, encapsulated cards, icons, and vector diagrams):
      - [DECK_ZERO_VISUAL_ASSETS]: >= 6 body slides with zero charts, zero icons/pics, zero cards,
        or >= 10 body slides with zero charts AND zero icons/pics (HARD FAIL).
      - [WORD_DUMP_STREAK]: consecutive >= 3 plain-text/table-only body slides (HARD FAIL at >= 4).
      - [TABLE_MISSING_UNIT]: numeric table (>= 3 values >= 10) missing unit (万元/元/%/人...) on slide.
      - [CORE_JUDGMENT_OVERUSE]: same boilerplate kicker '核心判断' repeated >= 4 slides.
    """
    body_indices = []
    plain_flags = []   # (s_idx, is_plain)
    total_charts = 0
    total_pics_icons = 0
    total_cards = 0
    total_diagrams = 0
    table_missing_unit = []
    core_judgment_slides = []
    unit_re = re.compile(r"(万元|亿元|千元|美元|人民币|单位\s*[：:]|%|％|人日|人次|万千瓦|GB|TB|MB|kWh|MW|（元）|\(元\)|（人）|\(人\)|（万）|\(万\)|（项）|\(项\)|（个）|\(个\))")

    for s_idx, slide in enumerate(prs.slides, 1):
        # Skip cover, closing, and pure TOC/divider slides
        all_txts = [
            sh.text_frame.text.strip()
            for sh in slide.shapes
            if sh.has_text_frame and sh.text_frame.text.strip()
        ]
        joined = " ".join(all_txts)
        is_toc = ("第一部分" in joined and "第二部分" in joined) or (
            any(t == "目录" for t in all_txts) and len(all_txts) <= 12
        )
        is_cover_or_end = (s_idx == 1) or (s_idx == len(prs.slides) and len(joined) <= 80)
        if is_toc or is_cover_or_end:
            continue

        body_indices.append(s_idx)
        has_chart = False
        has_pic = False
        has_card = False
        has_diagram = False

        if re.search(r"(?:核心判断|一句话总结|本页结论)", joined):
            core_judgment_slides.append(s_idx)

        for sh in slide.shapes:
            if sh.left is None or sh.top is None or sh.width is None or sh.height is None:
                continue
            w, h = sh.width.inches, sh.height.inches
            y0 = sh.top.inches
            if y0 >= 7.05 or (y0 < 0.72 and w < 2.2):
                continue

            if sh.has_chart:
                has_chart = True
                total_charts += 1
            elif sh.shape_type in (13, 16):  # PICTURE / MEDIA (includes rendered Tabler PNG icons)
                has_pic = True
                total_pics_icons += 1
            elif sh.has_table:
                tbl = sh.table
                num_hits = 0
                hdr_txt = " ".join(c.text.strip() for c in tbl.rows[0].cells) if tbl.rows else ""
                for ri, row in enumerate(tbl.rows):
                    if ri == 0:
                        continue
                    for c in row.cells:
                        ct = c.text.strip().replace(",", "")
                        m = re.match(r"^-?\d+(?:\.\d+)?$", ct)
                        if m and abs(float(m.group(0))) >= 10.0:
                            num_hits += 1
                if num_hits >= 3 and not unit_re.search(hdr_txt) and not unit_re.search(joined):
                    table_missing_unit.append(s_idx)
            else:
                # Non-trivial filled card container or diagram AutoShape
                rgb = _shape_solid_rgb(sh)
                if rgb is not None and w >= 1.6 and h >= 0.85 and not (w >= 12.5 and h >= 6.5):
                    # Ignore faint full-row table zebra stripes / white backdrop
                    if not _is_light_neutral(rgb) or (sh.line and sh.line.fill and sh.line.fill.type is not None):
                        has_card = True
                        total_cards += 1
                # Distinct geometric shapes (ovals, chevrons, pentagons, hexagons, etc.; st=1 is AutoShape)
                if sh.shape_type == 1 and getattr(sh, "auto_shape_type", None) is not None:
                    ast_name = str(sh.auto_shape_type)
                    if "RECTANGLE" not in ast_name and min(w, h) >= 0.18:
                        has_diagram = True
                        total_diagrams += 1

        is_plain = not (has_chart or has_pic or has_card or has_diagram)
        plain_flags.append((s_idx, is_plain))

    # Find consecutive plain-text/table-only streaks
    streaks = []
    cur = []
    for s_idx, is_plain in plain_flags:
        if is_plain:
            cur.append(s_idx)
        else:
            if len(cur) >= 3:
                streaks.append(cur)
            cur = []
    if len(cur) >= 3:
        streaks.append(cur)

    hard_errors = []
    warns = []
    n_body = len(body_indices)
    if n_body >= 6 and (total_charts + total_pics_icons + total_cards + total_diagrams) == 0:
        hard_errors.append(
            f"[DECK_ZERO_VISUAL_ASSETS] {n_body} content slides contain 0 charts, 0 icons/images, 0 cards, and 0 diagrams (pure Word-dump deck)."
        )
    elif n_body >= 10 and total_charts == 0 and total_pics_icons == 0:
        hard_errors.append(
            f"[DECK_ZERO_VISUAL_ASSETS] {n_body} content slides contain 0 native charts and 0 icons/images. Add charts, Tabler icons, or real visuals."
        )

    for st in streaks:
        rng = f"P{st[0]:02d}–P{st[-1]:02d} ({len(st)} slides)"
        msg = f"[WORD_DUMP_STREAK] {rng}: consecutive plain-text/table-only slides without charts, cards, icons, or diagrams."
        if len(st) >= 4:
            hard_errors.append(msg)
        else:
            warns.append(msg)

    for s_idx in sorted(set(table_missing_unit)):
        warns.append(f"[TABLE_MISSING_UNIT] Slide {s_idx:02d}: numeric table missing unit label (e.g. 万元 / % / 人) in header or page.")

    if len(core_judgment_slides) >= 4:
        sl = ", ".join(f"P{x:02d}" for x in core_judgment_slides)
        warns.append(f"[CORE_JUDGMENT_OVERUSE] Boilerplate kicker '核心判断/本页结论' repeated on {len(core_judgment_slides)} slides ({sl}); vary takeaways or remove restatements.")

    stats = (n_body, total_charts, total_pics_icons, total_cards, total_diagrams)
    return hard_errors, warns, stats


def audit_pptx(pptx_path, dump_all=False, max_chars_warn=750, overview_budget=520):
    prs = Presentation(pptx_path)
    violations = []
    density_warnings = []
    slide_records = []

    print(f"Auditing PPTX ({len(prs.slides)} slides): {pptx_path}")
    print("-" * 72)

    for s_idx, slide in enumerate(prs.slides, 1):
        lines = extract_slide_texts(slide)
        filtered = [x for x in lines if not is_boilerplate(x)]
        total_chars = sum(len(x) for x in filtered)
        title = find_slide_title(lines)
        slide_records.append((s_idx, title, total_chars, filtered))

        if total_chars > max_chars_warn:
            density_warnings.append((s_idx, total_chars))

        if dump_all:
            print(f"[Slide {s_idx:02d}] ({total_chars} chars)")
            for line in filtered:
                print(f"    {line}")

        for cat, cat_desc, patterns in RULES:
            for pat in patterns:
                rx = re.compile(pat)
                for line in lines:
                    for m in rx.finditer(line):
                        violations.append((s_idx, cat, cat_desc, m.group(0), line))

    if density_warnings:
        print("\n[DENSITY_WARN] Slides exceeding recommended on-screen character budget:")
        for s_idx, cnt in density_warnings:
            print(f"  - Slide {s_idx:02d}: {cnt} chars (threshold > {max_chars_warn})")

    overview_bloats, repeated_phrases = check_deck_cohesion(slide_records, overview_budget=overview_budget)
    cohesion_count = len(overview_bloats) + len(repeated_phrases)
    if cohesion_count > 0:
        print("\n[DECK_COHESION_WARN] Cross-slide repetition or overview/closing bloat:")
        for s_idx, title, cnt in overview_bloats:
            short_t = title if len(title) <= 36 else title[:33] + "..."
            print(f"  - [OVERVIEW_BLOAT] Slide {s_idx:02d} ({short_t}): {cnt} chars (target <= {overview_budget})")
        for phrase, sset in repeated_phrases:
            slides_str = ", ".join(f"P{x:02d}" for x in sorted(sset))
            print(f"  - [REPEAT x{len(sset)}] ({slides_str}) -> 「{phrase}」")

    same_slide_repeats = check_same_slide_repeats(slide_records)
    if same_slide_repeats:
        print("\n[SAME_SLIDE_REPEAT] Same key metric/amount repeated >=3 times on one slide:")
        for s_idx, tok, cnt in same_slide_repeats:
            print(f"  - Slide {s_idx:02d}: 「{tok}」 x{cnt} (consider keeping a single anchor)")

    lead_issues, micro_issues, body_small_issues = check_typography(prs)
    if lead_issues or micro_issues or body_small_issues:
        print("\n[FONT_AUDIT] Typography & readability check (lead >= 16pt, body >= 12pt, zero < 9pt):")
        for s_idx, sz, txt in lead_issues:
            preview = txt if len(txt) <= 50 else txt[:47] + "..."
            print(f"  - [LEAD_TOO_SMALL] Slide {s_idx:02d}: {sz:.1f}pt (< 16pt) -> {preview}")
        for s_idx, sz, txt in micro_issues:
            preview = txt if len(txt) <= 50 else txt[:47] + "..."
            print(f"  - [MICRO_FONT] Slide {s_idx:02d}: {sz:.1f}pt (< 9pt) -> {preview}")
        for s_idx, sz, txt in body_small_issues:
            preview = txt if len(txt) <= 50 else txt[:47] + "..."
            print(f"  - [BODY_FONT_SMALL] Slide {s_idx:02d}: {sz:.1f}pt (< 12pt) -> {preview}")

    overflows, orphans, table_slides, row_drifts = check_layout_and_structure(prs)
    if overflows or orphans or row_drifts or len(table_slides) >= 3:
        print("\n[LAYOUT_WARN] Pre-render geometry & structure advisories:")
        for s_idx, est_h, box_h, txt in overflows:
            preview = txt if len(txt) <= 46 else txt[:43] + "..."
            print(f"  - [TEXT_OVERFLOW_EST] Slide {s_idx:02d}: est {est_h:.2f}\" > box {box_h:.2f}\" -> {preview}")
        for s_idx, tail, txt in orphans:
            preview = txt if len(txt) <= 46 else txt[:43] + "..."
            print(f"  - [CJK_ORPHAN_WRAP] Slide {s_idx:02d}: tail「{tail}」 -> {preview}")
        for s_idx, drift, lt, rt in row_drifts:
            print(f"  - [ROW_CENTER_DRIFT] Slide {s_idx:02d}: drift {drift:+.2f}\" [{lt}] vs [{rt}...]")
        if len(table_slides) >= 3:
            ts = ", ".join(f"P{x:02d}" for x in table_slides)
            print(f"  - [DECK_TABLE_OVERUSE] {len(table_slides)} large-table slides ({ts}); consider swapping some for charts/diagrams.")

    html_leaks, bold_plus, raw_subs, punct_mix, scenario_hits = check_char_hygiene(prs)
    if html_leaks or bold_plus or raw_subs or punct_mix or scenario_hits:
        print("\n[CHAR_HYGIENE] Character, symbol & markup checks:")
        for s_idx, tok, txt in html_leaks:
            print(f"  - [HTML_ENTITY_LEAK] Slide {s_idx:02d}: '{tok}' -> {txt[:46]}")
        for s_idx, rt, txt in bold_plus[:12]:
            print(f"  - [BOLD_HALFWIDTH_PLUS] Slide {s_idx:02d}: '{rt}' (use full-width '＋' to avoid ✦ in LibreOffice)")
        for s_idx, kind, txt in raw_subs[:8]:
            print(f"  - [RAW_UNICODE_SUBSCRIPT] Slide {s_idx:02d} ({kind}): -> {txt[:46]}")
        for s_idx, txt in punct_mix[:8]:
            print(f"  - [PUNCT_MIX] Slide {s_idx:02d}: mixed CJK/ASCII punctuation -> {txt[:46]}")
        for s_idx, txt in scenario_hits[:6]:
            print(f"  - [SCENARIO_DATA_NOTE] Slide {s_idx:02d}: verify caliber/source note -> {txt[:46]}")

    typo_rows, smallest_slides = compute_typography_summary(prs)
    if smallest_slides and any(r[2] >= 10.0 for r in typo_rows):
        sm_txt = ", ".join(f"P{s:02d}(p50={p50:.1f}pt, <12pt:{pct:.0f}%)" for s, p50, pct, _ in smallest_slides)
        print(f"\n[TYPO_SUMMARY] Smallest content slides: {sm_txt}")

    contrast_warns, overlaps, rule_hits, dangling_bars, top_heavy, slanted_lines = check_geometry_and_contrast(prs)
    qa_count = len(contrast_warns) + len(overlaps) + len(rule_hits) + len(dangling_bars) + len(top_heavy) + len(slanted_lines)
    if qa_count > 0:
        print("\n[QA_ADVISORY] Visual-review inspired checks (contrast, collision, alignment):")
        for s_idx, cr, fg, bg, sz, rt in contrast_warns[:10]:
            print(f"  - [CONTRAST_LOW] Slide {s_idx:02d}: {cr:.2f}:1 ({sz:.1f}pt fg={fg} bg={bg}) -> {rt[:30]}")
        for s_idx, ta, tb, ox, oy in overlaps[:8]:
            print(f"  - [TEXT_OVERLAP] Slide {s_idx:02d}: ({ox:.2f}\"x{oy:.2f}\") 「{ta[:16]}」 ↔ 「{tb[:16]}」")
        for s_idx, orient, txt in rule_hits[:8]:
            print(f"  - [RULE_CROSSES_TEXT] Slide {s_idx:02d} ({orient}): -> {txt[:42]}")
        for s_idx, rh, th, tail in dangling_bars[:8]:
            print(f"  - [DANGLING_ACCENT_BAR] Slide {s_idx:02d}: bar {rh:.2f}\" vs text {th:.2f}\" (tail {tail:.2f}\")")
        for s_idx, fr, dead, txt in top_heavy[:8]:
            print(f"  - [TOP_HEAVY_BOX] Slide {s_idx:02d}: fill {fr*100:.0f}% (dead bottom {dead:.2f}\") -> {txt[:34]}")
        for s_idx, deg, x0, y0, w, h in slanted_lines[:6]:
            print(f"  - [NEAR_AXIS_SLANTED_LINE] Slide {s_idx:02d}: {deg:.1f}° at ({x0:.2f},{y0:.2f}) size ({w:.2f}x{h:.2f})")

    visual_hard, visual_warns, visual_stats = check_visual_richness(prs)
    nb, n_ch, n_pi, n_cd, n_dg = visual_stats
    print(f"\n[VISUAL_RICHNESS] {nb} body slides | charts={n_ch}, pics/icons={n_pi}, cards={n_cd}, diagrams={n_dg}")
    for msg in visual_hard:
        print(f"  - [FAIL] {msg}")
    for msg in visual_warns:
        print(f"  - [WARN] {msg}")

    hard_font_errors = len(lead_issues) + len(micro_issues)
    hard_markup_errors = len(html_leaks)
    hard_visual_errors = len(visual_hard)
    soft_font_errors = len(body_small_issues)

    if violations or hard_font_errors > 0 or hard_markup_errors > 0 or hard_visual_errors > 0:
        if violations:
            print(f"\n[FAIL] Found {len(violations)} formal-deck text violation(s):")
            for s_idx, cat, cat_desc, matched, line in violations:
                preview = line if len(line) <= 72 else line[:69] + "..."
                print(f"  - Slide {s_idx:02d} [{cat}] matched '{matched}' -> {preview}")
        if hard_font_errors > 0:
            print(f"\n[FAIL] Found {hard_font_errors} hard typography violation(s) ([LEAD_TOO_SMALL] / [MICRO_FONT]).")
        if hard_markup_errors > 0:
            print(f"\n[FAIL] Found {hard_markup_errors} raw HTML entity leak(s) ([HTML_ENTITY_LEAK]).")
        if hard_visual_errors > 0:
            print(f"\n[FAIL] Found {hard_visual_errors} visual-richness failure(s) (anti-Word-dump gate).")
        return len(violations) + hard_font_errors + hard_markup_errors + hard_visual_errors, cohesion_count, soft_font_errors, qa_count

    print("\n[PASS] Zero meta-leakage, dialog residue, planner self-explanation, WIP, HTML leaks, or hard typography violations found.")
    return 0, cohesion_count, soft_font_errors, qa_count


def main():
    parser = argparse.ArgumentParser(description="Audit formal PPTX slides for meta-leakage, bloat, typography, contrast & geometry.")
    parser.add_argument("pptx_path", help="Path to the .pptx file to audit")
    parser.add_argument("--warn-only", action="store_true", help="Always exit 0 even when violations exist")
    parser.add_argument("--strict-cohesion", action="store_true", help="Exit non-zero if [DECK_COHESION_WARN] items are found")
    parser.add_argument("--strict-font", action="store_true", help="Exit non-zero if [BODY_FONT_SMALL] items are found")
    parser.add_argument("--strict-qa", action="store_true", help="Exit non-zero if [QA_ADVISORY] items are found")
    parser.add_argument("--dump-all", action="store_true", help="Print all extracted on-screen slide text")
    args = parser.parse_args()

    count, cohesion_count, soft_font_errors, qa_count = audit_pptx(args.pptx_path, dump_all=args.dump_all)
    if not args.warn_only and (
        count > 0
        or (args.strict_cohesion and cohesion_count > 0)
        or (args.strict_font and soft_font_errors > 0)
        or (args.strict_qa and qa_count > 0)
    ):
        sys.exit(1)
    sys.exit(0)


if __name__ == "__main__":
    main()
