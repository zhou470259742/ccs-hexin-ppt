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

    hard_font_errors = len(lead_issues) + len(micro_issues)
    soft_font_errors = len(body_small_issues)

    if violations or hard_font_errors > 0:
        if violations:
            print(f"\n[FAIL] Found {len(violations)} formal-deck text violation(s):")
            for s_idx, cat, cat_desc, matched, line in violations:
                preview = line if len(line) <= 72 else line[:69] + "..."
                print(f"  - Slide {s_idx:02d} [{cat}] matched '{matched}' -> {preview}")
        if hard_font_errors > 0:
            print(f"\n[FAIL] Found {hard_font_errors} hard typography violation(s) ([LEAD_TOO_SMALL] / [MICRO_FONT]).")
        return len(violations) + hard_font_errors, cohesion_count, soft_font_errors

    print("\n[PASS] Zero meta-leakage, dialog residue, planner self-explanation, WIP, or hard typography violations found.")
    return 0, cohesion_count, soft_font_errors


def main():
    parser = argparse.ArgumentParser(description="Audit formal PPTX slides for meta-leakage, bloat, typography & cross-slide repetition.")
    parser.add_argument("pptx_path", help="Path to the .pptx file to audit")
    parser.add_argument("--warn-only", action="store_true", help="Always exit 0 even when violations exist")
    parser.add_argument("--strict-cohesion", action="store_true", help="Exit non-zero if [DECK_COHESION_WARN] items are found")
    parser.add_argument("--strict-font", action="store_true", help="Exit non-zero if [BODY_FONT_SMALL] items are found")
    parser.add_argument("--dump-all", action="store_true", help="Print all extracted on-screen slide text")
    args = parser.parse_args()

    count, cohesion_count, soft_font_errors = audit_pptx(args.pptx_path, dump_all=args.dump_all)
    if not args.warn_only and (
        count > 0
        or (args.strict_cohesion and cohesion_count > 0)
        or (args.strict_font and soft_font_errors > 0)
    ):
        sys.exit(1)
    sys.exit(0)


if __name__ == "__main__":
    main()
