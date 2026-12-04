#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""扫一份 .pptx，报「AI 味」的可量化信号。

用法:
    python scan.py 文件.pptx

输出仅作提示：命中的地方要自己看一遍再决定改不改。
说明书见 ../references/text-rules.md
"""
import sys, re, statistics
from pathlib import Path

try:
    from pptx import Presentation
except ImportError:
    sys.exit("缺 python-pptx：pip install python-pptx")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# ── L1：出现即改 ──────────────────────────────────────────
L1 = """值得注意的是 需要强调的是 综上所述 总而言之 由此可见 换言之 简而言之 也就是说
让我们 不难发现 显而易见 众所周知 关键在于 核心在于 本质上是 奠定了坚实基础 成效显著
这不仅 更是 大背景下 随着 深度融合 全面赋能 持续赋能 双向赋能 顶层设计 底层逻辑 方法论
组合拳 全链条 全周期 全场景 一站式 一体化 高质量发展 扎实推进 切实有效 稳步推进""".split()

# ── L2：一页最多 1 次 ─────────────────────────────────────
L2 = """赋能 助力 抓手 闭环 生态 矩阵 链路 维度 颗粒度 全方位 多层次 多维度
持续 不断 进一步 高效 精准 有力 扎实 痛点""".split()

# ── 句式 ─────────────────────────────────────────────────
PATTERNS = [
    (r"不是(.{1,20}?)，?而是", "「不是X而是Y」反转句式"),
    (r"(缺|要|靠|比|赢|输)的不是.{1,15}?[，,]\s*(是|而是)", "「不是X，是Y」变体"),
    (r"(擅长|善于).{1,15}?[，,]\s*(不擅长|不善于|不会)", "「擅长…不擅长…」对仗"),
    (r"(位置|角色|价值)在.{1,15}?(两端|两头|之间|中间)", "身体/方位比喻"),
    (r"不仅.{1,20}?而且|不仅.{1,20}?更是", "「不仅…而且」强行拔高"),
    (r"通过.{1,20}?实现", "「通过…实现」过程全无"),
    (r"以.{1,12}?为抓手", "「以…为抓手」动作不可见"),
    (r"随着.{1,20}?(不断|持续)", "「随着…不断…」时间感模糊"),
    (r"让?我们(携手|共同)", "年会台词"),
    (r"感谢聆听|恳请批评指正", "结尾双件套"),
    (r"没有(另外)?编|均为原创|数据(全部|均)真实", "自证清白"),
    (r"从.{1,10}?到.{1,10}?，从.{1,10}?到", "排比凑数"),
]

PLACEHOLDER = re.compile(r"〔[^〕]{0,40}〕|\[填[^\]]{0,40}\]|\[真实数字\]")
CN_NUM = set("一二三四五六七八九十两")

SKIP = ("PageNumber", "Line numbers")          # 页码、代码行号


def iter_parts(shape):
    """递归产出 (shape_name, text)。"""
    if shape.shape_type == 6 or shape.__class__.__name__ == "GroupShape":
        for s in shape.shapes:
            yield from iter_parts(s)
        return
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        t = shape.text_frame.text.strip()
        if t:
            yield shape.name, t
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                t = cell.text.strip()
                if t:
                    yield shape.name, t


def main(path):
    prs = Presentation(path)
    pages = []          # (no, texts_all, title, callouts, has_notes)
    for i, slide in enumerate(prs.slides, 1):
        parts, title, callouts = [], "", []
        for sh in slide.shapes:
            for name, t in iter_parts(sh):
                if name in SKIP:
                    continue
                parts.append(t)
                if name == "Title":
                    title = t.replace("\n", " ")
                if name == "Callout":
                    callouts.append(t)
        notes = slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip()
        pages.append((i, parts, title, callouts, bool(notes)))

    total = len(pages)
    print(f"\n=== {Path(path).name}  {total} 页 ===\n")
    bodies = [(no, "\n".join(ps)) for no, ps, _, _, _ in pages]

    # L1 / L2
    l1 = [(no, w) for no, body in bodies for w in L1 if w in body]
    l2 = [(no, [w for w in L2 if w in body]) for no, body in bodies
          if sum(w in body for w in L2) > 1]
    print(f"[L1 绝对禁用] {len(l1)} 处" + ("  ← 必须改" if l1 else "  ✓"))
    for no, w in l1[:12]:
        print(f"    p{no:<3} {w}")
    print(f"[L2 高频词]   同页超标 {len(l2)} 页" + ("  ← 整页重写" if l2 else "  ✓"))
    for no, ws in l2[:8]:
        print(f"    p{no:<3} {'、'.join(ws)}")

    # 句式
    pat = [(no, n, m.group(0)[:30]) for no, body in bodies
           for p, n in PATTERNS for m in re.finditer(p, body)]
    print(f"\n[句式] {len(pat)} 处" + ("  ← 逐条看" if pat else "  ✓"))
    for no, n, s in pat[:10]:
        print(f"    p{no:<3} {n}：{s}")

    # 标题：含数字 / 下判断 / 过长 / 像句子
    print("\n[标题]")
    bad = 0
    for no, _, title, _, _ in pages:
        if not title:
            continue
        issue = []
        if re.search(r"\d", title) or (set(title) & CN_NUM and re.search(r"[两三四五六七八九十]", title)):
            issue.append("含数字 → 删掉数字后还说得清吗")
        if len(re.sub(r"\s", "", title)) > 16:
            issue.append("过长")
        if re.search(r"不是|而是|不仅|其实|真正", title):
            issue.append("反转/拔高句式")
        if re.search(r"[是为].{0,12}(的两倍|的一半|的关键|的核心)|之后的变化|之后剩|说明了", title):
            issue.append("在标题里下判断 → 改成本页有什么")
        if issue:
            bad += 1
            print(f"    p{no:<3} {title}   ← {'；'.join(issue)}")
    if not bad:
        print("    ✓ 标题无数字、无反转、无判断")

    # 字数分布
    lens = [len(re.sub(r"\s", "", b)) for _, b in bodies]
    mean = statistics.mean(lens) if lens else 0
    sd = statistics.pstdev(lens) if len(lens) > 1 else 0
    cv = sd / mean if mean else 0
    lo, hi = min(lens), max(lens)
    print(f"\n[字数] 均值 {mean:.0f}  标准差 {sd:.0f}  变异系数 {cv:.2f}"
          f"  {'✓ 有起伏' if cv > 0.25 else '← 太均匀，每页一样满'}")
    print(f"    最短 p{lens.index(lo)+1}（{lo} 字）  最长 p{lens.index(hi)+1}（{hi} 字）")
    if lo > 40:
        print("    ← 没有「一句话」页：至少留一页 ≤ 20 字")
    if mean and hi < mean * 1.4:
        print("    ← 没有「讲透」页：至少一页 ≥ 均值 1.4 倍")

    # 空 callout（删了字但没删色块）
    empty = [no for no, _, _, cs, _ in pages if cs and not any(c.strip() for c in cs)]
    print(f"\n[空 callout] {len(empty)} 页" + (f"  ← p{'、p'.join(map(str, empty))} 会露出空色块" if empty else "  ✓"))

    # 备注覆盖
    n_notes = sum(1 for *_, has in pages if has)
    rate = n_notes / total if total else 0
    print(f"[备注] {n_notes}/{total} 页（{rate:.0%}）"
          + ("  ← 超过 60%，不是每页都值得说" if rate > 0.6 else "  ✓"))

    # 占位符
    ph = [(no, m) for no, body in bodies for m in PLACEHOLDER.findall(body)]
    print(f"\n[占位符] {len(ph)} 处" + ("  ← 交付前列给用户" if ph else "  ✓"))
    for no, s in ph[:10]:
        print(f"    p{no:<3} {s}")

    rows = sorted(set(no for no, _ in l1) | set(no for no, _ in l2) | set(no for no, *_ in pat))
    print("\n" + ("[需人工确认] 页 " + "、".join(map(str, rows)) if rows else "[需人工确认] 无") + "\n")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    main(sys.argv[1])
