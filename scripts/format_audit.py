# -*- coding: utf-8 -*-
"""格式终审：只查格式，不改内容。输出五列报告。

用法：
    python format_audit.py 终稿.docx [-o 报告.md]

覆盖：页面/页眉页码、标题与正文样式、公式编号、图表题注与编号、引用与文献对应、交叉引用有效性。
"""
import io
import os
import re
import sys

import docx
from docx.oxml.ns import qn

EQ = re.compile(r"[(（]\s*(\d+)\s*[-–]\s*(\d+)\s*([a-z]?)\s*[)）]\s*$")
FIG = re.compile(r"^图\s*(\d+)\s*[-–]\s*(\d+)")
TAB = re.compile(r"^表\s*(\d+)\s*[-–]\s*(\d+)")
CITE = re.compile(r"\[(\d+(?:\s*[-,，]\s*\d+)*)\]")
XREF = re.compile(r"(图|表)\s*(\d+)\s*[-–]\s*(\d+)|式\s*[(（](\d+)\s*[-–]\s*(\d+)[)）]")
CH = re.compile(r"^第\s*([一二三四五六七八九十]+)\s*章")
CAP_CN = re.compile(r"^(图|表)\s*\d+\s*[-–]\s*\d+")          # 中文图表题
CAP_EN = re.compile(r"^(Fig\.|Figure|Table)\s*\d+")           # 英文图表题（D11）


def is_caption(t, pat):
    """题注判定：以编号开头、不含句号、长度 <45（排除正文引用句）。"""
    if len(t) > 45 or "。" in t:
        return False
    return bool(pat.match(t))


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    path = sys.argv[1]
    out = sys.argv[3] if len(sys.argv) > 3 and sys.argv[2] == "-o" else \
        os.path.splitext(path)[0] + "_格式终审.md"

    d = docx.Document(path)
    paras = d.paragraphs
    texts = [p.text.strip() for p in paras]
    issues = []          # (页码估, 位置, 检查项, 现状, 规范值)

    # ---------- A 页面 ----------
    for i, s in enumerate(d.sections):
        w, h = s.page_width.cm, s.page_height.cm
        if abs(w - 21.0) > 0.2 or abs(h - 29.7) > 0.2:
            issues.append(("—", "第%d节" % (i + 1), "A1 纸张", "%.1f×%.1f cm" % (w, h), "A4 21×29.7"))
        mm = (round(s.top_margin.cm, 1), round(s.bottom_margin.cm, 1),
              round(s.left_margin.cm, 1), round(s.right_margin.cm, 1))
        if mm != (2.5, 2.0, 2.5, 2.0):
            issues.append(("—", "第%d节" % (i + 1), "A1 页边距", str(mm), "(2.5, 2.0, 2.5, 2.0)"))

    # ---------- B 样式 ----------
    bad_body = 0
    for p in paras:
        t = p.text.strip()
        if len(t) < 30 or p.style.name in ("Heading 1", "Heading 2", "Heading 3"):
            continue
        if t.startswith(("(", "（")) or re.match(r"^[A-Za-z].*[A-Z]$", t) and len(t) < 90:
            continue          # 分图说明 / 封面英文题目
        if (CAP_CN.match(t) and len(t) < 60 and "。" not in t) or \
                (CAP_EN.match(t) and "。" not in t):
            continue          # 图中英文题注：五号（10.5 pt），不是正文 12 pt（§22.3 D11）
        for r in p.runs:
            if not r.text.strip():
                continue
            if r.font.size and r.font.size.pt > 14:
                continue
            if r.font.size and abs(r.font.size.pt - 12) > 0.5:
                bad_body += 1
                break
    if bad_body:
        issues.append(("—", "正文", "B1 正文字号", "%d 段非 12 pt" % bad_body, "宋体小四 12 pt"))

    # ---------- C 公式编号 ----------
    eq_by_ch, dup_eq = {}, []
    for p in paras:
        for raw in p.text.split("\n"):
            m = EQ.search(raw.strip())
            if not m or "\t" not in raw:
                continue
            ch, no, suf = int(m.group(1)), int(m.group(2)), (m.group(3) or "")
            eq_by_ch.setdefault(ch, []).append((no, suf))
    for ch, pairs in eq_by_ch.items():
        nos = [n for n, _ in pairs]
        if len(pairs) != len(set(pairs)):
            dup_eq.append(ch)
        uniq = sorted(set(nos))
        exp = list(range(1, (max(uniq) if uniq else 0) + 1))
        miss = [x for x in exp if x not in uniq]
        if miss:
            issues.append(("—", "第%d章" % ch, "C1 公式编号", "缺 %s" % miss[:6], "连续编号"))
    for ch in dup_eq:
        issues.append(("—", "第%d章" % ch, "C1 公式重号", "重复", "唯一"))

    # ---------- D 图表题注 ----------
    fig_by_ch, tab_by_ch = {}, {}
    for t in texts:
        m = FIG.match(t)
        if m and is_caption(t, FIG):
            fig_by_ch.setdefault(int(m.group(1)), []).append(int(m.group(2)))
            continue
        m = TAB.match(t)
        if m and is_caption(t, TAB):
            tab_by_ch.setdefault(int(m.group(1)), []).append(int(m.group(2)))
    for kind, data in (("图", fig_by_ch), ("表", tab_by_ch)):
        for ch, nos in data.items():
            miss = [x for x in range(1, max(nos) + 1) if x not in nos]
            if miss:
                issues.append(("—", "第%d章" % ch, "D3 %s题编号" % kind, "缺 %s" % miss[:6], "连续"))
            if len(nos) != len(set(nos)):
                issues.append(("—", "第%d章" % ch, "D3 %s题重号" % kind, "重复", "唯一"))

    # ---------- D11 图表中英题 ----------
    miss_en = []
    for k, t in enumerate(texts):
        if not (FIG.match(t) or TAB.match(t)):
            continue
        if not is_caption(t, FIG) and not is_caption(t, TAB):
            continue
        nxt = texts[k + 1] if k + 1 < len(texts) else ""
        if not re.match(r"^(Fig\.|Table|Figure)", nxt):
            miss_en.append(t[:24])
    if miss_en:
        issues.append(("—", "图表题", "D11 缺英文题", "%d 处，如 %s" % (len(miss_en), "、".join(miss_en[:3])), "中英对照"))

    # ---------- E 引用与文献 ----------
    ref_start = None
    for i, t in enumerate(texts):
        if t.replace(" ", "") == "参考文献":
            ref_start = i
            break
    body_text = "\n".join(texts[:ref_start] if ref_start else texts)
    cited = set()
    for m in CITE.finditer(body_text):
        for part in re.split(r"[,，]", m.group(1)):
            part = part.strip()
            if "-" in part:
                a, b = part.split("-")
                cited.update(range(int(a), int(b) + 1))
            elif part.isdigit():
                cited.add(int(part))
    refs = []
    if ref_start:
        for t in texts[ref_start + 1:]:
            if t.replace(" ", "") in ("致谢", "致　谢") or "在学期间的研究成果" in t:
                break
            m = re.match(r"^\[(\d+)\]", t)
            if m:
                refs.append(int(m.group(1)))
    cited.discard(0)
    if refs:
        missing_ref = sorted(cited - set(refs))
        unused_ref = sorted(set(refs) - cited)
        if missing_ref:
            issues.append(("—", "正文", "E4 引用无文献", "%s" % missing_ref[:8], "一一对应"))
        if unused_ref:
            issues.append(("—", "文献表", "E4 文献未被引", "%s" % unused_ref[:8], "一一对应"))
        gaps = [x for x in range(1, max(refs) + 1) if x not in set(refs)]
        if gaps:
            issues.append(("—", "文献表", "E2 文献编号", "缺 %s" % gaps[:8], "连续"))
        if refs != sorted(refs):
            issues.append(("—", "文献表", "E3 编号顺序", "非升序", "按编号升序"))

    # ---------- F 交叉引用 ----------
    exist_fig = {(ch, no) for ch, v in fig_by_ch.items() for no in v}
    exist_tab = {(ch, no) for ch, v in tab_by_ch.items() for no in v}
    exist_eq = {(ch, no) for ch, pairs in eq_by_ch.items() for no, suf in pairs}
    dangling = []
    for t in texts:
        for m in XREF.finditer(t):
            if m.group(1):                      # 图/表
                key = (int(m.group(2)), int(m.group(3)))
                pool = exist_fig if m.group(1) == "图" else exist_tab
                if key not in pool:
                    dangling.append("%s%s-%s" % (m.group(1), m.group(2), m.group(3)))
            else:                                # 式
                key = (int(m.group(4)), int(m.group(5)))
                if key not in exist_eq:
                    dangling.append("式(%s-%s)" % (m.group(4), m.group(5)))
    if dangling:
        uniq = sorted(set(dangling))
        issues.append(("—", "正文", "F3 交叉引用悬空", "、".join(uniq[:10]), "指向存在的对象"))

    # ---------- 报告 ----------
    lines = ["# 格式终审报告", "",
             "对象：`%s`" % os.path.basename(path), "",
             "只查格式、不改内容。共 **%d** 项待处理。" % len(issues), "",
             "| 页码 | 位置 | 检查项 | 现状 | 规范值 |",
             "|---|---|---|---|---|"]
    for row in issues:
        lines.append("| %s | %s | %s | %s | %s |" % row)
    if not issues:
        lines.append("| — | — | ✅ | 未发现格式问题 | — |")
    lines += ["", "## 统计", ""]
    stat = {}
    for r in issues:
        k = r[2].split()[0]
        stat[k] = stat.get(k, 0) + 1
    for k in sorted(stat):
        lines.append("- %s：%d 项" % (k, stat[k]))
    lines += ["", "说明：页码列由渲染后人工补；机器检查覆盖 A/B/C/D/E/F 的可解析部分，"
              "字体细节、三线表、附图说明等仍需人眼抽 10 页。"]
    io.open(out, "w", encoding="utf-8").write("\n".join(lines))
    print("报告：%s" % out)
    print("问题 %d 项" % len(issues))
    for r in issues[:10]:
        print("  -", r[2], "｜", r[3])
    return 0 if not issues else 1


if __name__ == "__main__":
    sys.exit(main())
