# -*- coding: utf-8 -*-
"""润色体检：AI 指纹词、分号密度、引号数量、链式并列、名词化堆砌、长句。

用法：
    python polish_lint.py 文件.docx -o 润色体检.md

输出：按“问题类型 → 段落定位 → 原文摘录 → 建议”列出的清单，供逐条改写。
"""
import argparse
import io
import os
import re
import sys

import docx

AI = {
    "首先/其次/最后": r"首先[，,]|其次[，,]|再次[，,]|最后[，,]",
    "此外/与此同时": r"此外[，,]|与此同时[，,]",
    "综上所述/由此可见": r"综上所述|由此可见|不难看出|显而易见|众所周知",
    "值得注意的是": r"值得注意的是",
    "随着……不断发展": r"随着[^。]{0,40}(不断|持续)(发展|推进|深入)",
    "进行了……分析": r"进行了[^。]{0,12}(分析|研究|探讨|计算|模拟)",
    "链式并列": r"不仅[^。]{0,30}而且[^。]{0,30}还|既[^。]{0,20}又[^。]{0,20}还",
    "过渡壳": r"这一[^。]{0,10}(构想|方案|思路|结构)[^。]{0,8}(依据|来源|出发)|首先来自|这一环节",
    "空转判断": r"为[^。]{0,20}提供了(途径|可能|思路|补充|参考)",
    "文言腔/拟人": r"须待|接手|落脚于|赋能|助力|同源",
    "第三人称自称": r"作者前期|笔者前期|本文作者前期",
}
QUOTE = r"[“”\"]"


def scan(doc):
    issues = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if not t:
            continue
        for name, pat in AI.items():
            for m in re.finditer(pat, t):
                issues.append((name, i, t[max(0, m.start() - 15):m.end() + 15]))
        if t.count("；") > 1:
            issues.append(("分号>1（%d 个）" % t.count("；"), i, t[:50]))
        q = len(re.findall(QUOTE, t))
        if q > 2:
            issues.append(("引号 %d 个" % q, i, t[:50]))
        for s in re.split(r"(?<=[。！？])", t):
            if len(s) > 90:
                issues.append(("长句 %d 字" % len(s), i, s[:50]))
    return issues


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("-o", "--out", default="润色体检.md")
    a = ap.parse_args()
    doc = docx.Document(a.docx)
    issues = scan(doc)
    from collections import Counter
    c = Counter(x[0] for x in issues)
    lines = ["# 润色体检", "", "文件：`%s`" % os.path.basename(a.docx), "",
             "| 类型 | 处数 |", "|---|---|"]
    for k, v in c.most_common():
        lines.append("| %s | %d |" % (k, v))
    lines.append("")
    lines.append("## 逐条清单")
    for name, idx, txt in issues[:200]:
        lines.append("- **[%s]** P%d：%s" % (name, idx, txt.replace("\n", " ")))
    io.open(a.out, "w", encoding="utf-8").write("\n".join(lines))
    print("润色体检：%d 处，报告 %s" % (len(issues), a.out))
    for k, v in c.most_common():
        print("  %-18s %d" % (k, v))


if __name__ == "__main__":
    main()
