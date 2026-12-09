# -*- coding: utf-8 -*-
"""符号格式体检：按“正文 / 表格 / 表注图注 / 图题表题 / 公式”五类上下文，
列出每个符号当前是斜体还是正体，并给出三级别告警：

  E1 斜体 run 里混入汉字或中文标点（必改）
  E2 单位/缩写/函数名被设成斜体（必改）
  E3 疑似量符号却是正体（提示，供人工确认）

用法：python symbol_audit.py 成稿.docx [-o 报告.md]
"""
import argparse
import io
import re
import sys
from collections import Counter

import docx

GREEK = "\u0391-\u03c9\u03d1\u03d5\u03f5"
CJK = "\u4e00-\u9fa5"
SYM = re.compile(r"[%s]+′?|[A-Za-z]\d?|[A-Za-z]" % GREEK)
WORD = re.compile(r"^[A-Za-z]{2,}$")


def context(p, text):
    name = p.style.name or ""
    if name == "图表题":
        return "图题/表题"
    if name == "图表注":
        return "表注/图注"
    if "\t" in text and re.search(r"\(\d+-\d+[a-z]?\)\s*$", text):
        return "公式"
    return "正文"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("-o", "--out", default=None)
    a = ap.parse_args()

    d = docx.Document(a.docx)
    stat = {k: Counter() for k in ("正文", "表格", "表注/图注", "图题/表题", "公式")}
    E1, E2, E3 = [], [], []

    def scan(p, ctx):
        for r in p.runs:
            t = r.text
            if not t.strip():
                continue
            s = t.strip()
            ital = bool(r.font.italic)
            if ital and re.search(r"[%s，。、：；（）]" % CJK, s):
                E1.append((ctx, s[:16]))
            if ital and WORD.fullmatch(s):
                E2.append((ctx, s))
            if len(s) <= 6 and SYM.fullmatch(s):
                stat[ctx][(s, "斜" if ital else "正")] += 1
                if not ital and re.fullmatch(r"[%s]" % GREEK, s):
                    E3.append((ctx, s))

    for p in d.paragraphs:
        scan(p, context(p, p.text))
    for tb in d.tables:
        for row in tb.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    scan(p, "表格")

    lines = ["# 符号格式体检", "", "文件：`%s`" % a.docx, "",
             "| 上下文 | 斜体符号（前 12） | 正体符号（前 12） |", "|---|---|---|"]
    for k, cnt in stat.items():
        it = ", ".join("%s%s" % (w, v) for (w, s), v in cnt.most_common(30) if s == "斜")
        up = ", ".join("%s%s" % (w, v) for (w, s), v in cnt.most_common(30) if s == "正")
        lines.append("| %s | %s | %s |" % (k, it or "—", up or "—"))
    lines += ["", "## 告警", "",
              "- E1 斜体混入汉字：%d 处" % len(E1),
              "- E2 单位/缩写被斜体：%d 处" % len(E2),
              "- E3 希腊字母正体（可能该斜）：%d 处" % len(E3)]
    for tag, arr in (("E1", E1), ("E2", E2), ("E3", E3)):
        if arr:
            lines.append("- %s 样例：%s" % (tag, arr[:6]))
    text = "\n".join(lines) + "\n"
    print(text)
    if a.out:
        io.open(a.out, "w", encoding="utf-8").write(text)
    return 0 if not (E1 or E2) else 1


if __name__ == "__main__":
    sys.exit(main())
