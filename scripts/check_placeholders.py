# -*- coding: utf-8 -*-
"""占位符体检：扫出所有 `【待补：××】`，按章节归类、统计数量。

用法：
    python check_placeholders.py 终稿.docx [-o 报告.md]
    python check_placeholders.py 初稿.md

返回码：0 无占位符（可交付）；1 仍有占位符（不可交稿）。
"""
import io
import os
import re
import sys

PH = re.compile(r"【待补[：:][^】]*】")
HEAD = re.compile(r"^(第[一二三四五六七八九十]+章|\d+(\.\d+)*\s)")


def load(path):
    if path.lower().endswith(".docx"):
        import docx
        d = docx.Document(path)
        return [p.text for p in d.paragraphs]
    return io.open(path, encoding="utf-8").read().split("\n")


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    path = sys.argv[1]
    out = sys.argv[3] if len(sys.argv) > 3 and sys.argv[2] == "-o" else \
        os.path.splitext(path)[0] + "_占位符清单.md"

    lines = load(path)
    cur = "（前置/其他）"
    groups = {}
    total = 0
    for line in lines:
        t = line.strip()
        if not t:
            continue
        if HEAD.match(t) and len(t) < 40:
            cur = t[:30]
        for m in PH.finditer(t):
            total += 1
            groups.setdefault(cur, []).append((m.group(0), t[:60]))

    rep = ["# 占位符清单", "",
           "对象：`%s`｜未填占位符 **%d** 处" % (os.path.basename(path), total), ""]
    if total:
        rep.append("> 交付前必须清零：逐条填数或改为“待作者确认”，不得带着占位符送审。")
        rep.append("")
        for sec, items in groups.items():
            rep.append("## %s（%d 处）" % (sec, len(items)))
            rep.append("")
            for ph, ctx in items:
                rep.append("- `%s` ｜ …%s…" % (ph, ctx))
            rep.append("")
    else:
        rep.append("✅ 未发现占位符。")
    io.open(out, "w", encoding="utf-8").write("\n".join(rep))
    print("报告：%s" % out)
    print("占位符 %d 处，分布在 %d 个小节" % (total, len(groups)))
    return 0 if total == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
