# -*- coding: utf-8 -*-
"""文献语种比例体检：中文/外文条数与比例，目标 6:4（中文 40%~60%）。

用法：python refs_ratio.py refs_final.md [-o 报告.md]
判定：中文条数 / 总条数 落在 [0.4, 0.6] 为通过；<0.4 报“中文不足”，>0.6 报“外文不足”。
"""
import io
import re
import sys

CJK = re.compile(r"[\u4e00-\u9fa5]")
ENTRY = re.compile(r"^\[(\d+)\]\s*(.+)$")


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    path = sys.argv[1]
    out = sys.argv[3] if len(sys.argv) > 3 and sys.argv[2] == "-o" else None

    items = []
    for line in io.open(path, encoding="utf-8"):
        m = ENTRY.match(line.strip())
        if m:
            items.append((int(m.group(1)), m.group(2)))

    zh = [x for x in items if CJK.search(x[1])]
    en = [x for x in items if not CJK.search(x[1])]
    total = len(items) or 1
    ratio = len(zh) / float(total)

    # 中文条目里的低水平期刊筛查（可自行扩充）
    LOW = ("职业技术学院", "高职", "学报（自然科学版）", "科技信息", "中国科技信息")
    low = [x for x in zh if any(k in x[1] for k in LOW)]

    lines = ["# 文献语种比体检", "",
             "文件：`%s`" % path, "",
             "| 项 | 数量 | 占比 |", "|---|---|---|",
             "| 中文文献 | %d | %.1f%% |" % (len(zh), 100.0 * len(zh) / total),
             "| 外文文献 | %d | %.1f%% |" % (len(en), 100.0 * len(en) / total),
             "| 合计 | %d | 100%% |" % len(items), ""]
    if 0.4 <= ratio <= 0.6:
        lines.append("**结论：通过**（中文 %.1f%%，落在 40%%~60%% 区间）" % (100 * ratio))
    elif ratio < 0.4:
        lines.append("**结论：不通过**——中文仅 %.1f%%，需补 %d 条中文文献才到 40%%"
                     % (100 * ratio, int(0.4 * len(items) / 0.6) - len(zh)))
    else:
        lines.append("**结论：不通过**——中文 %.1f%% 偏高，需补外文或删中文" % (100 * ratio))
    if low:
        lines.append("")
        lines.append("低水平期刊疑似条目（需换）：")
        for n, t in low[:10]:
            lines.append("- [%d] %s" % (n, t[:60]))

    text = "\n".join(lines) + "\n"
    print(text)
    if out:
        io.open(out, "w", encoding="utf-8").write(text)
    return 0 if 0.4 <= ratio <= 0.6 else 1


if __name__ == "__main__":
    sys.exit(main())
