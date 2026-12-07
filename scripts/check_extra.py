# -*- coding: utf-8 -*-
"""补充体检（不改动 check_docx.py，避免与其它会话的改动冲突）。

用法：
    python check_extra.py 论文.docx [-o 报告.md]

检查项：
  R7 连带下标：下标 run 里混进中文/标点，或长度异常（>8 字符）
  R8 封面题目、摘要标题、摘要正文、关键词行 首行缩进必须为 0
  R9 变量符号未斜体（单字母拉丁/希腊），以及单位/缩写被误设斜体
"""
import io
import os
import re
import sys

GREEK = "αβγδεζηθικλμνξοπρστυφχψωΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ"
CJK = re.compile(r"[\u4e00-\u9fff，。、；：（）“”]")
UNIT = re.compile(r"^(MPa|kN|mm|kg|GPa|με|Hz|dB|kg/m³|kg/m²|CO₂|CFRP|LUHPC|GPR|XGBoost|"
                  r"NSGA-II|AISC|GB|ISO|ASTM|EN|T6|S\d+)$")


def ind_positive(p):
    pf = p.paragraph_format
    if pf.first_line_indent and pf.first_line_indent > 0:
        return True
    ppr = p._p.pPr
    if ppr is None:
        return False
    e = ppr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ind")
    return False


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    src = sys.argv[1]
    out = sys.argv[3] if len(sys.argv) > 3 and sys.argv[2] == "-o" else \
        os.path.splitext(src)[0] + "_补充体检.md"

    import docx
    d = docx.Document(src)
    r7, r8, r9, r9b = [], [], [], []

    in_abs = False
    for p in d.paragraphs:
        t = p.text.strip()
        for r in p.runs:
            if r.font.subscript and (CJK.search(r.text) or len(r.text) > 8):
                if len(r7) < 30:
                    r7.append((p.text[:26], r.text[:16]))
            if not r.font.italic and len(t) and r.text.strip():
                s = r.text.strip()
                if len(s) == 1 and (s in GREEK or (s.isascii() and s.isalpha())):
                    if len(r9) < 40:
                        r9.append((s, p.text[:26]))
            if r.font.italic and UNIT.match(r.text.strip()):
                if len(r9b) < 20:
                    r9b.append((r.text.strip(), p.text[:24]))

        if t in ("摘　要", "摘 要", "摘要"):
            in_abs = True
            if ind_positive(p):
                r8.append(("摘要标题", t))
            continue
        if t.startswith(("关键词", "Key words", "Keywords")):
            in_abs = False
            if ind_positive(p):
                r8.append(("关键词行", t[:14]))
            continue
        if in_abs:
            if ind_positive(p):
                r8.append(("摘要正文", t[:18]))
            continue
        if p.runs and p.runs[0].font.size and p.runs[0].font.size.pt >= 16 \
                and 0 < len(t) < 60 and ind_positive(p):
            r8.append(("封面/标题大字", t[:18]))

    lines = ["# 补充体检报告", "", "对象：`%s`" % os.path.basename(src), ""]
    groups = [("R7", "连带下标（下标吞掉后文）", r7),
              ("R8", "封面/摘要缩进", r8),
              ("R9", "符号未斜体", r9),
              ("R9b", "单位/缩写被误设斜体", r9b)]
    for key, name, lst in groups:
        lines.append("## %s %s %s：%d 处" % ("✅" if not lst else "❌", key, name, len(lst)))
        for a, b in lst[:20]:
            lines.append("- %s ｜ …%s…" % (a, b))
        if not lst:
            lines.append("- 通过")
        lines.append("")
    io.open(out, "w", encoding="utf-8").write("\n".join(lines))
    print("报告：%s" % out)
    print("R7 %d｜R8 %d｜R9 %d｜R9b %d" % (len(r7), len(r8), len(r9), len(r9b)))
    return 0 if not (r7 or r8 or r9 or r9b) else 1


if __name__ == "__main__":
    sys.exit(main())
