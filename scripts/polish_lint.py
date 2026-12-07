# -*- coding: utf-8 -*-
"""润色体检：AI 味、分号密度、引号密度、链式表达、句长分布。

用法：
    python polish_lint.py 论文.docx            # 支持 docx / md / txt
    python polish_lint.py 论文.docx -o 报告.md

输出：分项统计 + 问题句清单（可直接拿去做 M12 润色）。
"""
import io
import os
import re
import sys

AI_WORDS = ["首先", "其次", "再次", "此外", "综上所述", "值得注意的是", "不难看出",
            "随着社会的不断发展", "随着经济的快速发展", "众所周知", "显而易见",
            "可以说", "在一定程度上", "具有重要的理论意义和现实意义",
            "为……提供了新的思路", "深入探讨", "进行全面分析"]
CHAIN = [r"不仅.{0,25}而且.{0,25}(还|也|同时)", r"既.{0,20}又.{0,20}还",
         r"首先.{0,40}其次.{0,40}(最后|再次)", r"一方面.{0,30}另一方面.{0,30}还"]
SENT = re.compile(r"[。！？；]")


def load(path):
    if path.lower().endswith(".docx"):
        import docx
        d = docx.Document(path)
        paras = [p.text.strip() for p in d.paragraphs if p.text.strip()]
        return "。\n".join(paras) if paras else ""
    return io.open(path, encoding="utf-8").read()


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    path = sys.argv[1]
    out = sys.argv[3] if len(sys.argv) > 3 and sys.argv[2] == "-o" else \
        os.path.splitext(path)[0] + "_润色体检.md"
    t = load(path)
    han = len(re.findall(r"[\u4e00-\u9fff]", t))

    semis = t.count("；")
    paras = [p for p in re.split(r"\n+", t) if len(p.strip()) > 20]
    para_semi = [(p.count("；"), p) for p in paras]
    heavy = sorted([x for x in para_semi if x[0] >= 2], reverse=True)[:15]

    sents = [s for s in SENT.split(t) if len(s.strip()) > 4]
    lens = [len(re.findall(r"[\u4e00-\u9fff]", s)) for s in sents]
    avg = sum(lens) / len(lens) if lens else 0
    long_s = [s for s, L in zip(sents, lens) if L > 80][:10]

    ai_hits = [(w, t.count(w)) for w in AI_WORDS if t.count(w)]
    chain_hits = []
    for pat in CHAIN:
        for m in re.finditer(pat, t):
            chain_hits.append(t[max(0, m.start() - 10):m.end() + 10].replace("\n", ""))
    quotes = t.count("“")

    lines = ["# 润色体检报告", "", "对象：`%s`｜汉字 %d｜段 %d｜句 %d"
             % (os.path.basename(path), han, len(paras), len(sents)), "",
             "## 一、指标", "",
             "| 指标 | 数值 | 参考 |", "|---|---|---|",
             "| 句均长 | %.1f 字 | 45~70 |" % avg,
             "| 分号总数 | %d | 每段 ≤1 个 |" % semis,
             "| 分号 ≥2 的段落 | %d | 应为 0 |" % len(heavy),
             "| 引号对数 | %d | 仅术语首现 |" % quotes,
             "| AI 指纹词 | %d 类 | 0 |" % len(ai_hits),
             "| 链式并列 | %d 处 | 0 |" % len(chain_hits), ""]

    lines += ["## 二、AI 指纹词", ""]
    for w, n in ai_hits:
        lines.append("- `%s` × %d" % (w, n))
    if not ai_hits:
        lines.append("- 无")

    lines += ["", "## 三、分号过密段落（改写候选）", ""]
    for n, p in heavy:
        lines.append("- [%d 个分号] %s…" % (n, p[:60].replace("\n", " ")))
    if not heavy:
        lines.append("- 无")

    lines += ["", "## 四、链式并列", ""]
    for c in chain_hits[:15]:
        lines.append("- …%s…" % c)
    if not chain_hits:
        lines.append("- 无")

    lines += ["", "## 五、超长句（>80 字，建议拆）", ""]
    for s in long_s:
        lines.append("- %s…" % s.strip()[:70])
    if not long_s:
        lines.append("- 无")

    io.open(out, "w", encoding="utf-8").write("\n".join(lines))
    print("报告：%s" % out)
    print("句均 %.1f｜分号 %d｜重分号段 %d｜AI 词 %d 类｜链式 %d｜超长句 %d"
          % (avg, semis, len(heavy), len(ai_hits), len(chain_hits), len(long_s)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
