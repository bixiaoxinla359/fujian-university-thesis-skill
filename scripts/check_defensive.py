# -*- coding: utf-8 -*-
"""防御性写作体检：找出"删了也不影响结论"的限定词。

用法：
    python check_defensive.py 论文.docx [-o 报告.md]

判定（写进报告，供人/模型逐条过）：
  删掉限定后句子仍成立 → 防御性填充，删；
  删掉后变成无依据断言 → 是证据不足，回去补证据；
  有依据的边界（"仅适用于…""在本文条件下"）→ 保留，不算命中。
"""
import io
import os
import re
import sys

SOFT = ["可能", "或许", "大概", "一定程度上", "某种程度上", "较为", "相对而言",
        "由于篇幅", "由于时间", "受条件限制", "笔者水平", "能力有限",
        "初步认为", "尝试性", "仅供参考", "有待进一步验证"]
# 误报白名单：命中这些短语时不算防御词（先剔除再扫描）
WHITE = ["尽可能", "尽可能低", "尽可能小", "尽可能大", "外推能力有限", "预测能力有限",
         "适用范围有限", "样本量有限", "计算资源有限"]

BOUND = ["仅适用于", "在本文条件下", "不适用于", "超出该范围", "限定在", "适用范围"]


def load(path):
    if path.lower().endswith(".docx"):
        import docx
        d = docx.Document(path)
        return [p.text.strip() for p in d.paragraphs if p.text.strip()]
    return [x.strip() for x in io.open(path, encoding="utf-8").read().split("\n") if x.strip()]


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    path = sys.argv[1]
    out = sys.argv[3] if len(sys.argv) > 3 and sys.argv[2] == "-o" else \
        os.path.splitext(path)[0] + "_防御性写作.md"
    paras = load(path)

    hits, bounds = [], 0
    for idx, t in enumerate(paras):
        raw = t
        for w in WHITE:
            t = t.replace(w, "＊" * len(w))
        for w in SOFT:
            if w in t:
                for m in re.finditer(re.escape(w), t):
                    ctx = raw[max(0, m.start() - 14): m.end() + 14]
                    hits.append({"i": idx, "w": w, "ctx": ctx})
        bounds += sum(t.count(b) for b in BOUND)

    lines = ["# 防御性写作体检", "",
             "对象：`%s`｜段落 %d｜疑似防御词 **%d** 处｜有依据边界 %d 处（保留）"
             % (os.path.basename(path), len(paras), len(hits), bounds), "",
             "判定：删掉限定后句子仍成立 → 删；删掉后成无依据断言 → 回去补证据。", ""]
    byw = {}
    for h in hits:
        byw.setdefault(h["w"], 0)
        byw[h["w"]] += 1
    if byw:
        lines += ["## 词频", ""]
        for w, n in sorted(byw.items(), key=lambda x: -x[1]):
            lines.append("- `%s` × %d" % (w, n))
        lines += ["", "## 逐条（前 30）", ""]
        for h in hits[:30]:
            lines.append("- [段 %d] `%s` ｜ …%s…" % (h["i"], h["w"], h["ctx"]))
    else:
        lines.append("✅ 未发现防御性限定词。")
    io.open(out, "w", encoding="utf-8").write("\n".join(lines))
    print("报告：%s" % out)
    print("疑似防御词 %d 处，有依据边界 %d 处" % (len(hits), bounds))
    return 0 if not hits else 1


if __name__ == "__main__":
    sys.exit(main())
