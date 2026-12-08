# -*- coding: utf-8 -*-
"""术语护栏：改前改后比对，凡“术语消失/被替换”即报（不依赖学科词表）。

用法：
    python term_guard.py 改前.docx 改后.docx
    python term_guard.py 改前.txt 改后.txt --min-freq 2

原理：
  1) 强术语：含字母/数字的型号、缩写、标准号（CFRP、7xxx、C30、GB/T 50010）；
  2) 汉字候选：先按功能词（的/与/由/在/是…）与标点切块，再取 2~8 字的块，
     避免滑窗切出的半截词；
  3) 改后消失或频次降到 ≤40% 的候选 → 判“疑似被替换”，并给出最相似的“新增词”配对；
  4) 强术语消失 → 退出码 1；其余为提示。
"""
import io
import os
import re
import sys

CJK = re.compile(r"[\u4e00-\u9fff]")
STRONG = re.compile(r"[A-Za-z]{2,}[0-9]*|[0-9]+[A-Za-z]+|GB\s?/?T?\s?\d+[\.\-\d]*")
FUNC = re.compile(
    r"(的|了|和|与|及|其|在|中|对|为|是|不|而|则|因此|并且|但|也|就|都|被|把|从|到|以|这|那|该|"
    r"上述|如下|所示|可以|进行|具有|通过|由于|所以|本文|本课题|本章|本节|研究|分析|试验|结果|表明|"
    r"之间|同时|从而|进而|此外|根据|按照|采用|利用|针对|对于|由|使|将|并|或|需|可|应|须)")
SPLIT = re.compile(r"[|，。；：、！？（）()【】“”《》〈〉,.;:!?\s]+")
PUNCT = re.compile(r"[，。；：、！？（）()【】“”\"'《》〈〉,.;:!?\s]+")


def load(path):
    low = path.lower()
    if low.endswith(".docx"):
        import docx
        d = docx.Document(path)
        parts = [p.text for p in d.paragraphs]
        for t in d.tables:
            for r in t.rows:
                for c in r.cells:
                    parts.append(c.text)
        return "\n".join(parts)
    if low.endswith(".pdf"):
        import fitz
        return "\n".join(p.get_text() for p in fitz.open(path))
    return io.open(path, encoding="utf-8").read()


def terms(text):
    strong = set(STRONG.findall(text))
    chunks = SPLIT.split(FUNC.sub("|", text))
    cands = {}
    for ch in chunks:
        s = "".join(CJK.findall(ch))
        if 2 <= len(s) <= 8:
            cands[s] = cands.get(s, 0) + 1
    return strong, cands


def lcs(a, b):
    best = 0
    for i in range(len(a)):
        k = 0
        while i + k < len(a) and k < len(b) and a[i + k] == b[k]:
            k += 1
        best = max(best, k)
    # 也检查 b 中任意位置起
    for j in range(len(b)):
        k = 0
        while k < len(a) and j + k < len(b) and a[k] == b[j + k]:
            k += 1
        best = max(best, k)
    return best


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    a, b = sys.argv[1], sys.argv[2]
    minf = int(sys.argv[sys.argv.index("--min-freq") + 1]) if "--min-freq" in sys.argv else 1

    ta, ca = terms(load(a))
    tb, cb = terms(load(b))
    ca = {w: c for w, c in ca.items() if c >= minf}
    cb = {w: c for w, c in cb.items() if c >= minf}

    lost_strong = sorted(ta - tb)
    new_strong = sorted(tb - ta)
    dropped, added = [], []
    for w, n in ca.items():
        m = cb.get(w, 0)
        if m == 0:
            dropped.append((w, n, 0))
        elif m <= n * 0.4:
            dropped.append((w, n, m))
    for w, n in cb.items():
        if w not in ca:
            added.append((w, n))

    print("== 术语护栏 ==")
    print("强术语（型号/缩写/标准号）：改前 %d，改后 %d" % (len(ta), len(tb)))
    if lost_strong:
        print("  ❌ 消失的强术语：", "、".join(lost_strong))
    if new_strong:
        print("  + 新增的强术语：", "、".join(new_strong))
    print("汉字术语候选：改前 %d，改后 %d" % (len(ca), len(cb)))
    if dropped:
        print("  ⚠ 消失或频次骤降（疑似被替换，需人工确认）：")
        for w, n, m in sorted(dropped, key=lambda x: (-x[1], -len(x[0])))[:20]:
            hint = ""
            for aw, _ in added:
                if lcs(w, aw) >= 2 and aw not in w and w not in aw:
                    hint = "  ← 疑似换成「%s」" % aw
                    break
            print("    %s：%d → %d%s" % (w, n, m, hint))
    if added:
        print("  + 改后新增（确认是否新概念）：",
              "、".join(w for w, _ in sorted(added, key=lambda x: -x[1])[:12]))
    if not (lost_strong or dropped):
        print("  ✅ 未发现术语消失或被替换")
    else:
        print("  提示：命中的请对照原文确认；确属术语的改动必须回退。")
    return 1 if lost_strong else 0


if __name__ == "__main__":
    sys.exit(main())
