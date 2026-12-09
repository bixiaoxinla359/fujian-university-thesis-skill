# -*- coding: utf-8 -*-
"""跨章内容重复检查：13 字窗口 + 段落相似度，输出《内容重复清单》。

用法：
    python dup_check.py thesis_body.md [--th 0.30] [--win 13] [-o 内容重复清单.md]

判定：两段（不同章）共享的 13 字窗口占较短段的比例 ≥ 阈值，即列为重复；
方法描述（单元类型、网格、接触、本构、边界）重复属"必改"，其余按比例排序。
同一章内的相邻段不计（属正常承接）。
"""
import argparse
import io
import json
import os
import re
import sys

WIN = 13
METHOD_WORDS = ("单元", "网格", "接触", "摩擦", "绑定", "本构", "初始缺陷", "边界条件",
                "位移控制", "荷载", "试件设计", "配合比", "标定")


def load_paras(path):
    """返回 [(章号, 段号, 文本)]，跳过标题、图题、公式、表行。"""
    out = []
    ch = 0
    idx = 0
    for line in io.open(path, encoding="utf-8"):
        s = line.strip()
        if not s:
            continue
        m = re.match(r"^#\s*第([一二三四五六七八九十\d]+)章", s)
        if m:
            n = m.group(1)
            cn = "一二三四五六七八九十"
            ch = cn.index(n) + 1 if n in cn else int(n)
            continue
        if s.startswith(("#", "![", "EQ|", "@T ", "表", "图", "注：")):
            continue
        if len(s) < 30:
            continue
        idx += 1
        out.append((ch, idx, s))
    return out


def windows(t, n=WIN):
    t = re.sub(r"\s+", "", t)
    return set(t[i:i + n] for i in range(0, max(0, len(t) - n + 1)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("md")
    ap.add_argument("--th", type=float, default=0.30)
    ap.add_argument("--win", type=int, default=WIN)
    ap.add_argument("--plan", default=None,
                    help="输出 JSON 候选清单（供 agent 用 ask_user_question 逐条确认）")
    ap.add_argument("-o", "--out")
    a = ap.parse_args()

    paras = load_paras(a.md)
    ws = [(c, i, t, windows(t, a.win)) for c, i, t in paras]
    hits = []
    for x in range(len(ws)):
        c1, i1, t1, w1 = ws[x]
        if not w1:
            continue
        for y in range(x + 1, len(ws)):
            c2, i2, t2, w2 = ws[y]
            if c1 == c2:
                continue
            inter = len(w1 & w2)
            if not inter:
                continue
            ratio = inter / float(min(len(w1), len(w2)))
            if ratio >= a.th:
                hits.append((round(ratio, 2), c1, i1, c2, i2, t1, t2))
    hits.sort(reverse=True)

    if a.plan:
        plan = [{"id": k + 1, "ratio": r, "chapter_a": c1, "idx_a": i1,
                 "chapter_b": c2, "idx_b": i2, "text_a": t1, "text_b": t2,
                 "suggest": "keep_b" if any(x in t1 + t2 for x in METHOD_WORDS) else "review"}
                for k, (r, c1, i1, c2, i2, t1, t2) in enumerate(hits)]
        io.open(a.plan, "w", encoding="utf-8").write(
            json.dumps(plan, ensure_ascii=False, indent=1))
        print("候选清单：", a.plan, len(plan), "条 → 请用 ask_user_question 逐条问用户删哪一处")

    lines = ["# 内容重复清单", "",
             "判据：%d 字窗口，较长段与较短段的重合比例 ≥ %.2f" % (a.win, a.th), ""]
    must = [h for h in hits if any(k in h[5] + h[6] for k in METHOD_WORDS)]
    lines.append("**重复段落对 %d 组，其中方法描述类 %d 组（建议必改：方法只写一次，"
                 "其余章写“见 X.X 节”）**" % (len(hits), len(must)))
    lines.append("")
    lines.append("| 相似度 | 章-段 A | 章-段 B | A 段首 | B 段首 | 建议 |")
    lines.append("|---|---|---|---|---|---|")
    for r, c1, i1, c2, i2, t1, t2 in hits[:40]:
        adv = "删一处，另一处改引用" if any(k in t1 + t2 for k in METHOD_WORDS) else "合并或改写"
        lines.append("| %.2f | 第%d章-%d | 第%d章-%d | %s | %s | %s |"
                     % (r, c1, i1, c2, i2, t1[:18], t2[:18], adv))
    text = "\n".join(lines) + "\n"
    if a.out:
        io.open(a.out, "w", encoding="utf-8").write(text)
        print("报告：", a.out)
    print("重复对 %d 组（方法类 %d 组）" % (len(hits), len(must)))
    return 0 if not hits else 1


if __name__ == "__main__":
    sys.exit(main())
