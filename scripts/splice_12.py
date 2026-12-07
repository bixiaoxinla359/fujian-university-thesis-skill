# -*- coding: utf-8 -*-
"""把 new_12.SEQ 拼进 thesis_body.md 的 1.2 节（保留原段、插入新段）。"""
import io
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from new_12 import SEQ                                   # noqa: E402

MD = os.path.join(HERE, "thesis_body.md")
t = io.open(MD, encoding="utf-8").read()
blocks = t.split("\n\n")

i0 = next(k for k, b in enumerate(blocks) if b.startswith("## 1.2 "))
i1 = next(k for k, b in enumerate(blocks) if b.startswith("## 1.3 "))
region = blocks[i0:i1]

subs = {}
cur = "lead"
subs[cur] = []
for b in region:
    if b.startswith("### "):
        cur = b.split()[1]
        subs[cur] = []
        continue
    if b.startswith("## "):
        continue
    subs[cur].append(b)

heads = {b.split()[1]: b for b in region if b.startswith("### ")}

out = [region[0]]                       # "## 1.2 国内外研究现状"
used = set()
for key in ("lead", "1.2.1", "1.2.2", "1.2.3"):
    if key != "lead":
        out.append(heads[key])
    pool = list(subs.get(key, []))
    for kind, val in SEQ[key]:
        if kind == "K":
            hit = next((p for p in pool if p.startswith(val[:12])), None)
            if hit is None:
                print("!! 未匹配原段:", val)
                continue
            pool.remove(hit)
            out.append(hit)
            used.add(val[:12])
        else:
            out.append(val)
    if pool:
        # 未被引用的原段按原顺序补在末尾，避免丢失作者内容
        for p in pool:
            print("  补回未匹配段:", p[:20])
        out.extend(pool)

new_t = "\n\n".join(blocks[:i0] + out + blocks[i1:])
io.open(MD, "w", encoding="utf-8").write(new_t)
print("1.2 段数：%d → %d" % (len(region) - 1, len(out) - 1))
print("字数：%d → %d" % (len(t), len(new_t)))
