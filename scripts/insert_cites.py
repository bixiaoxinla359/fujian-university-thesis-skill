# -*- coding: utf-8 -*-
"""把文献引用插入 thesis_body.md，并按首次引用顺序重排文献表。

1) 读 refs/cite_map.json（anchor → 旧编号）；
2) 追加"标准与点名文献"的定点引用；
3) 扫描正文得到首次引用顺序，旧编号 → 新编号；
4) 正文标记改写为新编号（上标 ^{[n]}）；
5) 输出 refs/refs_final.md（仅被引条目、按新序重排）。
"""
import io
import json
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
MD = os.path.join(HERE, "thesis_body.md")
REFS = os.path.join(ROOT, "refs", "refs_gbt7714.md")
OUT_REFS = os.path.join(ROOT, "refs", "refs_final.md")

# 定点补充引用：(正文中的锚串, 旧编号, 插在锚串之后)
MANUAL = [
    ("ISO 6892-1:2019与GB/T 228.1-2021", [72, 67]),
    ("ASTM C1856/C1856M-17", [73]),
    ("GB 50367-2013", [68]),
    ("EN 15804与ISO 14067", [74, 75]),
    ("Sharif等与Tang等", [8, 22]),
    ("本课题组前期研究表明，CFRP约束可使高强混凝土", [19, 21]),
    ("声发射（Acoustic Emission，AE）为跟踪界面损伤的发展提供了无损手段", [38, 40]),
    ("该模型适用于高强混凝土与超高性能混凝土", [31, 34]),
    ("共收集来自5个独立试验的42个试件", [14, 15, 16, 17]),
    ("比较6种不同类型的机器学习模型", [47, 48, 50]),
    ("计算范围不包括运输、加工、维护、报废处理与回收抵扣", [51, 52, 54]),
    ("抽样采用分层拉丁超立方抽样", [42, 43]),
    ("约束系数ν = |εh/εv|定义为各管的表观泊松比", [23, 24, 25]),
    ("LUHPC由P·II 52.5水泥（PC）、硅灰（SF）", [27, 28, 32]),
]


def load_refs():
    items = {}
    for line in io.open(REFS, encoding="utf-8"):
        m = re.match(r"^\[(\d+)\]\s*(.+)$", line.strip())
        if m:
            items[int(m.group(1))] = m.group(2).strip()
    return items


def main():
    cm = json.load(open(os.path.join(ROOT, "refs", "cite_map.json"), encoding="utf-8"))
    refs = load_refs()
    md = io.open(MD, encoding="utf-8").read()
    blocks = md.split("\n\n")

    def place(block, olds):
        """在段末句号前插入上标引用标记。"""
        marker = "^[%s]^" % ",".join("__%d__" % o for o in olds)
        idx = block.rfind("。")
        if idx < 0:
            return block + marker
        return block[:idx] + marker + block[idx:]

    hit = 0
    for it in cm["items"]:
        cites = it.get("cites") or []
        if not cites:
            continue
        anchor = it["anchor"].rstrip()
        for i, b in enumerate(blocks):
            if b.startswith(anchor):
                blocks[i] = place(b, cites)
                hit += 1
                break

    md2 = "\n\n".join(blocks)
    man = 0
    for anchor, olds in MANUAL:
        pos = md2.find(anchor)
        if pos < 0:
            print("!! 未找到锚串:", anchor)
            continue
        end = pos + len(anchor)
        # 只在其后第一次出现的句读之前插入
        nxt = md2.find("，", end)
        cut = end if nxt < 0 or nxt - end > 60 else nxt
        marker = "^[%s]^" % ",".join("__%d__" % o for o in olds)
        md2 = md2[:cut] + marker + md2[cut:]
        man += 1

    # 首次引用顺序
    order = []
    for m in re.finditer(r"\^\[([^\]]+)\]\^", md2):
        for tok in m.group(1).split(","):
            o = int(tok.strip("_"))
            if o not in order:
                order.append(o)
    new = {o: k + 1 for k, o in enumerate(order)}
    md2 = re.sub(r"\^\[([^\]]+)\]\^",
                 lambda m: "^[%s]^" % ",".join(
                     str(new[int(t.strip("_"))]) for t in m.group(1).split(",")),
                 md2)
    io.open(MD, "w", encoding="utf-8").write(md2)

    lines = ["# 参考文献", ""]
    for o in order:
        if o not in refs:
            print("!! 文献表缺编号", o)
            continue
        lines.append("[%d] %s" % (new[o], refs[o]))
        lines.append("")
    io.open(OUT_REFS, "w", encoding="utf-8").write("\n".join(lines))

    unused = sorted(set(refs) - set(order))
    print("段落插入 %d 处，定点插入 %d 处；被引 %d 条，未引 %d 条"
          % (hit, man, len(order), len(unused)))
    print("未引编号:", unused)


if __name__ == "__main__":
    main()
