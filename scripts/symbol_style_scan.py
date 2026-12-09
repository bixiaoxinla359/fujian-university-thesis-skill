# -*- coding: utf-8 -*-
"""扫描本项目源小论文 docx 的 run 格式，生成该项目的符号格式表 symbols_style.json。

用法：
    python symbol_style_scan.py --src 论文A.docx 论文B.docx [论文C.docx ...] \
                               [--out work/symbols_style.json] [--min 3]

原理：变量在正文/公式里是否斜体、下标是否斜体，由源稿的 run 属性直接读出，
      按 token 统计多数派（出现次数 < --min 的 token 不判定，交人工）。
      这样既定的是“该作者的习惯”，脚本不含任何学科特例。
输出字段同 templates/symbols_style.example.json。
"""
import argparse
import io
import json
import os
import re
import sys
from collections import defaultdict

import docx

GREEK = "\u0391-\u03c9\u03d1\u03d5\u03f5"
TOK = re.compile(r"[%s]+′?|[A-Za-z]+|\d+\.?\d*" % GREEK)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", nargs="+", required=True)
    ap.add_argument("--out", default="symbols_style.json")
    ap.add_argument("--min", type=int, default=3, help="少于此出现次数的不判定")
    a = ap.parse_args()

    stat = defaultdict(lambda: {"italic": 0, "upright": 0})
    sub = {"italic": 0, "upright": 0}

    for path in a.src:
        d = docx.Document(path)
        for p in d.paragraphs:
            for r in p.runs:
                t = r.text
                if not t.strip():
                    continue
                if r.font.subscript:
                    sub["italic" if r.font.italic else "upright"] += 1
                    continue
                ital = bool(r.font.italic)
                for tok in TOK.findall(t):
                    stat[tok]["italic" if ital else "upright"] += 1

    greek_it, greek_up, lat_it = [], [], []
    for k, v in stat.items():
        n = v["italic"] + v["upright"]
        if n < a.min:
            continue
        if re.fullmatch(r"[%s]+′?" % GREEK, k):
            (greek_it if v["italic"] > v["upright"] else greek_up).append(k.rstrip("′"))
        elif re.fullmatch(r"[A-Za-z]", k):
            if v["italic"] > v["upright"]:
                lat_it.append(k)

    cfg = {
        "_generated_by": "symbol_style_scan.py",
        "_sources": [os.path.basename(x) for x in a.src],
        "_min_count": a.min,
        "_subscript_evidence": dict(sub),
        "greek_italic": sorted(set(greek_it)),
        "greek_upright": sorted(set(greek_up)),
        "latin_variable_italic": sorted(set(lat_it)),
        "units_upright": [],
        "abbr_upright": [],
        "subscript_italic": sub["italic"] > sub["upright"],
    }
    # 单位与缩写从源稿里“始终正体”的多字母 token 提取，交人工筛
    words = [k for k, v in stat.items()
             if len(k) >= 2 and k.isascii() and k.isalpha()
             and v["upright"] >= 3 and v["italic"] == 0]
    cfg["_candidate_upright_words"] = sorted(words)[:80]

    os.makedirs(os.path.dirname(a.out) or ".", exist_ok=True)
    json.dump(cfg, io.open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("已生成：", a.out)
    print("  希腊斜体:", " ".join(cfg["greek_italic"]) or "（无）")
    print("  希腊正体:", " ".join(cfg["greek_upright"]) or "（无）")
    print("  单字母斜体:", " ".join(cfg["latin_variable_italic"]) or "（无）")
    print("  下标:", "斜体" if cfg["subscript_italic"] else "正体",
          "（斜 %d / 正 %d）" % (sub["italic"], sub["upright"]))
    print("  候选正体词（请人工挑入 units_upright / abbr_upright）:",
          len(cfg["_candidate_upright_words"]), "个")
    return 0


if __name__ == "__main__":
    sys.exit(main())
