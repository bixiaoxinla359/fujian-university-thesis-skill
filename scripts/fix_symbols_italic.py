# -*- coding: utf-8 -*-
"""符号斜体（token 级）：斜体/正体一律照**本项目源小论文的 run 格式**，不内置任何学科特例。

工作流：
  1) python symbol_style_scan.py --src 论文A.docx 论文B.docx --out work/symbols_style.json
     扫描源稿每个 run 的 italic / subscript 设置，按 token 统计多数派，生成本项目的格式表。
  2) python fix_symbols_italic.py 输入.docx 输出.docx [--config work/symbols_style.json]
     按格式表逐 token 设置；没有 config 时用通用默认（希腊字母斜、Σ/π 正、下标正、单位正，
     单字母不动）。

通用默认只解决"不该斜的被斜"和"单位被斜"两类硬伤；单字母该不该斜取决于学科习惯与源稿，
必须由第 1 步扫出来，不许脚本自己猜。
"""
import argparse
import copy
import io
import json
import os
import re
import sys

import docx
from docx.text.run import Run

HERE = os.path.dirname(os.path.abspath(__file__))

# 通用默认：只保证“不该斜的不斜”，不替作者判断单字母
DEFAULT = {
    "greek_italic": ["Δ", "α", "β", "γ", "δ", "ε", "η", "λ", "μ", "ν", "ξ", "ρ", "σ", "τ",
                     "φ", "χ", "ψ", "ϑ"],
    "greek_upright": ["Σ", "Π", "π"],
    "latin_variable_italic": [],
    "units_upright": ["MPa", "GPa", "kPa", "kN", "N", "kg", "g", "mm", "cm", "m", "km",
                      "s", "min", "h", "Hz", "kHz", "dB", "%", "℃", "K", "m²", "m³",
                      "kg/m³", "kg/m²", "με", "rad", "°"],
    "abbr_upright": [],
    "subscript_italic": False,
}

GREEK = "\u0391-\u03c9\u03d1\u03d5\u03f5"
GREEK_TOK = re.compile(r"[%s]+′?" % GREEK)


def load_cfg(path):
    cfg = dict(DEFAULT)
    if path and os.path.exists(path):
        cfg.update(json.load(io.open(path, encoding="utf-8")))
    return cfg


def build_matchers(cfg):
    greek_it = set(cfg.get("greek_italic", []))
    lat_it = set(cfg.get("latin_variable_italic", []))
    words = sorted(set(cfg.get("units_upright", [])) | set(cfg.get("abbr_upright", [])),
                   key=len, reverse=True)
    pat_up = re.compile("(" + "|".join(re.escape(u) for u in words) + ")") if words else None
    return greek_it, lat_it, pat_up


def segments(s, greek_it, lat_it):
    """切成 (文本, 是否斜体)。"""
    out, pos, marks = [], 0, []
    for m in GREEK_TOK.finditer(s):
        if m.group(0).rstrip("′") in greek_it:
            marks.append((m.start(), m.end()))
    if lat_it:
        for m in re.finditer(r"(?<![A-Za-z0-9])[A-Za-z](?![A-Za-z0-9])", s):
            if any(a <= m.start() < b for a, b in marks):
                continue
            ch = m.group(0)
            nxt = s[m.end()] if m.end() < len(s) else ""
            prev = s[m.start() - 1] if m.start() > 0 else ""
            if ch not in lat_it or nxt.isdigit() or nxt in "）)型类级" or prev in "（(":
                continue
            marks.append((m.start(), m.end()))
    marks.sort()
    merged = []
    for a, b in marks:
        if merged and a < merged[-1][1]:
            continue
        merged.append((a, b))
    for a, b in merged:
        if a > pos:
            out.append((s[pos:a], False))
        out.append((s[a:b], True))
        pos = b
    if pos < len(s):
        out.append((s[pos:], False))
    return out


def split_run(r, greek_it, lat_it, pat_up):
    t = r.text
    if not t or not re.search(r"[%sA-Za-z]" % GREEK, t):
        return 0
    pieces = []
    for chunk in (pat_up.split(t) if pat_up else [t]):
        if not chunk:
            continue
        if pat_up and pat_up.fullmatch(chunk):
            pieces.append((chunk, False))
        else:
            pieces.extend(segments(chunk, greek_it, lat_it))
    if len(pieces) <= 1:
        return 0
    base = r._r
    for text, ital in pieces:
        new = copy.deepcopy(base)
        base.addprevious(new)
        nr = Run(new, r._parent)
        nr.text = text
        nr.font.italic = ital
    base.getparent().remove(base)
    return 1


def walk(doc):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    yield p


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("dst")
    ap.add_argument("--config", default=None, help="symbol_style_scan.py 生成的 json")
    a = ap.parse_args()

    cfg = load_cfg(a.config)
    greek_it, lat_it, pat_up = build_matchers(cfg)
    doc = docx.Document(a.src)
    n = 0
    for p in walk(doc):
        for r in list(p.runs):
            if r.font.subscript and not cfg.get("subscript_italic", False):
                continue
            n += split_run(r, greek_it, lat_it, pat_up)
    doc.save(a.dst)

    d2 = docx.Document(a.dst)
    bad = [r.text[:12] for p in walk(d2) for r in p.runs
           if r.font.italic and re.search(r"[\u4e00-\u9fa5，。、：；（）]", r.text)]
    print("拆 run %d；斜体含汉字 %d%s"
          % (n, len(bad), "" if a.config else "（未给 config，单字母未处理）"))
    if bad:
        print("  样例：", bad[:5])
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
