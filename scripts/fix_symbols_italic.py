# -*- coding: utf-8 -*-
"""符号正斜体与上下标（通用规则 + 项目例外表）。

默认按 GB 3100 / ISO 80000 的通用写法：
  * 量符号（单个拉丁字母、希腊字母）→ 斜体
  * 单位、词头、缩写、软件名、编号、函数名（sin/exp/log/max…）→ 正体
  * 下标：标签类（如 σ0.2 的 0.2、A_c 的 c）→ 正体；仅当项目例外表声明才斜
  * 汉字、标点 → 永不参与斜体

项目例外用 `--config`（由 symbol_style_scan.py 生成或手写）覆盖：
  {"greek_upright": [...], "latin_upright": [...], "units_upright": [...],
   "abbr_upright": [...], "subscript_italic": false}
example 见 templates/symbols_style.example.json。

用法：
  python fix_symbols_italic.py in.docx out.docx [--config cfg.json] [--report]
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

GREEK = "\u0391-\u03c9\u03d1\u03d5\u03f5"
GREEK_TOK = re.compile(r"[%s]+′?" % GREEK)
LATIN_TOK = re.compile(r"(?<![A-Za-z0-9])[A-Za-z](?![A-Za-z0-9])")
CJK = "\u4e00-\u9fa5"

# 通用正体集合（与学科无关）
UNITS = ["MPa", "GPa", "kPa", "Pa", "kN", "N", "kg", "g", "t", "mm", "cm", "m", "km",
         "s", "min", "h", "Hz", "kHz", "dB", "%", "℃", "K", "m²", "m³", "kg/m³",
         "kg/m²", "με", "rad", "°", "USD", "MJ", "GJ", "L"]
ABBR = ["FRP", "CFRP", "GFRP", "AFRP", "UHPC", "HPC", "OPC", "ITZ", "DIC", "AE",
        "ML", "AI", "GPR", "SVR", "RF", "MLP", "KNN", "XGBoost", "CatBoost",
        "NSGA", "SHAP", "MAPE", "RMSE", "MAE", "R²", "COV", "FE", "FEM", "CFD",
        "SI", "SS", "DI", "EA", "LVDT", "SEM", "XRD",
        "GB", "ISO", "EN", "ASTM", "AISC", "EC", "ANSI", "JTG", "CECS"]
FUNCS = ["sin", "cos", "tan", "cot", "exp", "ln", "lg", "log", "max", "min",
         "sqrt", "arcsin", "arctan", "sinh", "cosh", "tanh"]


def load_cfg(path):
    cfg = {"greek_upright": ["Σ", "Π", "π"], "latin_upright": [],
           "units_upright": UNITS, "abbr_upright": ABBR, "subscript_italic": False}
    if path and os.path.exists(path):
        raw = json.load(io.open(path, encoding="utf-8"))
        for k in ("greek_upright", "latin_upright", "units_upright", "abbr_upright"):
            if raw.get(k):
                cfg[k] = sorted(set(cfg[k]) | set(raw[k]), key=len, reverse=True)
        if "subscript_italic" in raw:
            cfg["subscript_italic"] = bool(raw["subscript_italic"])
    return cfg


def build_cfg_sets(cfg):
    g_up = set(cfg["greek_upright"]) | {"Σ", "Π"}
    l_up = set(cfg["latin_upright"])
    words = sorted(set(cfg["units_upright"]) | set(cfg["abbr_upright"]) | set(FUNCS),
                   key=len, reverse=True)
    pat = re.compile("(" + "|".join(re.escape(w) for w in words) + ")") if words else None
    return g_up, l_up, pat


def segments(s, g_up, l_up):
    out, pos, marks = [], 0, []
    for m in GREEK_TOK.finditer(s):
        tok = m.group(0).rstrip("′")
        if tok and tok not in g_up:
            marks.append((m.start(), m.end()))
    for m in LATIN_TOK.finditer(s):
        if any(a <= m.start() < b for a, b in marks):
            continue
        ch = m.group(0)
        if ch in l_up:
            continue
        nxt = s[m.end()] if m.end() < len(s) else ""
        prev = s[m.start() - 1] if m.start() > 0 else ""
        # 编号/型号/分图号/单位前缀一律正体
        if nxt.isdigit() or nxt in "）)型类级号" or prev in "（(":
            continue
        # 试件编号：D-t6-C3-A2、A-1 之类（字母 + 连字符 + 字母数字）
        if nxt == "-" and m.end() + 1 < len(s) and re.match(r"[0-9A-Za-z]", s[m.end() + 1]):
            continue
        if next((c for c in s[m.end():] if c.isalpha()), "") and m.end() < len(s) and s[m.end()].isalpha():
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


def split_run(r, g_up, l_up, pat):
    t = r.text
    if not t or not re.search(r"[%sA-Za-z]" % GREEK, t):
        return 0
    pieces = []
    for chunk in (pat.split(t) if pat else [t]):
        if not chunk:
            continue
        if pat and pat.fullmatch(chunk):
            pieces.append((chunk, False))
        else:
            pieces.extend(segments(chunk, g_up, l_up))
    if len(pieces) == 1:
        if pieces[0][1] and not r.font.italic:
            r.font.italic = True
            return 1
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


def cleanup(paras, pat):
    n = 0
    for p in paras:
        for r in p.runs:
            s = r.text.strip()
            if not s:
                continue
            if r.font.italic:
                if (pat and pat.fullmatch(s)) or re.fullmatch(r"[\d\.\-−+×/]+", s) \
                        or re.search(r"[%s]" % CJK, s):
                    r.font.italic = False
                    n += 1
                elif re.fullmatch(r"d[A-Za-z]", s):
                    # 微分算子 d 正体、其后变量斜体，拆成两个 run
                    r.text = "d"
                    r.font.italic = False
                    new = copy.deepcopy(r._r)
                    r._r.addnext(new)
                    nr = Run(new, r._parent)
                    nr.text = s[1]
                    nr.font.italic = True
                    n += 1
    return n


def walk(doc):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    yield p


def audit(doc, pat):
    """按上下文统计斜体/正体，用于人工复核。"""
    from collections import Counter
    buckets = {"正文": Counter(), "表格": Counter(), "表注/图注": Counter(),
               "图题/表题": Counter(), "公式": Counter()}
    for p in doc.paragraphs:
        name = p.style.name or ""
        text = p.text.strip()
        if name in ("图表题",):
            key = "图题/表题"
        elif name in ("图表注",):
            key = "表注/图注"
        elif "\t" in text and re.search(r"\(\d+-\d+[a-z]?\)\s*$", text):
            key = "公式"
        else:
            key = "正文"
        for r in p.runs:
            for w in re.findall(r"[%s]+′?|[A-Za-z]" % GREEK, r.text):
                buckets[key][(w, "斜" if r.font.italic else "正")] += 1
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    for r in p.runs:
                        for w in re.findall(r"[%s]+′?|[A-Za-z]" % GREEK, r.text):
                            buckets["表格"][(w, "斜" if r.font.italic else "正")] += 1
    return buckets


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("dst")
    ap.add_argument("--config", default=None)
    ap.add_argument("--report", action="store_true")
    ap.add_argument("--symbols", default="",
                    help="逗号分隔的量符号字母（如 A,D,E,f）。给了就只斜这些，"
                         "不给则只斜希腊字母，其余单字母一律正体——避免把编号当变量")
    a = ap.parse_args()

    cfg = load_cfg(a.config)
    sym = [x.strip() for x in a.symbols.split(",") if x.strip()]
    ALL = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
    if sym:
        cfg["latin_upright"] = [c for c in ALL if c not in sym]
    else:
        cfg["latin_upright"] = list(ALL)
    g_up, l_up, pat = build_cfg_sets(cfg)

    doc = docx.Document(a.src)
    n = 0
    for p in walk(doc):
        for r in list(p.runs):
            if r.font.subscript and not cfg["subscript_italic"]:
                continue
            n += split_run(r, g_up, l_up, pat)
    c = 0
    for p in walk(doc):
        c += cleanup([p], pat)
    doc.save(a.dst)

    d2 = docx.Document(a.dst)
    bad = [r.text[:12] for p in walk(d2) for r in p.runs
           if r.font.italic and re.search(r"[%s，。、：；（）]" % CJK, r.text)]
    print("拆 run %d；纠正 %d；斜体含汉字 %d" % (n, c, len(bad)))
    if a.report:
        b = audit(d2, pat)
        for k, cnt in b.items():
            top = ", ".join("%s%s%d" % (w, s, v) for (w, s), v in cnt.most_common(10))
            print("  [%s] %s" % (k, top))
    if bad:
        print("  样例：", bad[:5])
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
