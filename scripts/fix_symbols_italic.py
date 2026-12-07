# -*- coding: utf-8 -*-
"""按单位/缩写/希腊字母识别，拆分 run 并设正斜体。用法：fix_symbols_italic.py 输入 输出"""
import copy
import re
import sys

import docx
from docx.text.run import Run

GREEK = set("σταεβγδξχηλρφθμκν")
UNIT = ("MPa", "GPa", "kN", "kg/m³", "kg/m²", "kg", "mm", "cm", "με", "Hz",
        "dB", "%", "℃", "m³", "m²", "N")
ABBR = ("CFRP", "LUHPC", "UHPC", "GPR", "XGBoost", "NSGA-II", "AISC", "GB",
        "EN", "ISO", "ASTM", "AE", "DIC", "SHAP", "MAPE", "RMSE", "R²", "LUCFDAT")
UPRIGHT = sorted(set(UNIT + ABBR), key=len, reverse=True)
PAT = re.compile("(" + "|".join(re.escape(u) for u in UPRIGHT) + ")")


def classify(seg):
    if not seg.strip():
        return False
    if PAT.fullmatch(seg):
        return False
    if re.fullmatch(r"[\d\.\-~%]+", seg):
        return False
    if re.fullmatch(r"[A-Za-z][A-Za-z\-]+", seg):      # 英文词
        return False
    if re.fullmatch(r"\d{4}-T\d", seg):
        return False
    if any(c in GREEK for c in seg):
        return True
    if re.fullmatch(r"[A-Za-z]", seg):
        return True
    return False


def split_run(r):
    t = r.text
    if not t:
        return 0
    parts = []
    for chunk in PAT.split(t):
        if not chunk:
            continue
        parts.append((chunk, classify(chunk)))
    if len(parts) <= 1:
        return 0
    base = r._r
    anchor = base
    for text, ital in parts:
        new = copy.deepcopy(base)
        base.addprevious(new)
        nr = Run(new, r._parent)
        nr.text = text
        nr.font.italic = ital
    base.getparent().remove(base)
    return 1


def main(src, dst):
    doc = docx.Document(src)
    n = 0
    for p in doc.paragraphs:
        for r in list(p.runs):
            if r.font.subscript:
                continue
            n += split_run(r)
    # R9b：单位误斜体
    n2 = 0
    for p in doc.paragraphs:
        for r in p.runs:
            if r.font.italic and PAT.fullmatch(r.text.strip() or "x"):
                r.font.italic = False
                n2 += 1
    doc.save(dst)
    print("拆 run %d 处，纠正单位斜体 %d 处" % (n, n2))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
