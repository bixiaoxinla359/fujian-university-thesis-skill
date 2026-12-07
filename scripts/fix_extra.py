# -*- coding: utf-8 -*-
"""五项修改：1 连带下标 2 区间号 3 封面等宽 4 取消缩进 5 符号斜体。

用法：python fix_extra.py 输入.docx 输出.docx
"""
import copy
import re
import sys

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.run import Run

CJK = re.compile(r"[\u4e00-\u9fff，。、；：（）“”]")
GREEK = "σταεβγδξχηλρφθμκν"
UNIT_ABBR = ("MPa", "kN", "mm", "kg", "GPa", "με", "Hz", "dB", "CFRP", "LUHPC",
             "GPR", "XGBoost", "NSGA-II", "AISC", "GB", "EN", "ISO", "ASTM",
             "AE", "DIC", "SHAP", "MAPE", "RMSE")


def all_paras(doc):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    yield p
    for s in doc.sections:
        for hf in (s.header, s.footer, s.even_page_header, s.even_page_footer):
            for p in hf.paragraphs:
                yield p


def no_indent(p):
    p.paragraph_format.first_line_indent = 0
    ppr = p._p.pPr
    if ppr is None:
        return
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        return
    for a in ("firstLine", "firstLineChars"):
        if ind.get(qn("w:" + a)) is not None:
            del ind.attrib[qn("w:" + a)]


def main(src, dst):
    doc = docx.Document(src)
    n1 = n2 = n4 = n5 = 0

    for p in all_paras(doc):
        # --- 1 连带下标：拆出中文/标点 ---
        for r in list(p.runs):
            if not r.font.subscript:
                continue
            t = r.text
            m = CJK.search(t)
            if not m:
                continue
            if m.start() == 0:
                # 整段都是中文/标点：取消下标
                r.font.subscript = False
                n1 += 1
                continue
            head, rest = t[:m.start()], t[m.start():]
            r.text = head
            new = copy.deepcopy(r._r)
            r._r.addnext(new)
            r2 = Run(new, r._parent)
            r2.text = rest
            r2.font.subscript = False
            n1 += 1

        t = p.text
        # --- 2 区间号：33%052% / 33%52% → 33%~52% ---
        newt = re.sub(r"(\d+)%0?(\d+)%", r"\1%~\2%", t)
        if newt != t:
            for rr in p.runs[1:]:
                rr.text = ""
            if p.runs:
                p.runs[0].text = newt
            n2 += 1
            t = newt

        # --- 4 封面/摘要取消首行缩进 ---
        s = t.strip()
        if (s.startswith(("学科专业", "研究方向", "研究生姓名", "指导老师", "所在学院",
                          "答辩委员会", "学术型硕士研究生"))
                or s in ("摘　要", "摘 要", "Abstract")
                or s.startswith(("关键词", "Key words"))
                or (p.style.name.startswith("Normal") and len(s) > 60
                    and p in list(doc.paragraphs)[:14])):
            no_indent(p)
            n4 += 1

        # --- 5 符号斜体：含希腊字母的 run 设斜体；单位/缩写取消斜体 ---
        for r in p.runs:
            if any(g in r.text for g in GREEK):
                if not any(u in r.text for u in UNIT_ABBR):
                    r.font.italic = True
                    n5 += 1
            elif r.font.italic and any(u in r.text for u in UNIT_ABBR):
                r.font.italic = False
                n5 += 1

    doc.save(dst)
    print("1 拆下标 %d | 2 修区间 %d | 4 去缩进 %d | 5 符号斜体 %d" % (n1, n2, n4, n5))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
