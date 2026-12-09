# -*- coding: utf-8 -*-
"""R7~R9 体检（五项修改用）。用法：python check_extra.py 文件.docx"""
import re
import sys

import docx
from docx.oxml.ns import qn

CJK = re.compile(r"[\u4e00-\u9fff，。、；：（）“”]")
GREEK = "σταεβγδξχηλρφθμκν"
UNIT = ("MPa", "kN", "mm", "kg", "GPa", "με", "Hz", "dB", "%")
ABBR = ("CFRP", "LUHPC", "GPR", "XGBoost", "NSGA-II", "AISC", "GB", "EN", "ISO",
        "ASTM", "AE", "DIC", "SHAP", "MAPE", "RMSE")


def paras(doc):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    yield p


def main(path):
    doc = docx.Document(path)
    r7 = r8 = r9 = r9b = 0
    for p in paras(doc):
        t = p.text.strip()
        cover = t.startswith(("学科专业", "研究方向", "研究生姓名", "指导老师",
                              "所在学院", "答辩委员会"))
        abstract = t in ("摘　要", "摘 要", "Abstract") or t.startswith(
            ("关键词", "Key words"))
        if cover or abstract or t.startswith("学术型硕士研究生"):
            ppr = p._p.pPr
            ind = ppr.find(qn("w:ind")) if ppr is not None else None
            if ind is not None:
                # 只算真的非零缩进：显式 firstLine=0 / firstLineChars=0 是合规状态
                fl = ind.get(qn("w:firstLine")) or "0"
                fc = ind.get(qn("w:firstLineChars")) or "0"
                if fl not in ("0", "") or fc not in ("0", ""):
                    r8 += 1
        for r in p.runs:
            if r.font.subscript:
                if CJK.search(r.text) or len(r.text) > 8:
                    r7 += 1
            else:
                # 单位「με」里的 μ 是单位符号，应正体，不算符号未斜体
                probe = r.text.replace("με", "")
                for g in GREEK:
                    if g in probe and not r.font.italic:
                        r9 += 1
                        break
        for r in p.runs:
            if r.font.italic:
                for u in UNIT + ABBR:
                    if u in r.text:
                        r9b += 1
                        break
    print("R7 下标吞字 %d | R8 首行缩进 %d | R9 符号未斜体 %d | R9b 单位误斜体 %d"
          % (r7, r8, r9, r9b))
    print("一句话结论：必须改 %d 处（R7 连带下标、R8 封面/摘要缩进），建议改 %d 处（R9 符号斜体、R9b 单位斜体）。"
          % (r7 + r8, r9 + r9b))
    return 0 if (r7 == 0 and r8 == 0) else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
