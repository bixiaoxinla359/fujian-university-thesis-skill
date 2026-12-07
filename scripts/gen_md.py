# -*- coding: utf-8 -*-
"""把《正文初稿.docx》的内容块转换为受控的 Markdown 母本 thesis_body.md。

约定语法（build_thesis.py 解析）：
  # 第一章 xxx        一级标题
  ## 1.1 xxx          二级标题
  ### 1.1.1 xxx       三级标题
  #### （1）xxx       段首小标题（正文段落，首行缩进）
  其他行              正文段落
  ![图2-1 说明](media/img_001.png)   插图
  @T table_id         表格（定义见 tables_def.py）
  @N 注：...          表注/图注（宋体小五）
  EQ|表达式|编号      公式（居中，编号右端）
  行内：x~sub~ 下标，x^sup^ 上标
"""
import json
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
ABSTRACT_TAIL = (
    "有限元模型经本文试验与42个既有同类试件的双层验证，据此开展的5参数分析给出了空心率、"
    "管材强度、CFRP层数与核心强度之间的匹配规律，所提承载力公式的试验值与计算值之比平均为"
    "1.025、平均绝对百分比误差为2.5%。上述试验、机理与设计方法共同构成该构件从界面到构件、"
    "从机理到优化的完整设计链条，可为海洋环境下轻质高强组合构件的选型提供依据。"
)

blocks = json.load(open(os.path.join(HERE, "content.json"), encoding="utf-8"))
toks = json.load(open(os.path.join(HERE, "tokens.json"), encoding="utf-8"))

# ---------------------------------------------------------------------------
# 1. 下标/上标恢复表：按段落内出现顺序给出符号（None 表示保持原样）
# ---------------------------------------------------------------------------
MAP = {
 97: ["f~c~"],
 129: ["l~b~", "σ~0.2~", "τ~u~", "s~u~", "τ~r~"],
 132: ["σ~0.1~", "σ~0.2~", "σ~1.0~", "σ~u~"],
 136: ["σ~0.1~", "σ~0.2~", "σ~1.0~", "σ~u~"],
 138: ["f~cu~"],
 140: ["f~cu~"],
 153: ["l~b~", "σ~0.2~", "τ~u~", "s~u~", "τ~r~", "τ~u~", "s~u~", "τ~r~"],
 155: ["l~b~", "σ~0.2~"],
 156: ["τ~u~", "τ~r~", "τ~u~", "τ~r~", "σ~0.2~", "τ~u~", "τ~u~", "τ~r~"],
 177: ["σ~0.2~"],
 188: ["σ~0.2~"],
 197: ["τ~b~", "σ~n~"],
 198: ["σ~n~"],
 199: ["τ~u~", "τ~r~"],
 200: ["l~b~", "σ~0.2~"],
 201: ["τ~u~", "l~b~", "σ~0.2~"],
 202: ["τ~r~", "l~b~", "σ~0.2~"],
 203: ["τ~u~", "s~u~", "τ~u~"],
 206: ["τ~u~", "τ~r~"],
 208: ["τ~u~", "s~u~", "s~r~", "τ~r~", "s~u~", "τ~u~"],
 209: ["s~u~"],
 210: ["τ~r~", "τ~u~", "τ~r~", "s~u~", "s~r~"],
 211: ["τ~r~", "s~r~"],
 212: ["s~u~", "s~r~", "s~u~", "τ~u~", "τ~r~", "s~u~", "s~r~", "s~r~",
       "τ~u~", "τ~r~", "s~r~"],
 226: ["τ~u~", "τ~r~", "τ~u~", "τ~r~"],
 245: ["σ~0.1~", "σ~0.2~", "σ~1.0~", "σ~u~"],
 249: ["f~cfrp~", "E~cfrp~", "t~cfrp~"],
 256: ["N~u~"],
 260: ["N~u~"] * 6,
 264: ["N~u~", "f~cu~"],
 268: ["N~u~", "N~u~"],
 277: ["σ~0.2~", "σ~0.2~"],
 278: ["σ~0.2~", "σ~1.0~", "σ~0.2~", "σ~0.2~", "σ~1.0~", "σ~0.2~", "σ~0.2~"],
 279: ["σ~0.2~", "σ~0.1~"],
 280: ["σ~0.2~"],
 281: ["σ~0.2~", "σ~0.1~", "σ~0.2~", "σ~1.0~", "σ~0.2~", "σ~0.1~", "σ~0.2~", "σ~1.0~"],
 283: ["f~c~"],
 284: ["f~c~"],
 285: ["f~c~"],
 286: ["f~c~", "f~c~", "A~c~", "f~c~", "f~cu~", "f~cu~", "f~cu~"],
 302: ["N~u~"] * 4,
 306: ["N~u~"] * 3,
 311: ["D~i~", "D~o~", "σ~0.2,o~", "n~f~", "f~c~", "D~o~", "N~u~"],
 314: ["A~cfrp~", "A~c~", "A~o~", "A~i~", "A~c,n~", "σ~cfrp~", "f~c~",
       "σ~0.2,o~", "σ~0.2,i~"],
 317: ["N~u~"],
 321: ["σ~0.2,o~", "N~u~"],
 325: ["n~f~", "N~u~"],
 329: ["f~c~", "N~u~", "f~c~"],
 333: ["D~o~", "t~o~", "D~o~", "t~i~", "D~i~", "D~o~", "N~u~"],
 361: ["τ~b~", "f~c~", "f~c~", "f~c~", "τ~b~", "τ~b~", "τ~b~", "τ~b~", "f~c~", "n~f~"],
 367: ["N~u~"] * 3,
 368: ["N~u~"] * 3,
 369: ["f~c~", "f~c~"],
 370: ["n~f~"],
 376: ["t"],
 377: ["t"],
 381: ["D~o~", "D~i~", "t~o~", "t~i~", "n~f~", "D~o~", "D~i~", "D~i~", "D~i~",
       "D~i~", "D~o~", "t~o~"],
 383: ["D~o~", "t~o~", "D~i~", "t~i~", "σ~0.2,o~", "σ~0.2,i~", "f~c~", "n~f~",
       "D~o~", "t~o~", "f~c~"],
 384: ["D~o~", "D~o~", "t~o~", "σ~0.2,o~"],
 386: ["A~o~", "A~i~", "A~c~", "A~cfrp~", "f~cfrp~"],
 389: ["t"],
 394: ["N~u~"],
 416: ["A~o~", "f~c~"],
 423: ["f~c~"],
 431: ["f~c~"],
 433: ["f~c,exp~", "f~c,pred~"],
 437: ["N~u~"],
 438: ["N~u~", "ρ~a~", "A~o~", "A~i~", "n~f~", "m~f~", "m~a~", "ρ~a~", "ρ~c~", "m~f~", "m~a~"],
 440: ["c~a,o~", "A~o~", "c~a,i~", "A~i~", "c~f~", "n~f~", "c~e~", "m~a~", "n~f~", "c~c~", "A~c~"],
 441: ["c~a,o~", "c~a,i~", "c~f~", "c~e~", "c~c~"],
 442: ["e~a~", "A~o~", "A~i~", "e~f~", "n~f~", "e~e~", "m~a~", "n~f~", "e~c~", "A~c~"],
 443: ["e~a~", "e~f~", "e~e~", "e~c~", "e~c~"],
 450: ["D~o~", "t~o~", "σ~0.2,o~", "D~o~"],
 461: ["t"],
 464: ["N~u,sur~", "N~u,FE~", "N~u,sur~", "N~u,dem~"],
 468: ["N~u,sur~", "N~u,FE~", "N~u,sur~", "N~u,FE~"],
 470: ["f~c~", "A~o~", "A~i~", "f~c~", "A~c~"],
 483: ["N~u,sur~", "N~u,dem~", "N~u,design~", "N~u,sur~"],
 501: ["N~u,sur~", "N~u,dem~", "N~u,design~", "N~u,sur~"],
}

# 原稿中“待补/占位/英文”类内容整段替换（键为文本前缀）
DROP_PREFIX = [
    "**待补说明**",
    "[此处插入图片：bond_fig13.jpg]",
    "图2-15 100 mm管径试件黏结－滑移曲线对比",
    "Note: Do is the diameter of the outer tube",
]

REPLACE_PREFIX = {
    # 表2-1 的说明（补充表头说明与符号）
    "注：试件编号由管径D": None,
}


def apply_map(idx, marked):
    """marked 文本含 \\x01base\\x02（下标）与 \\x03base\\x04（上标）标记。"""
    seq = MAP.get(int(idx), [])
    n = len(re.findall("\x01(.*?)\x02|\x03(.*?)\x04", marked))
    assert len(seq) == n, "para %s: %d tokens, map has %d" % (idx, n, len(seq))
    it = iter(seq)

    def sub(m):
        base = m.group(1) if m.group(1) is not None else m.group(2)
        rep = next(it)
        if rep is None:
            return base
        return rep

    out = re.sub("\x01(.*?)\x02|\x03(.*?)\\x04", sub, marked)
    return out


def marked_text(p):
    parts = []
    for r in p.runs:
        t = r.text
        if r.font.subscript:
            parts.append("\x01%s\x02" % t)
        elif r.font.superscript:
            parts.append("\x03%s\x04" % t)
        else:
            parts.append(t)
    return "".join(parts)


TOC_ALIGN = [
    (r"^### 1\.2\.2 .*$", "### 1.2.2 CFRP约束铝合金管混凝土构件轴压性能研究"),
    (r"^### 1\.2\.3 .*$", "### 1.2.3 机器学习在铝合金管混凝土构件中的应用"),
    (r"^### 2\.4\.1 .*$", "### 2.4.1 黏结强度计算公式"),
    (r"^### 3\.3\.2 .*$", "### 3.3.2 荷载－位移曲线分析"),
    (r"^### 3\.4\.4 .*$", "### 3.4.4 各组成部分的承载力贡献"),
    (r"^### 3\.5\.1 .*$", "### 3.5.1 承载力公式的建立与验证"),
    (r"^### 4\.5\.2 .*$", "### 4.5.2 NSGA-II算法与前沿质量评价"),
    (r"^### 4\.6\.4 .*$", "### 4.6.4 优化设计工具"),
]

POST_REPL = [
    (r"统一评价（式\(4-2\)~\(4-4\)）：",
     "统一评价：\n\nEQ|R^2^ = 1 − Σ(x~e,i~ − x~p,i~)^2^ / Σ(x~e,i~ − x̄~e~)^2^|4-1"
     "\n\nEQ|MAPE = (100%/n)Σ|x~p,i~ − x~e,i~| / x~e,i~|4-2"
     "\n\nEQ|RMSE = [Σ(x~p,i~ − x~e,i~)^2^/n]^1/2^|4-3"),
    (r"式中：x~?p,i~?与x~?e,i~?分别为第i个试件的预测值与计算值，n为试件数量。",
     "式中：x~p,i~与x~e,i~分别为第i个试件的预测值与计算值，x̄~e~为计算值的平均值，n为试件数量。"),
    (r"^KEYWORDS\|.*$",
     "KEYWORDS|铝合金管混凝土，轻质超高性能混凝土，CFRP约束，界面黏结，多目标优化"),
]


def main():
    import docx
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    src = r"C:\Users\24976\Desktop\学位论文\参考\福建理工大学硕士学位论文_正文初稿.docx"
    doc = docx.Document(src)
    paras = list(doc.paragraphs)

    out = []
    pi = 0                     # 源文档段落游标
    for idx, blk in enumerate(blocks):
        if 1 <= idx <= 2:                     # 封面题目两行
            out.append("TITLE_L%d|%s" % (idx, blk["text"]))
            pi += 1
            continue
        if idx == 3:                          # 摘  要（标签）
            pi += 1
            continue
        if idx == 4:                          # 中文摘要正文
            out.append("ABSTRACT|" + blk["text"].strip() + ABSTRACT_TAIL)
            pi += 1
            continue
        if idx == 5:                          # 关键词
            out.append("KEYWORDS|" + blk["text"].replace("关键词：", "").strip())
            pi += 1
            continue
        if 7 <= idx <= 81:                    # 原稿目录，弃用（改为域生成）
            pi += 1
            continue
        if blk["type"] == "figure":
            out.append("![FIGPEND](media/%s)" % blk["file"])
            pi += 1                      # 图所在段落也要推进游标
            continue
        if blk["type"] == "table":
            out.append("@T t%02d" % blk["idx"])
            continue
        p = paras[pi]
        pi += 1
        txt = p.text.strip()
        if not txt:
            continue
        if any(txt.startswith(x) for x in DROP_PREFIX):
            continue
        marked = marked_text(p)
        try:
            repaired = apply_map(pi - 1, marked)
        except AssertionError as exc:
            print("!! token mismatch:", exc, "|", txt[:40])
            repaired = marked
        t = repaired.strip()
        t = re.sub(r"(\d)(MPa|GPa|kN|kg/m³|kg/m²|kg|mm|με|Hz)(?![a-zA-Z]|/|\))",
                   r"\1 \2", t)
        # 分类
        if re.match(r"^第[一二三四五六七八九十]+章\s", t) or t in ("参考文献", "致谢", "致  谢"):
            out.append("# " + t)
        elif re.match(r"^\d+\.\d+\.\d+\s+\S", t) and len(t) < 40:
            out.append("### " + t)
        elif re.match(r"^\d+\.\d+\s+\S", t) and len(t) < 40:
            out.append("## " + t)
        elif re.match(r"^[1-5]\s+\S", t) and len(t) < 40:
            out.append("# 第%s章 %s" % (CN[t[0]], t[2:].strip()))
        else:
            out.append(t)
    md = "\n\n".join(out)
    for pat, rep in TOC_ALIGN + POST_REPL:
        md = re.sub(pat, rep, md, flags=re.M)
    open(os.path.join(HERE, "thesis_body.md"), "w", encoding="utf-8").write(md)
    print("wrote thesis_body.md, blocks:", len(out))


CN = {"1": "一", "2": "二", "3": "三", "4": "四", "5": "五"}

if __name__ == "__main__":
    main()
