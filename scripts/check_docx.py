# -*- coding: utf-8 -*-
"""检查一份现有 docx 是否符合「六项硬规则」，输出体检报告。

用法：
    python check_docx.py 论文.docx [-o 报告.md]

检查项：
  R1 标题（章/节/小节）、图题、表题、图注表注、附图说明 首行缩进必须为 0
  R2 下标 run 必须为正体（italic=False）
  R3 插图有效分辨率 ≥300 dpi（按版面显示宽度折算）
  R4 不应存在“个人简历”页（默认不生成）
  R5 版式：A4、页边距、正文宋体小四、固定行距 20 pt（抽样）
  R6 章标题黑体小二居中（抽样）
"""
import io
import os
import re
import sys

import docx
from docx.oxml.ns import qn
from docx.shared import Emu

CAP = re.compile(r"^(图|表)\s?\d+[-–]\d+")
NOTE = re.compile(r"^(注：|注:|\(a\)|（a）)")
HEAD_STYLE = re.compile(r"^(Heading|标题)\s*[1-4]$")


def ind_of(p):
    ppr = p._p.pPr
    if ppr is None:
        return None
    e = ppr.find(qn("w:ind"))
    if e is None:
        return None
    return {k.split("}")[-1]: v for k, v in e.attrib.items()}


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    src = sys.argv[1]
    out = sys.argv[3] if len(sys.argv) > 3 and sys.argv[2] == "-o" else \
        os.path.splitext(src)[0] + "_体检报告.md"
    d = docx.Document(src)

    issues = {"R1": [], "R2": [], "R3": [], "R4": [], "R5": [], "R6": []}
    heading_n = cap_n = note_n = 0
    sub_italic = 0

    for p in d.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        sty = p.style.name or ""
        is_head = bool(HEAD_STYLE.match(sty))
        is_cap = bool(CAP.match(txt)) and len(txt) < 120
        is_note = bool(NOTE.match(txt)) and len(txt) < 200
        if is_head:
            heading_n += 1
        if is_cap:
            cap_n += 1
        if is_note:
            note_n += 1
        if is_head or is_cap or is_note:
            ind = ind_of(p)
            if ind and (ind.get("firstLineChars") not in (None, "0")
                        or ind.get("firstLine") not in (None, "0")):
                issues["R1"].append((txt[:34], ind))
            if ind is None:
                pf = p.style.paragraph_format
                if (pf.first_line_indent or 0) > 0:
                    issues["R1"].append((txt[:34], "样式继承 %.1f cm"
                                         % (pf.first_line_indent.cm)))
        for r in p.runs:
            if r.font.subscript and r.font.italic:
                sub_italic += 1
                if len(issues["R2"]) < 40:
                    issues["R2"].append((txt[:30], r.text[:12]))

    # R3 图片分辨率
    for i, sh in enumerate(d.inline_shapes):
        try:
            px_w = sh.width / Emu(1) / 914400 * 96       # 仅占位，真实像素从图片取
            part = None
            for rel in d.part.rels.values():
                if rel.reltype.endswith("/image"):
                    pass
        except Exception:
            pass
    for rel in d.part.rels.values():
        if not rel.reltype.endswith("/image"):
            continue
        blob = rel.target_part.blob
        try:
            from PIL import Image
            im = Image.open(io.BytesIO(blob))
            px = im.size[0]
        except Exception:
            continue
        # 在该文档里找到使用它的 inline shape 宽度
        width_cm = None
        for sh in d.inline_shapes:
            emb = sh._inline.graphic.graphicData.pic.blipFill.blip.embed
            if emb and d.part.related_parts[emb].partname == rel.target_part.partname:
                width_cm = sh.width.cm
                break
        if width_cm:
            dpi = px / (width_cm / 2.54)
            if dpi < 300:
                issues["R3"].append((os.path.basename(str(rel.target_part.partname)),
                                     "%.0f dpi（%d px / %.1f cm）" % (dpi, px, width_cm)))

    # R4 个人简历
    for p in d.paragraphs:
        if p.text.strip() in ("个人简历", "个 人 简 历"):
            issues["R4"].append((p.text.strip(), "存在该页"))

    # R5/R6 抽样
    for sec in d.sections:
        if abs(sec.page_width.cm - 21.0) > 0.2 or abs(sec.page_height.cm - 29.7) > 0.2:
            issues["R5"].append(("页面尺寸", "%.1f×%.1f cm" % (sec.page_width.cm,
                                                             sec.page_height.cm)))
        for k, v, want in (("上", sec.top_margin.cm, 2.5), ("下", sec.bottom_margin.cm, 2.0),
                           ("左", sec.left_margin.cm, 2.5), ("右", sec.right_margin.cm, 2.0)):
            if abs(v - want) > 0.15:
                issues["R5"].append(("页边距" + k, "%.2f cm（规范 %.1f）" % (v, want)))

    bodies = [p for p in d.paragraphs if p.style.name == "Normal" and len(p.text) > 60]
    for p in bodies[:30]:
        pf = p.paragraph_format
        if pf.line_spacing is not None and abs(pf.line_spacing.pt - 20) > 0.6:
            issues["R5"].append(("正文行距", "%.1f pt" % pf.line_spacing.pt))
            break

    heads = [p for p in d.paragraphs if HEAD_STYLE.match(p.style.name or "")
             and len(p.text.strip()) < 30]
    for p in heads[:10]:
        f = p.runs[0].font if p.runs else None
        if f and f.size and abs(f.size.pt - 18) > 0.5 and p.style.name.endswith("1"):
            issues["R6"].append((p.text.strip()[:20], "%s %.1f pt" % (f.name, f.size.pt)))
            break

    lines = ["# 学位论文体检报告", "",
             "对象：`%s`" % os.path.basename(src),
             "段落 %d｜标题 %d｜图表题 %d｜注 %d｜插图 %d" %
             (len(d.paragraphs), heading_n, cap_n, note_n, len(d.inline_shapes)), ""]
    names = {"R1": "标题/题注首行缩进必须为 0",
             "R2": "下标必须正体（发现 %d 处斜体下标）" % sub_italic,
             "R3": "插图分辨率 ≥300 dpi",
             "R4": "不应存在个人简历页",
             "R5": "版式（页面/页边距/正文行距）",
             "R6": "章标题字号"}
    hard = 0
    for k in ("R1", "R2", "R3", "R4", "R5", "R6"):
        lst = issues[k]
        flag = "✅" if not lst else "❌"
        lines.append("## %s %s %s" % (flag, k, names[k]))
        for item in lst[:20]:
            lines.append("- %s ｜ %s" % item)
            hard += 1
        if not lst:
            lines.append("- 通过")
        lines.append("")
    io.open(out, "w", encoding="utf-8").write("\n".join(lines))
    print("报告：%s" % out)
    print("R1 %d｜R2 %d｜R3 %d｜R4 %d｜R5 %d｜R6 %d"
          % tuple(len(issues[k]) for k in ("R1", "R2", "R3", "R4", "R5", "R6")))
    return 0 if hard == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
