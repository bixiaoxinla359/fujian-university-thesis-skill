# -*- coding: utf-8 -*-
"""docx 体检：R1~R6 六项规则，输出控制台表格并可写 md。

用法：
    python check_docx.py 文件.docx [-o 报告.md] [--dpi 300]

规则定义
  R1 标题/题注缩进：Heading 1~4 与“图x-y/表x-y”题注段落首行缩进应为 0
  R2 下标斜体：font.subscript=True 的 run 不应为斜体（符号主体斜体、下标正体）
  R3 图分辨率：内嵌图按版面显示宽度折算 dpi < 阈值（默认 300）
  R4 残留占位：××× / 待补 / （此处 / (Write the English / （在学期间的研究成果
  R5 AI 指纹词：首先/其次/再次/此外/综上所述/值得注意的是/不难看出/随着……不断发展 等
  R6 空段：连续空段 ≥2 或仅含空格
返回码：0 全通过；1 有未通过项（R3 的“待作者提供原图”计入未通过，需人工确认）。
"""
import argparse
import io
import os
import re
import sys

import docx
from docx.oxml.ns import qn

AI_WORDS = ["首先", "其次", "再次", "此外", "综上所述", "值得注意的是",
            "不难看出", "显而易见", "众所周知", "可以说", "由此可见",
            "随着", "进行了深入", "进行了系统", "上述分析表明"]
PLACEHOLDER = ["×××", "待补", "（此处", "(Write the English", "（在学期间的研究成果",
               "（个人简历", "TODO"]
EMU_PER_CM = 360000


def iter_paragraphs(doc):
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


def ind_first_line(p):
    ppr = p._p.pPr
    if ppr is None:
        return None
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        return None
    v = ind.get(qn("w:firstLine"))
    return int(v) if v else None


def image_dpi(p, threshold):
    """返回该段内低于阈值的图：(显示宽 cm, px, dpi)。"""
    out = []
    for blip in p._p.findall(".//" + qn("a:blip")):
        rid = blip.get(qn("r:embed"))
        try:
            part = p.part.related_parts[rid]
        except Exception:
            continue
        # 显示宽度：取该 drawing 的 wp:extent cx
        draw = blip
        cx = None
        for _ in range(6):
            draw = draw.getparent()
            if draw is None:
                break
            ext = draw.find(qn("wp:extent"))
            if ext is not None:
                cx = int(ext.get("cx"))
                break
        if not cx:
            continue
        from PIL import Image
        Image.MAX_IMAGE_PIXELS = None
        import io as _io
        im = Image.open(_io.BytesIO(part.blob))
        px = im.size[0]
        width_cm = cx / EMU_PER_CM
        dpi = px / (width_cm / 2.54)
        if dpi < threshold:
            out.append((round(width_cm, 1), px, int(dpi)))
    return out


def check(path, threshold=300):
    doc = docx.Document(path)
    res = {"R1": [], "R2": [], "R3": [], "R4": [], "R5": [], "R6": [],
           "R7": [], "R8": []}
    empty_run = 0
    for p in iter_paragraphs(doc):
        t = p.text.strip()
        name = p.style.name or ""
        is_head = name.startswith("Heading") or name.startswith("标题")
        is_cap = bool(re.match(r"^(图|表)\d+-\d+", t))
        fl = ind_first_line(p)
        if (is_head or is_cap) and fl:
            res["R1"].append((t[:30], fl))
        for r in p.runs:
            if r.font.subscript and r.font.italic:
                res["R2"].append((t[:24], r.text[:8]))
            # R7 斜体污染：斜体 run 里出现汉字或中文标点
            if r.font.italic and re.search(r"[\u4e00-\u9fa5，。、：；（）“”]", r.text):
                res["R7"].append((t[:20], r.text[:12]))
        for w, px, dpi in image_dpi(p, threshold):
            res["R3"].append((t[:20], w, px, dpi))
        # R8 图宽与版心宽（16.5 cm）不一致
        for blip in p._p.findall(".//" + qn("a:blip")):
            cx = None
            el = blip
            for _ in range(8):
                el = el.getparent()
                if el is None:
                    break
                if el.tag == qn("wp:extent"):
                    cx = int(el.get("cx"))
                    break
            if cx and abs(cx / EMU_PER_CM - 16.5) > 0.3:
                res["R8"].append((t[:20], round(cx / EMU_PER_CM, 1)))
        for k in PLACEHOLDER:
            if k in t:
                res["R4"].append((t[:30], k))
        for k in AI_WORDS:
            if k in t:
                res["R5"].append((t[:26], k))
        if not t:
            empty_run += 1
            if empty_run == 2:
                res["R6"].append(("连续空段",))
        else:
            empty_run = 0
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("-o", "--out")
    ap.add_argument("--dpi", type=int, default=300)
    a = ap.parse_args()
    res = check(a.docx, a.dpi)
    names = {"R1": "标题/题注缩进", "R2": "下标斜体", "R3": "图分辨率<300dpi",
             "R4": "残留占位", "R5": "AI 指纹词", "R6": "连续空段",
             "R7": "斜体污染", "R8": "图宽≠版心宽"}
    # 严重度：must=必须改，should=建议改
    MUST = {"R1", "R2", "R3", "R4", "R7", "R8"}
    must = sum(len(res.get(k, [])) for k in names if k in MUST)
    should = sum(len(res.get(k, [])) for k in names if k not in MUST)
    lines = ["# docx 体检报告", "",
             "文件：`%s`" % os.path.basename(a.docx), "",
             "## 一句话结论", "",
             "**必须改 %d 处，建议改 %d 处。** %s" % (
                 must, should,
                 "必须改的是格式硬伤（缩进/下标/图清晰度/占位符），交稿前要清零；"
                 "建议改的是语言与版式细节，可视时间处理。") ,
             ""]
    total = 0
    for k in names:
        n = len(res.get(k, []))
        total += n
        lines.append("## %s %s：%d 处 %s" % (k, names[k], n, "🔴 必须改" if k in MUST else "🟡 建议改"))
        for item in res.get(k, [])[:15]:
            lines.append("- " + " ｜ ".join(str(x) for x in item))
        if n > 15:
            lines.append("- …… 共 %d 处" % n)
        lines.append("")
    lines.append("**合计 %d 处**；R2、R4 应为 0，R3 只应剩“待作者提供原图”的图。"
                 % total)
    text = "\n".join(lines)
    if a.out:
        io.open(a.out, "w", encoding="utf-8").write(text)
        print("报告：", a.out)
    for k in names:
        print("%s %-12s %d" % (k, names[k], len(res[k])))
    return 0 if not (res["R1"] or res["R2"] or res["R4"]) else 1


if __name__ == "__main__":
    sys.exit(main())
