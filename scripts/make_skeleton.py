# -*- coding: utf-8 -*-
"""按用户目录生成学位论文骨架 docx（封面、声明、摘要位、目录域、符号表、章标题、后置件）。

用法：
    python make_skeleton.py <toc_user.txt> [输出.docx] [frontmatter.py]

说明：
  * toc_user.txt 每行一条：`1 绪论` / `1.1 研究背景` / `1.1.1 现状`，
    或以“参考文献/致谢/在学期间的研究成果及发表的学术论文”作为后置件；
  * 章标题自动写成“第X章 标题”（若原行已是“第一章”则保留）；
  * 骨架只出结构与格式，正文留给后续填写；目录域需在 Word 中按 F9 更新。
"""
import importlib.util
import io
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
sys.path.insert(0, HERE)

from docx import Document                                    # noqa: E402
from docx.enum.section import WD_SECTION                     # noqa: E402
from docx.shared import Pt                                   # noqa: E402

import build_thesis as BT                                    # noqa: E402

CN = "一二三四五六七八九十"
BACK = ("参考文献", "致谢", "致  谢", "在学期间的研究成果及发表的学术论文",
        "研究成果及发表的学术论文")   # 个人简历不列入默认后置件


def load_frontmatter(path=None):
    if path is None:
        path = os.path.join(SKILL, "templates", "frontmatter_template.py")
    spec = importlib.util.spec_from_file_location("fm_tpl", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def parse_toc(path):
    items = []
    for line in io.open(path, encoding="utf-8"):
        s = line.strip()
        if not s:
            continue
        m = re.match(r"^第?([一二三四五六七八九十\d]+)章?\s*(.+)$", s)
        if m and ("第" in s[:2] or re.match(r"^\d+\s", s)):
            n = m.group(1)
            num = CN.index(n) + 1 if n in CN else int(n)
            items.append((1, num, m.group(2).strip()))
            continue
        m = re.match(r"^(\d+)\.(\d+)\.(\d+)\s*(.+)$", s)
        if m:
            items.append((3, "%s.%s.%s" % m.group(1, 2, 3), m.group(4).strip()))
            continue
        m = re.match(r"^(\d+)\.(\d+)\s*(.+)$", s)
        if m:
            items.append((2, "%s.%s" % m.group(1, 2), m.group(3).strip()))
            continue
        items.append((1, None, s))
    return items


def build(toc_path, out, fm_path=None):
    BT.FM = load_frontmatter(fm_path)
    items = parse_toc(toc_path)

    doc = Document()
    BT.setup_styles(doc)

    BT.build_cover(doc)
    doc.add_section(WD_SECTION.NEW_PAGE)
    BT.build_declarations(doc)
    doc.add_section(WD_SECTION.NEW_PAGE)

    BT.build_abstract_cn(doc, ["（中文摘要待写：800~1000 字，含目的、方法、结果、结论；"
                               "不使用公式、图表，不标注引用文献。）"])
    BT.build_abstract_en(doc)
    BT.build_toc(doc)
    if BT.FM.SYMBOLS:
        BT.build_symbols(doc)
    doc.add_section(WD_SECTION.ODD_PAGE)

    first = True
    mandatory = ["参考文献", "致谢", "研究成果"]   # 个人简历按目录决定，默认不提示
    seen_back = []
    for level, num, text in items:
        if level == 1 and num is None:
            # 后置件：按目录原样出一级标题，只出一次
            for old in BACK:
                if old in text:
                    break
            if text in seen_back:
                continue
            seen_back.append(text)
            h = doc.add_paragraph(style="Heading 1")
            BT.add_rich(h, text, size=18, east=BT.HEI)
            continue
        if level == 1:
            title = ("第%s章 %s" % (CN[num - 1], text)) if num else text
            h = doc.add_paragraph(style="Heading 1")
            BT.add_rich(h, title, size=18, east=BT.HEI)
            if first:
                h.paragraph_format.page_break_before = False
                first = False
        elif level == 2:
            h = doc.add_paragraph(style="Heading 2")
            BT.add_rich(h, "%s %s" % (num, text), size=16, east=BT.HEI)
        else:
            h = doc.add_paragraph(style="Heading 3")
            BT.add_rich(h, "%s %s" % (num, text), size=15, east=BT.HEI)

    # 规范要求的后置件若目录里没有，只报告，不擅自添加（目录优先）
    have = "".join(items_text[2] for items_text in items)
    miss = [m for m in mandatory if m not in have]
    if miss:
        print("提示：目录中缺少规范要求的后置件：%s（是否补入请作者确认）" % "、".join(miss))

    BT.configure_sections(doc)
    cp = doc.core_properties
    cp.title = BT.FM.TITLE
    cp.author = BT.FM.AUTHOR.replace(" ", "")
    doc.save(out)
    print("saved:", os.path.abspath(out))


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(2)
    build(sys.argv[1],
          sys.argv[2] if len(sys.argv) > 2 else "骨架.docx",
          sys.argv[3] if len(sys.argv) > 3 else None)
