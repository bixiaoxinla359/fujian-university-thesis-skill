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

import build_thesis as BT

ACK_TEXT = [
 "行文至此，硕士阶段的学习与研究即将结束。回首三年的求学时光，从选题时的茫然，"
 "到试验方案反复推敲，再到数据整理与论文成稿，每一步都离不开师长、同门与家人的帮助，在此谨致谢意。",
 "首先要感谢我的导师〈导师姓名〉副教授。从论文选题、试验方案设计到结果分析与文稿修改，"
 "导师都倾注了大量心血。导师严谨的治学态度、扎实的理论功底与对工程问题的敏锐判断，使我受益良多；"
 "在试验遇到困难、数据出现异常时，导师总能耐心地与我一同分析原因、寻找对策。"
 "导师在生活上的关心与包容，也让我能够安心完成学业。在此向导师致以最诚挚的敬意与感谢。",
 "感谢课题组各位老师在试验加载、量测方案与有限元建模方面给予的指导与建议。"
 "感谢试验室各位老师在试件制作、设备调试与数据采集中提供的帮助，使试验得以顺利完成。",
 "感谢同门师兄弟在试件加工、试验加载与数据处理中的通力合作，"
 "与你们一起在试验室度过的日子是这段求学时光中最难忘的记忆。感谢舍友与同学在生活上的照顾与陪伴。",
 "感谢我的家人。多年来你们始终理解并支持我的选择，在我遇到挫折时给予我无条件的鼓励，使我能够专心完成学业。",
 "感谢国家自然科学基金与福建省自然科学基金对本研究的资助。",
 "感谢各位评审专家在百忙之中评阅本文并提出宝贵意见。",
]
                                    # noqa: E402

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
    if BT.FM.SYMBOLS and any("符号表" in it[2] for it in items):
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
            if "致谢" in text:
                for _seg in ACK_TEXT:
                    BT.para(doc, _seg, size=12, line=20, first=2)
            elif "参考文献" in text:
                BT.para(doc, "［示例］[1] 作者. 题名[J]. 刊名, 年, 卷(期): 起止页.",
                        size=9, line=17, first=0, color=BT.GRAY)
            elif "成果" in text:
                BT.para(doc, "［示例，按实际填写］", size=10.5, line=17, first=0,
                        color=BT.GRAY)
                BT.para(doc, "[1] 〈作者〉. 〈论文题名〉[J]. 〈刊名〉, 〈年〉, 〈卷(期)〉: 〈起止页〉.",
                        size=10.5, line=17, first=0)
                BT.para(doc, "[2] 〈作者〉. 〈专利名称〉: 〈专利号〉[P]. 〈授权公告日〉.",
                        size=10.5, line=17, first=0)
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

    _h = doc.sections[-1].header
    _h.is_linked_to_previous = False
    _hp = _h.paragraphs[0]
    _hp.alignment = 1
    for _r in list(_hp.runs):
        _r._r.getparent().remove(_r._r)
    BT.font(_hp.add_run(BT.FM.TITLE), 10.5, BT.SONG)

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
