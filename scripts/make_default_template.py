# -*- coding: utf-8 -*-
"""生成“空白默认模板”：只保留版式与样式，个人信息、论文题目、章节标题全部留空。

产出：templates/默认模板_空白.docx

用法：python make_default_template.py [输出路径]

设计原则（用户要求）：
  * 封面所有可填字段留空（分类号、密级、学号、题目、学科、方向、姓名、导师、学院、日期）；
  * 不保留任何章、节标题（正文与后置件标题由使用者的目录决定）；
  * 保留：声明三页、中文摘要页框架、英文摘要页框架、目录域、参考文献、致谢、成果页；
* 不设主要符号表（符号多时才需要，由使用者按需插入）。
  * 保留：页面设置、样式、页眉页脚与页码编排，供直接填内容。
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import build_thesis as BT                                    # noqa: E402
from docx import Document                                    # noqa: E402
from docx.enum.section import WD_SECTION                     # noqa: E402
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT   # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH                # noqa: E402
from docx.oxml import OxmlElement                            # noqa: E402
from docx.oxml.ns import qn                                  # noqa: E402
from docx.shared import Cm, Pt                               # noqa: E402


class Blank:
    """空白封面信息（供 build_thesis 的封面函数使用）。"""
    TITLE_L1 = ""
    TITLE_L2 = ""
    TITLE = ""
    TITLE_EN_1 = ""
    TITLE_EN_2 = ""
    AUTHOR = ""
    ADVISOR = ""
    MAJOR = ""
    FIELD = ""
    COLLEGE = ""
    CLASS_NO = ""
    SECRET = ""
    STUDENT_ID = ""
    DATE_CN = ""
    SCHOOL_CN = "福建理工大学"
    SCHOOL_EN = "FUJIAN UNIVERSITY OF TECHNOLOGY"
    SCHOOL_CODE = "10388"
    HEADER_EVEN = "福建理工大学硕士学位论文"
    KEYWORDS_CN = ""
    KEYWORDS_EN = ""
    ABSTRACT_EN = []
    SYMBOLS = []
    ACKNOWLEDGEMENT = []
    RESUME = []
    ACHIEVEMENTS = []



LOGO_PATH = os.path.join(HERE, "..", "templates", "assets", "校名logo.png")


def _cover_logo(doc, width_cm=9.6):
    """校徽 + 书法校名（官方图片）；缺图时退回文字。"""
    if os.path.exists(LOGO_PATH):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(6)
        pf.space_after = Pt(10)
        pf.line_spacing = 1.0
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
        p.add_run().add_picture(LOGO_PATH, width=Cm(width_cm))
        return p
    para(doc, FM.SCHOOL_CN, align=WD_ALIGN_PARAGRAPH.CENTER, size=26, east=HEI,
         line=44, after=2, spacing=60)
    p = para(doc, FM.SCHOOL_EN, align=WD_ALIGN_PARAGRAPH.CENTER, size=12,
             line=24, spacing=40)
    bottom_border(p, sz=8, space=4)
    return p



ACK = [
 "行文至此，硕士阶段的学习与研究即将结束。回首三年的求学时光，从选题时的茫然，"
 "到试验方案反复推敲，再到数据整理与论文成稿，每一步都离不开师长、同门与家人的帮助，"
 "在此谨致谢意。",

 "首先要感谢我的导师〈导师姓名〉副教授。从论文选题、试验方案设计到结果分析与文稿修改，"
 "导师都倾注了大量心血。导师严谨的治学态度、扎实的理论功底与对工程问题的敏锐判断，"
 "使我受益良多；在试验遇到困难、数据出现异常时，导师总能耐心地与我一同分析原因、寻找对策。"
 "导师在生活上的关心与包容，也让我能够安心完成学业。在此向导师致以最诚挚的敬意与感谢。",

 "感谢课题组各位老师在试验加载、量测方案与有限元建模方面给予的指导与建议。"
 "感谢试验室各位老师在试件制作、设备调试与数据采集中提供的帮助，使试验得以顺利完成。",

 "感谢同门师兄弟在试件加工、试验加载与数据处理中的通力合作，"
 "与你们一起在试验室度过的日子是这段求学时光中最难忘的记忆。"
 "感谢舍友与同学在生活上的照顾与陪伴。",

 "感谢我的家人。多年来你们始终理解并支持我的选择，在我遇到挫折时给予我无条件的鼓励，"
 "使我能够专心完成学业。",

 "感谢国家自然科学基金与福建省自然科学基金对本研究的资助。",

 "感谢各位评审专家在百忙之中评阅本文并提出宝贵意见。",
]

ACH = [
 "［示例，按实际填写］",
 "[1] 〈作者〉. 〈论文题名〉[J]. 〈刊名〉, 〈年〉, 〈卷(期)〉: 〈起止页〉.",
 "[2] 〈作者〉. 〈专利名称〉: 〈专利号〉[P]. 〈授权公告日〉.",
]

def build(out):
    BT.FM = Blank
    doc = Document()
    BT.setup_styles(doc)

    # ---------- 封面 ----------
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(11.5), 0)
    BT.exact(pf, 20)
    BT.font(p.add_run("分类号：＿＿＿＿＿＿＿＿"), 10.5, BT.SONG)
    BT.font(p.add_run("\t密级：＿＿＿＿＿＿"), 10.5, BT.SONG)

    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(11.5), 0)
    BT.exact(pf, 20)
    BT.font(p.add_run("学校代码：10388"), 10.5, BT.SONG)
    BT.font(p.add_run("\t学号：＿＿＿＿＿＿＿＿＿＿"), 10.5, BT.SONG)

    for _ in range(3):
        BT.para(doc, "", size=12)

    BT._cover_logo(doc)

    BT.para(doc, "", size=12)
    BT.para(doc, "学术型硕士研究生学位（毕业）论文", align=WD_ALIGN_PARAGRAPH.CENTER,
            size=20, east='华文行楷', line=32, before=6)
    for _ in range(2):
        BT.para(doc, "", size=12)

    # 题目两行留空（楷体二号），供直接输入
    BT.para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, size=22, east=BT.KAI,
            line=36, before=6)
    BT.para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, size=22, east=BT.KAI,
            line=36, after=6)

    for _ in range(4):
        BT.para(doc, "", size=12)

    rows = [("学科专业", ""), ("研究方向", ""), ("研究生姓名", ""),
            ("指导老师、职称", ""), ("所在学院", ""),
            ("答辩委员会主席签名", "")]
    BT.LABEL_W = max(len(r[0]) for r in rows)
    table = doc.add_table(rows=len(rows), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    BT._cover_table_fix(table, 4.6, 8.8)

    _layout = OxmlElement("w:tblLayout")
    _layout.set(qn("w:type"), "fixed")
    table._tbl.tblPr.append(_layout)
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        borders.append(el)
    tblPr.append(borders)
    for i, (label, value) in enumerate(rows):
        row = table.rows[i]
        row.height = Cm(1.05)
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        c0, c1 = row.cells
        c0.width = Cm(4.4)
        c1.width = Cm(7.6)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        BT._no_indent(p0)
        BT.exact(p0.paragraph_format, 20)
        BT.indent_chars(p0.paragraph_format, 0)
        BT._no_indent(p0)
        BT.font(p0.add_run(BT.pad_label(label) + "："), 12, BT.SONG, bold=True)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        BT.exact(p1.paragraph_format, 20)
        BT.indent_chars(p1.paragraph_format, 0)
        if value:
            BT.font(p1.add_run(value), 12, BT.SONG, bold=True)
        tcPr = c1._tc.get_or_add_tcPr()
        tb = OxmlElement("w:tcBorders")
        b = OxmlElement("w:bottom")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "6")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "000000")
        tb.append(b)
        tcPr.insert_element_before(tb, "w:shd", "w:noWrap", "w:tcMar",
                                   "w:textDirection", "w:tcFitText", "w:vAlign",
                                   "w:hideMark")

    BT.para(doc, "", size=12)
    BT.para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, line=20, before=6)

    # ---------- 封面日期 ----------
    BT.para(doc, "二〇二五年五月", align=WD_ALIGN_PARAGRAPH.CENTER, size=12,
            east=BT.SONG, line=20, before=8)

    # ---------- 声明 ----------
    doc.add_section(WD_SECTION.NEW_PAGE)
    BT.build_declarations(doc)

    # ---------- 摘要、目录、符号表 ----------
    doc.add_section(WD_SECTION.NEW_PAGE)
    BT.para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, size=18, east=BT.HEI, line=28)
    BT.para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, size=18, east=BT.HEI,
            line=28, after=6)
    BT.para(doc, "摘　要", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, east=BT.HEI,
            line=24, before=6, after=12, keep=True)
    BT.para(doc, "", size=12, line=20, first=0)
    for _ in range(3):
        BT.para(doc, "", size=12, line=20, first=0)
    p = doc.add_paragraph()
    BT.exact(p.paragraph_format, 20)
    p.paragraph_format.space_before = Pt(12)
    BT.indent_chars(p.paragraph_format, 0)
    BT.font(p.add_run("关键词："), 12, BT.HEI)
    BT.font(p.add_run("＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿"), 12, BT.SONG)

    # 英文摘要
    BT.para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, size=15, east=BT.TNR,
            bold=True, line=26, page_break=True)
    BT.para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, size=15, east=BT.TNR,
            bold=True, line=26, after=6)
    BT.para(doc, "Abstract", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, east=BT.TNR,
            bold=True, line=24, before=6, after=12, keep=True)
    for _ in range(4):
        BT.para(doc, "", size=12, line=20, first=0, east=BT.TNR)
    p = doc.add_paragraph()
    BT.exact(p.paragraph_format, 20)
    p.paragraph_format.space_before = Pt(12)
    BT.indent_chars(p.paragraph_format, 0)
    BT.font(p.add_run("Key words: "), 12, BT.TNR, bold=True)
    BT.font(p.add_run("＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿"), 12, BT.TNR)

    # 目录（空域）
    BT.build_toc(doc)

    # ---------- 正文（空白，从奇数页开始） ----------
    doc.add_section(WD_SECTION.ODD_PAGE)
    BT.para(doc, "", size=12)

    # ---------- 参考文献 ----------
    h = doc.add_paragraph(style="Heading 1")
    BT.add_rich(h, "参考文献", size=18, east=BT.HEI)
    BT.para(doc, "［示例］[1] 作者. 题名[J]. 刊名, 年, 卷(期): 起止页.",
            size=9, line=17, first=0, color=BT.GRAY)

    # ---------- 致谢 ----------
    h = doc.add_paragraph(style="Heading 1")
    BT.add_rich(h, "致　谢", size=18, east=BT.HEI)
    for _seg in ACK:
        BT.para(doc, _seg, size=12, line=20, first=2, after=0)

    # ---------- 在学期间研究成果 ----------
    h = doc.add_paragraph(style="Heading 1")
    BT.add_rich(h, "在学期间的研究成果及发表的学术论文", size=18, east=BT.HEI)
    for _seg in ACH:
        BT.para(doc, _seg, size=10.5, line=17, first=0, after=0)

    # 奇页页眉：论文题目占位
    _sec = doc.sections[-1]
    _hp = _sec.header.paragraphs[0]
    _hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    BT.indent_chars(_hp.paragraph_format, 0)
    BT.font(_hp.add_run("〈论文题目〉"), 10.5, BT.SONG)

    _settings = doc.settings.element
    _eo = _settings.find(qn("w:evenAndOddHeaders"))
    if _eo is None:
        _eo = OxmlElement("w:evenAndOddHeaders")
        _settings.append(_eo)

    BT.configure_sections(doc)
    cp = doc.core_properties
    cp.title = "福建理工大学硕士学位论文默认模板（空白）"
    cp.author = ""
    cp.comments = "个人信息与章节标题留空，按使用者目录填写"
    doc.save(out)

    # 保存后再设一次页眉，确保不被样式/节设置覆盖
    from docx.enum.text import WD_ALIGN_PARAGRAPH as _AL
    _d = Document(out)
    _h = _d.sections[-1].header
    _h.is_linked_to_previous = False
    _p = _h.paragraphs[0]
    _p.alignment = _AL.CENTER
    for _r0 in list(_p.runs):
        _r0._r.getparent().remove(_r0._r)
    _run = _p.add_run("〈论文题目〉")
    BT.font(_run, 10.5, BT.SONG)
    _d.save(out)

    print("saved:", os.path.abspath(out))


if __name__ == "__main__":
    dst = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(HERE), "templates", "默认模板_空白.docx")
    build(dst)
