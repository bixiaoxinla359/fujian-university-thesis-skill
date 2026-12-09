# -*- coding: utf-8 -*-
"""生成《福建理工大学硕士学位论文》定稿 docx。

用法：python build/build_thesis.py [输出路径]
流程：setup_styles → 封面 → 声明 → 中英文摘要 → 目录 → 符号表 → 正文
      → 参考文献 → 致谢 → 在学期间研究成果
"""
import io
import json
import os
import re
import sys

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import frontmatter as FM                                    # noqa: E402

SONG, HEI, KAI, TNR = "宋体", "黑体", "楷体", "Times New Roman"
GRAY = RGBColor(0x59, 0x59, 0x59)

PAGE_W, PAGE_H = Cm(21.0), Cm(29.7)
M_TOP, M_BOT, M_LEFT, M_RIGHT = Cm(2.5), Cm(2.0), Cm(2.5), Cm(2.0)
TEXT_W = Cm(16.5)
TEXT_TW = 9354

TABLE_KEEP_TOGETHER = False   # 表格是否强制同页（默认否：允许跨页、表头重复）
BODY_SIZE = 12          # 小四
CAP_SIZE = 10.5         # 五号
NOTE_SIZE = 9           # 小五
REF_SIZE = 10.5         # 五号
REF_LINE = 17           # 参考文献固定行距 17 磅


# ===========================================================================
# 基础工具
# ===========================================================================

LABEL_W = None          # 封面标签统一宽度（字符单元），由 _set_label_width 设定


def _set_label_width(labels):
    global LABEL_W
    LABEL_W = max(len(x) for x in labels) + 2


def pad_label(label):
    """在字与字之间插入全角空格，使所有标签等宽且间隙均匀（冒号随标签后）。"""
    n = len(label)
    if n <= 1 or not LABEL_W:
        return label
    gaps = n - 1
    total = LABEL_W - n
    if total <= 0:
        return label
    base, rem = divmod(total, gaps)
    sizes = [base] * gaps
    for i in range(rem):
        sizes[(i * gaps) // rem] += 1
    out = []
    for i, ch in enumerate(label):
        out.append(ch)
        if i < gaps:
            out.append("\u3000" * sizes[i])
    return "".join(out)

def _cover_table_fix(table, label_w=8.0, value_w=6.4):
    """封面信息表：固定布局、列宽、单元格边距归零。"""
    tblPr = table._tbl.tblPr
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    tw = OxmlElement("w:tblW")
    tw.set(qn("w:w"), str(int((label_w + value_w) * 567)))
    tw.set(qn("w:type"), "dxa")
    tblPr.append(tw)
    mar = OxmlElement("w:tblCellMar")
    for side in ("left", "right", "top", "bottom"):
        el = OxmlElement("w:" + side)
        el.set(qn("w:w"), "0")
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)
    for j, w in enumerate((label_w, value_w)):
        table.columns[j].width = Cm(w)


def _no_indent(p):
    """显式写 0（不是删属性）：删掉 w:ind 会回落到样式的 2 字符。"""
    p.paragraph_format.first_line_indent = Pt(0)
    if p._p.pPr is None:
        return
    ind = p._p.pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        p._p.pPr.append(ind)
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:firstLineChars"), "0")


def _track_label(run, n_chars, total_units=None):
    """按目标总宽（字符单元）设置字符间距，使 N 个字均匀铺满。"""
    if total_units is None:
        total_units = LABEL_W
    if n_chars <= 1:
        return
    twips = int((total_units - n_chars) * 280 / (n_chars - 1))
    rpr = run._element.get_or_add_rPr()
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:val"), str(max(twips, 0)))
    rpr.append(sp)


LABEL_W = 12

def set_rfonts(rpr, east=SONG, ascii_font=TNR):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        if rf.get(qn("w:" + attr)) is not None:
            del rf.attrib[qn("w:" + attr)]
    rf.set(qn("w:ascii"), ascii_font)
    rf.set(qn("w:hAnsi"), ascii_font)
    rf.set(qn("w:cs"), ascii_font)
    rf.set(qn("w:eastAsia"), east)


def font(run, size=BODY_SIZE, east=SONG, bold=None, italic=None, color=None,
         ascii_font=TNR, spacing=None):
    run.font.name = ascii_font
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    set_rfonts(rpr, east, ascii_font)
    if spacing is not None:
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(spacing))
        rpr.append(sp)


def exact(pf, pt=20.0):
    pf.line_spacing = Pt(pt)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY


def indent_chars(pf, chars, size=BODY_SIZE):
    ppr = pf._element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    if chars:
        ind.set(qn("w:firstLineChars"), str(int(chars * 100)))
        ind.set(qn("w:firstLine"), str(int(chars * size * 20)))
    else:
        ind.set(qn("w:firstLine"), "0")
        ind.set(qn("w:firstLineChars"), "0")


def bottom_border(p, sz=6, space=1):
    ppr = p._p.get_or_add_pPr()
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        ppr.append(pbdr)
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), str(sz))
    b.set(qn("w:space"), str(space))
    b.set(qn("w:color"), "000000")
    pbdr.append(b)


def para(doc_or_cell, text="", *, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=BODY_SIZE,
         east=SONG, bold=False, italic=False, color=None, before=0, after=0,
         line=20.0, first=0, keep=False, page_break=False, ascii_font=TNR,
         spacing=None, style=None):
    p = (doc_or_cell.add_paragraph(style=style) if style
         else doc_or_cell.add_paragraph())
    pf = p.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    exact(pf, line)
    pf.keep_with_next = keep
    pf.widow_control = False
    if page_break:
        pf.page_break_before = True
    if first is not None:
        indent_chars(pf, first, size)
    if text:
        add_rich(p, text, size=size, east=east, bold=bold, italic=italic,
                 color=color, ascii_font=ascii_font, spacing=spacing)
    return p


TOKEN = re.compile(r"~([^~]{1,12})~|\^([^\^]{1,40})\^")
SENT_TILDE = "\ue001"          # 区间波浪号的临时替身
RANGE_TILDE = re.compile(r"(?<=[\d%％])~(?=[\d%％])")


def protect_ranges(text):
    """把数值区间的 ~ 换成哨兵，避免被当成下标标记。"""
    return RANGE_TILDE.sub(SENT_TILDE, text)


def restore_ranges(text):
    return text.replace(SENT_TILDE, "~")


def add_rich(p, text, size=BODY_SIZE, east=SONG, bold=False, italic=False,
             color=None, ascii_font=TNR, spacing=None):
    """写入含 ~下标~ 与 ^上标^ 标记的富文本；数值区间的 ~ 保持原样。"""
    text = protect_ranges(text)
    pos = 0
    for m in TOKEN.finditer(text):
        if m.start() > pos:
            r = p.add_run(restore_ranges(text[pos:m.start()]))
            font(r, size, east, bold, italic, color, ascii_font, spacing)
        r = p.add_run(restore_ranges(m.group(1) if m.group(1) is not None else m.group(2)))
        if m.group(1) is not None:                 # 下标一律正体（规范 §11.6）
            font(r, size, east, bold, False, color, ascii_font, spacing)
        else:
            font(r, size, east, bold, italic, color, ascii_font, spacing)
        if m.group(1) is not None:
            r.font.subscript = True
        else:
            r.font.superscript = True
        pos = m.end()
    if pos < len(text):
        r = p.add_run(restore_ranges(text[pos:]))
        font(r, size, east, bold, italic, color, ascii_font, spacing)
    return p


# ===========================================================================
# 样式
# ===========================================================================
def style_base(style, east, size, bold=False, align=None, before=0, after=0,
               line=20.0, first=0, page_break=False, keep=False, outline=None):
    f = style.font
    f.name = TNR
    f.size = Pt(size)
    f.bold = bold
    f.italic = False
    f.color.rgb = RGBColor(0, 0, 0)
    set_rfonts(style.element.get_or_add_rPr(), east, TNR)
    pf = style.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    exact(pf, line)
    pf.left_indent = Cm(0)
    pf.right_indent = Cm(0)
    pf.first_line_indent = Cm(0)
    pf.keep_with_next = keep
    pf.page_break_before = page_break
    pf.widow_control = False
    if first:
        indent_chars(pf, first, size)
    else:
        indent_chars(pf, 0, size)
    if outline is not None:
        ppr = style.element.get_or_add_pPr()
        ol = ppr.find(qn("w:outlineLvl"))
        if ol is None:
            ol = OxmlElement("w:outlineLvl")
            ppr.append(ol)
        ol.set(qn("w:val"), str(outline))


def add_toc_style(doc, level, indent_chars_):
    xml = (
        '<w:style %s w:type="paragraph" w:styleId="TOC%d">'
        '<w:name w:val="toc %d"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
        '<w:uiPriority w:val="39"/><w:unhideWhenUsed/>'
        '<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="%d"/></w:tabs>'
        '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>'
        '<w:ind w:left="%d" w:leftChars="%d" w:firstLine="0" w:firstLineChars="0"/>'
        '<w:jc w:val="left"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>'
        % (nsdecls("w"), level, level, TEXT_TW,
           int(indent_chars_ * 240), int(indent_chars_ * 100),
           TNR, TNR, SONG, TNR)
    )
    doc.styles.element.append(parse_xml(xml))


def setup_styles(doc):
    defaults = doc.styles.element.find(qn("w:docDefaults"))
    rpr = defaults.find(qn("w:rPrDefault")).find(qn("w:rPr"))
    set_rfonts(rpr, SONG, TNR)
    for tag, val in (("w:sz", "24"), ("w:szCs", "24")):
        el = rpr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rpr.append(el)
        el.set(qn("w:val"), val)
    ppr = defaults.find(qn("w:pPrDefault")).find(qn("w:pPr"))
    sp = ppr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        ppr.append(sp)
    sp.set(qn("w:before"), "0")
    sp.set(qn("w:after"), "0")
    sp.set(qn("w:line"), "400")
    sp.set(qn("w:lineRule"), "exact")

    style_base(doc.styles["Normal"], SONG, BODY_SIZE, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
               first=2)
    # 章标题：黑体小二，居中，段后 33 磅（规范 30~36）
    style_base(doc.styles["Heading 1"], HEI, 18, align=WD_ALIGN_PARAGRAPH.CENTER,
               before=12, after=33, line=32, page_break=True, keep=True, outline=0)
    style_base(doc.styles["Heading 2"], HEI, 16, align=WD_ALIGN_PARAGRAPH.LEFT,
               before=12, after=21, line=28, keep=True, outline=1)
    style_base(doc.styles["Heading 3"], HEI, 15, align=WD_ALIGN_PARAGRAPH.LEFT,
               before=6, after=12, line=26, keep=True, outline=2)
    style_base(doc.styles["Heading 4"], HEI, 12, align=WD_ALIGN_PARAGRAPH.LEFT,
               before=3, after=6, line=20, keep=True, outline=3)
    for lvl, ind in ((1, 0), (2, 1), (3, 2)):
        add_toc_style(doc, lvl, ind)

    cap = doc.styles.add_style("图表题", 1)
    style_base(cap, SONG, CAP_SIZE, align=WD_ALIGN_PARAGRAPH.CENTER, line=18)
    cap.base_style = doc.styles["Normal"]

    note = doc.styles.add_style("图表注", 1)
    style_base(note, SONG, NOTE_SIZE, align=WD_ALIGN_PARAGRAPH.JUSTIFY, line=14)
    note.base_style = doc.styles["Normal"]

    ref = doc.styles.add_style("参考文献", 1)
    style_base(ref, SONG, REF_SIZE, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
               before=3, line=REF_LINE)
    ref.base_style = doc.styles["Normal"]
    ref.paragraph_format.left_indent = Cm(0.85)
    ref.paragraph_format.first_line_indent = Cm(-0.85)


# ===========================================================================
# 封面
# ===========================================================================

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
    _cover_logo(doc)
    return p


def build_cover(doc):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(11.5), WD_TAB_ALIGNMENT.LEFT)
    exact(pf, 20)
    indent_chars(pf, 0)
    font(p.add_run("分类号：%s" % FM.CLASS_NO), 10.5, SONG)
    font(p.add_run("\t密级：%s" % FM.SECRET), 10.5, SONG)

    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(11.5), WD_TAB_ALIGNMENT.LEFT)
    exact(pf, 20)
    indent_chars(pf, 0)
    font(p.add_run("学校代码：%s" % FM.SCHOOL_CODE), 10.5, SONG)
    font(p.add_run("\t学号：%s" % FM.STUDENT_ID), 10.5, SONG)

    for _ in range(3):
        para(doc, "", size=12)

    _cover_logo(doc)

    para(doc, "", size=12)
    para(doc, "学术型硕士研究生学位（毕业）论文", align=WD_ALIGN_PARAGRAPH.CENTER,
         size=20, east='华文行楷', line=32, before=6)
    for _ in range(2):
        para(doc, "", size=12)

    for _i, _t in enumerate((FM.TITLE_L1, FM.TITLE_L2)):
        _p = para(doc, _t, align=WD_ALIGN_PARAGRAPH.CENTER, size=22, east=KAI,
                  line=36, before=6 if _i == 0 else 0,
                  after=6 if _i == 1 else 0)
        for _r in _p.runs:
            _r.font.bold = True
            _r.font.underline = True

    for _ in range(4):
        para(doc, "", size=12)

    rows = [("学科专业", FM.MAJOR), ("研究方向", FM.FIELD), ("研究生姓名", FM.AUTHOR),
            ("指导老师、职称", FM.ADVISOR), ("所在学院", FM.COLLEGE),
            ("答辩委员会主席签名", "")]
    global LABEL_W
    LABEL_W = max(len(r[0]) for r in rows)
    _ROWS = rows
    table = doc.add_table(rows=len(rows), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _cover_table_fix(table, 4.6, 8.8)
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
        _no_indent(p0)      # 首尾对齐：靠分散对齐实现

        exact(p0.paragraph_format, 20)
        indent_chars(p0.paragraph_format, 0)
        font(p0.add_run(pad_label(label) + "："), 12, SONG, bold=True)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        exact(p1.paragraph_format, 20)
        indent_chars(p1.paragraph_format, 0)
        if value:
            font(p1.add_run(value), 12, SONG, bold=True)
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

    para(doc, "", size=12)
    para(doc, FM.DATE_CN, align=WD_ALIGN_PARAGRAPH.CENTER, size=14, line=20,
         before=6)


# ===========================================================================
# 声明页
# ===========================================================================
def _sign(doc, before=18):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
    exact(pf, 20)
    pf.space_before = Pt(before)
    font(p.add_run("研究生本人签名：＿＿＿＿＿＿＿＿"), 12, SONG)
    font(p.add_run("\t签字日期：　　　年　　月　　日"), 12, SONG)

    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(9.0), WD_TAB_ALIGNMENT.LEFT)
    exact(pf, 20)
    pf.space_before = Pt(12)
    font(p.add_run("研究生导师签名：＿＿＿＿＿＿＿＿"), 12, SONG)
    font(p.add_run("\t签字日期：　　　年　　月　　日"), 12, SONG)


def build_declarations(doc):
    def title(text, pb=False):
        para(doc, text, size=14, east=HEI, before=12, after=12, line=20,
             keep=True, page_break=pb, align=WD_ALIGN_PARAGRAPH.LEFT)

    def body(text):
        para(doc, text, size=12, line=20, first=2, after=6)

    title("一  遵守学术行为规范承诺")
    body("本人已熟知并愿意自觉遵守《福建理工大学研究生培养与学位授予工作中学术规范实施办法》"
         "的所有内容，承诺所提交的毕业和学位论文是终稿，不存在学术造假或学术不端行为，"
         "且论文的纸质版与电子版内容完全一致。")
    _sign(doc)

    title("二  独创性声明")
    body("本人声明所呈交的学位论文是本人在导师指导下进行的研究工作及取得的研究成果。"
         "除了文中特别加以标注和致谢的地方外，论文中不包含其他人已经发表或撰写过的研究成果，"
         "也不包含为获得 福建理工大学 或其他教育机构的学位或证书而使用过的材料。"
         "与我一同工作的同志对本研究所做的任何贡献均已在论文中作了明确的说明并表示谢意。")
    _sign(doc)

    title("三  关于论文使用授权的说明", pb=True)
    body("本学位论文作者完全了解 福建理工大学 有权保留并向国家有关部门或机构送交本论文的"
         "复印件和磁盘，允许论文被查阅和借阅。本人授权 福建理工大学 可以将学位论文的全部或"
         "部分内容编入有关数据库进行检索和传播，可以采用影印、缩印或扫描等复制手段保存、"
         "汇编学位论文。")
    body("本学位论文属于（必须在以下相应方框内打“√”，否则一律按“公开论文”处理）：")
    para(doc, "1、保密论文：□本学位论文属于保密，在　　　　　年解密后适用本授权书。",
         size=12, line=20, first=2)
    para(doc, "2、限制级论文：□本学位论文属于延迟公开，在　　　　　年公开后适用本授权书。",
         size=12, line=20, first=2)
    para(doc, "3、公开论文：□本学位论文不属于保密和延迟公开范围，适用本授权书。",
         size=12, line=20, first=2, after=6)
    _sign(doc, before=30)


# ===========================================================================
# 摘要
# ===========================================================================
def build_abstract_cn(doc, abstract):
    para(doc, FM.TITLE_L1, align=WD_ALIGN_PARAGRAPH.CENTER, size=18, east=HEI,
         line=28, keep=True)
    para(doc, FM.TITLE_L2, align=WD_ALIGN_PARAGRAPH.CENTER, size=18, east=HEI,
         line=28, after=6, keep=True)
    para(doc, "摘　要", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, east=HEI,
         line=24, before=6, after=12, keep=True, first=0)
    for seg in abstract:
        para(doc, seg, size=BODY_SIZE, line=20, first=0, after=0)
    p = doc.add_paragraph()
    exact(p.paragraph_format, 20)
    p.paragraph_format.space_before = Pt(12)
    indent_chars(p.paragraph_format, 0)
    font(p.add_run("关键词："), BODY_SIZE, HEI)
    font(p.add_run(FM.KEYWORDS_CN), BODY_SIZE, SONG)


def build_abstract_en(doc):
    para(doc, FM.TITLE_EN_1, align=WD_ALIGN_PARAGRAPH.CENTER, size=15, east=TNR,
         bold=True, line=26, keep=True, page_break=True)
    para(doc, FM.TITLE_EN_2, align=WD_ALIGN_PARAGRAPH.CENTER, size=15, east=TNR,
         bold=True, line=26, after=6, keep=True)
    para(doc, "Abstract", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, east=TNR,
         bold=True, line=24, before=6, after=12, keep=True)
    for seg in FM.ABSTRACT_EN:
        para(doc, seg, size=BODY_SIZE, line=20, first=0, east=TNR)
    p = doc.add_paragraph()
    exact(p.paragraph_format, 20)
    p.paragraph_format.space_before = Pt(12)
    indent_chars(p.paragraph_format, 0)
    font(p.add_run("Key words: "), BODY_SIZE, TNR, bold=True)
    font(p.add_run(FM.KEYWORDS_EN), BODY_SIZE, TNR)


# ===========================================================================
# 目录
# ===========================================================================
def build_toc(doc):
    para(doc, "目　录", align=WD_ALIGN_PARAGRAPH.CENTER, size=16, east=HEI,
         line=24, before=6, after=18, keep=True, page_break=True)
    p = doc.add_paragraph()
    exact(p.paragraph_format, 20)
    indent_chars(p.paragraph_format, 0)
    r = p.add_run()
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "begin")
    fld.set(qn("w:dirty"), "true")
    r._r.append(fld)
    r = p.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    r._r.append(instr)
    r = p.add_run()
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "separate")
    r._r.append(fld)
    r = p.add_run("（目录：在 Word 中全选后按 F9 可更新页码）")
    font(r, 12, SONG, color=GRAY)
    r = p.add_run()
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "end")
    r._r.append(fld)


# ===========================================================================
# 主要符号表
# ===========================================================================
def build_symbols(doc):
    para(doc, "主要符号表", align=WD_ALIGN_PARAGRAPH.CENTER, size=16, east=HEI,
         line=24, before=6, after=12, keep=True, page_break=True)
    header = ["符号", "含　义", "单　位"]
    n = len(FM.SYMBOLS)
    table = doc.add_table(rows=1 + n, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        borders.append(el)
    tblPr.append(borders)
    widths = [Cm(3.2), Cm(9.4), Cm(3.4)]
    for j, h in enumerate(header):
        c = table.rows[0].cells[j]
        c.width = widths[j]
        pp = c.paragraphs[0]
        pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        exact(pp.paragraph_format, 18)
        indent_chars(pp.paragraph_format, 0)
        pp.paragraph_format.space_before = Pt(1)
        pp.paragraph_format.space_after = Pt(1)
        font(pp.add_run(h), CAP_SIZE, SONG)
        cell_bottom_border(c, sz=6)
    table.rows[0]._tr.get_or_add_trPr().append(
        parse_xml('<w:tblHeader %s/>' % nsdecls("w")))
    for i, (sym, mean, unit) in enumerate(FM.SYMBOLS):
        row = table.rows[i + 1]
        row.height = Cm(0.62)
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for j, txt in enumerate((sym, mean, unit)):
            c = row.cells[j]
            c.width = widths[j]
            pp = c.paragraphs[0]
            pp.alignment = (WD_ALIGN_PARAGRAPH.LEFT if j == 1
                            else WD_ALIGN_PARAGRAPH.CENTER)
            exact(pp.paragraph_format, 16)
            indent_chars(pp.paragraph_format, 0)
            pp.paragraph_format.space_before = Pt(0)
            pp.paragraph_format.space_after = Pt(0)
            if j == 0:
                add_rich(pp, txt, size=CAP_SIZE)
            else:
                font(pp.add_run(txt), CAP_SIZE, SONG)


# ===========================================================================
# 图表
# ===========================================================================
def table_borders(table, sz_outer=12, sz_inner=6):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge, val, sz in (("top", "single", sz_outer), ("bottom", "single", sz_outer),
                          ("left", "none", 0), ("right", "none", 0),
                          ("insideH", "none", 0), ("insideV", "none", 0)):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)


def cell_bottom_border(cell, sz=6):
    tcPr = cell._tc.get_or_add_tcPr()
    tb = OxmlElement("w:tcBorders")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), str(sz))
    b.set(qn("w:space"), "0")
    b.set(qn("w:color"), "000000")
    tb.append(b)
    tcPr.insert_element_before(tb, "w:shd", "w:noWrap", "w:tcMar",
                               "w:textDirection", "w:tcFitText", "w:vAlign",
                               "w:hideMark")


def col_widths(tid, ncol, header, spec):
    """按表给出列宽（cm），总宽 16.5 cm。"""
    over = {
        "t00": [3.5, 1.25, 1.15, 1.35, 1.75, 1.8, 1.25, 1.45, 1.5, 1.5],
        "t01": [2.9, 1.6, 1.7, 2.3, 2.3, 2.3, 1.9, 1.5],
        "t02": [1.15, 1.3, 1.3, 1.4, 1.2, 1.55, 1.55, 1.2, 1.2, 1.4, 1.5, 1.25],
        "t03": [4.6, 3.9, 4.0, 4.0],
        "t04": [4.8, 3.9, 3.9, 3.9],
        "t05": [2.6, 1.1, 1.1, 1.1, 1.1, 1.1, 1.15, 1.3, 1.3, 1.15, 0.8, 1.5, 0.85],
        "t06": [1.2, 1.3, 1.3, 1.4, 1.3, 1.5, 1.5, 1.2, 1.2, 1.5, 1.6, 1.4, 1.4],
        "t07": [2.9, 1.6, 1.7, 2.3, 2.3, 2.3, 1.9, 1.5],
        "t08": [2.3, 1.2, 1.2, 1.2, 1.2, 1.2, 1.3, 1.5, 1.5, 0.9, 0.95, 0.9, 1.35],
        "t09": [3.0, 7.5, 6.0],
        "t10": [2.2, 4.6, 6.4, 3.3],
        "t11": [3.2, 5.4, 7.9],
        "t12": [1.9, 1.5, 2.0, 2.1, 1.5, 2.0, 2.1, 1.15, 1.6, 1.65],
        "t13": [1.35, 1.35, 1.35, 1.35, 1.35, 1.35, 1.35, 1.35, 1.5, 1.5, 1.1],
        "t14": [3.9, 2.0, 2.4, 2.4, 5.6],
        "t15": [3.9, 2.0, 2.4, 3.0, 5.0],
        "t16": [2.4, 1.4, 2.6, 2.6, 4.0, 1.6],
        "t17": [1.35, 1.95, 0.8, 1.95, 1.95, 0.6, 1.25, 1.25, 1.15, 0.95, 1.2, 1.0, 1.3],
        "t18": [1.5, 1.9, 5.9, 1.8, 1.4, 1.5, 1.9],
    }
    if tid in over:
        w = over[tid]
        if len(w) == ncol:
            tot = sum(w)
            return [x * 16.5 / tot for x in w]
    first = 3.4 if ncol <= 8 else 2.6
    rest = (16.5 - first) / (ncol - 1)
    return [first] + [rest] * (ncol - 1)

def add_table(doc, tid):
    import tables_def as TD
    spec = TD.get(tid)
    caption = spec["caption"]
    header = spec["header"]
    body = spec["rows"]
    note = spec.get("note") or ""
    size = spec.get("size", CAP_SIZE)

    # 表题（表上方，居中，五号）
    para(doc, caption, style="图表题", align=WD_ALIGN_PARAGRAPH.CENTER,
         before=12, after=3, line=18, keep=True)

    ncol = len(header)
    table = doc.add_table(rows=1 + len(body), cols=ncol)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table_borders(table)
    widths = col_widths(tid, ncol, header, spec)
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side, val in (("left", 28), ("right", 28), ("top", 14), ("bottom", 14)):
        el = OxmlElement("w:" + side)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    for j, w in enumerate(widths):
        table.columns[j].width = Cm(w)
    # 表头
    hdr = table.rows[0]
    hdr.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    for j, h in enumerate(header):
        c = hdr.cells[j]
        c.width = Cm(widths[j])
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        exact(p.paragraph_format, size * 1.35)
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(1.5)
        indent_chars(p.paragraph_format, 0)
        add_rich(p, h, size=size)
        cell_bottom_border(c, sz=6)
    trPr = hdr._tr.get_or_add_trPr()
    trPr.append(parse_xml('<w:tblHeader %s/>' % nsdecls("w")))

    for i, rowdata in enumerate(body):
        row = table.rows[i + 1]
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        if isinstance(rowdata, str):                       # 分组行
            merged = row.cells[0]
            for j in range(1, ncol):
                merged = merged.merge(row.cells[j])
            p = merged.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            exact(p.paragraph_format, size * 1.35)
            indent_chars(p.paragraph_format, 0)
            font(p.add_run(rowdata), size, SONG, bold=False)
            continue
        for j, val in enumerate(rowdata[:ncol]):
            c = row.cells[j]
            c.width = Cm(widths[j])
            # 单元格内容一律水平居中、垂直居中（用户要求：表内不许左对齐）
            tcPr = c._tc.get_or_add_tcPr()
            if tcPr.find(qn("w:vAlign")) is None:
                v = OxmlElement("w:vAlign")
                v.set(qn("w:val"), "center")
                tcPr.append(v)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            exact(p.paragraph_format, size * 1.35)
            indent_chars(p.paragraph_format, 0)
            add_rich(p, str(val), size=size)

    # 表格允许跨页时不要靠“与下段同页”硬拼（用户要求：不勾孤行控制/与下段同页）
    if not TABLE_KEEP_TOGETHER:
        for row in table.rows:
            for cell in row.cells:
                for pp in cell.paragraphs:
                    pp.paragraph_format.keep_with_next = False

    if note:
        para(doc, note, style="图表注", before=3, after=12, line=14, first=0)
    else:
        para(doc, "", size=6, line=6, after=6)
    return table


def add_figure(doc, path, caption):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)
    pf.line_spacing = 1.5
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.keep_with_next = False          # 用户要求：不勾“与下段同页”
    pf.widow_control = False
    indent_chars(pf, 0)
    # 图宽 = 版心宽 16.5 cm，等比缩放；图高超过 20 cm 时按高反算，避免溢出
    wcm = 16.5
    try:
        from PIL import Image
        w_px, h_px = Image.open(path).size
        ratio = h_px / float(w_px)
        if wcm * ratio > 20.0:
            wcm = 20.0 / ratio
    except Exception:
        pass
    run = p.add_run()
    run.add_picture(path, width=Cm(wcm))

    if "：" in caption:
        head, tail = caption.split("：", 1)
    else:
        head, tail = caption, ""
    para(doc, head, style="图表题", align=WD_ALIGN_PARAGRAPH.CENTER,
         before=3, after=3 if tail else 12, line=18, keep=True)
    if tail:
        para(doc, tail, style="图表注", align=WD_ALIGN_PARAGRAPH.CENTER,
             before=0, after=12, line=14)


# ===========================================================================
# 公式
# ===========================================================================
IDENT_FUNC = {"ln", "exp", "min", "max", "log", "sin", "cos", "tan", "lg"}


def add_equation(doc, expr, number):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    exact(pf, 20)
    indent_chars(pf, 0)
    pf.tab_stops.add_tab_stop(Cm(8.25), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT)
    font(p.add_run("\t"), BODY_SIZE)
    # 变量斜体：连续的拉丁/希腊字母（函数名除外）
    expr = protect_ranges(expr)
    parts = re.split(r"(~[^~]{1,12}~|\^[^\^]{1,12}\^)", expr)
    for seg in parts:
        if not seg:
            continue
        m = TOKEN.fullmatch(seg)
        if m:
            r = p.add_run(restore_ranges(m.group(1) if m.group(1) is not None else m.group(2)))
            font(r, BODY_SIZE, SONG, italic=(m.group(1) is None))
            if m.group(1) is not None:
                r.font.subscript = True
            else:
                r.font.superscript = True
            continue
        for tok in re.split(r"([A-Za-zα-ωΑ-Ω′]+)", seg):
            if not tok:
                continue
            if re.fullmatch(r"[A-Za-zα-ωΑ-Ω′]+", tok) and tok not in IDENT_FUNC:
                r = p.add_run(restore_ranges(tok))
                font(r, BODY_SIZE, SONG, italic=True)
            else:
                r = p.add_run(restore_ranges(tok))
                font(r, BODY_SIZE, SONG)
    font(p.add_run("\t(%s)" % number), BODY_SIZE, SONG)


# ===========================================================================
# 正文
# ===========================================================================
def parse_md(path):
    txt = io.open(path, encoding="utf-8").read()
    return [b.strip() for b in txt.split("\n\n") if b.strip()]


FIG = re.compile(r"^!\[[^\]]*\]\((.+)\)$")
EQ = re.compile(r"^EQ\|(.+?)\|([0-9A-Za-z\-]+)$")
EQ_TAIL = re.compile(r"^(.*?)[　 ]+\(([0-9]+-[0-9]+[a-z]?)\)$")


def build_body(doc, blocks):
    in_body = False
    i = 0
    while i < len(blocks):
        b = blocks[i]
        if b.startswith("# "):
            title = b[2:].strip()
            h = doc.add_paragraph(style="Heading 1")
            add_rich(h, title, size=18, east=HEI)
            if not in_body:
                h.paragraph_format.page_break_before = False
                in_body = True
            i += 1
            continue
        if b.startswith("### "):
            h = doc.add_paragraph(style="Heading 3")
            add_rich(h, b[4:].strip(), size=15, east=HEI)
            i += 1
            continue
        if b.startswith("## "):
            h = doc.add_paragraph(style="Heading 2")
            add_rich(h, b[3:].strip(), size=16, east=HEI)
            i += 1
            continue
        m = FIG.match(b)
        if m:
            path = os.path.join(HERE, m.group(1))
            cap = ""
            if i + 1 < len(blocks) and re.match(r"^图\d+-\d+", blocks[i + 1]):
                cap = blocks[i + 1]
                i += 1
            add_figure(doc, path, cap)
            i += 1
            continue
        if b.startswith("@T "):
            add_table(doc, b[3:].strip())
            i += 1
            continue
        if b.startswith("@N "):
            para(doc, b[3:].strip(), style="图表注", first=0, before=3, after=12)
            i += 1
            continue
        m = EQ.match(b)
        if m:
            add_equation(doc, m.group(1).strip(), m.group(2))
            i += 1
            continue
        m = EQ_TAIL.match(b)
        if m and len(b) < 300 and re.search(r"[=≤≥]", m.group(1)):
            add_equation(doc, m.group(1).strip(), m.group(2))
            i += 1
            continue
        if b.startswith("表") and re.match(r"^表\d+-\d+", b):
            # 表题（其后紧跟 @T）
            i += 1
            continue
        if b.startswith("注："):
            para(doc, b, style="图表注", first=0, before=3, after=12)
            i += 1
            continue
        # 普通正文段
        para(doc, b, size=BODY_SIZE, line=20, first=2)
        i += 1


# ===========================================================================
# 后置部分
# ===========================================================================
def build_references(doc, refs):
    h = doc.add_paragraph(style="Heading 1")
    add_rich(h, "参考文献", size=18, east=HEI)
    for r in refs:
        para(doc, r, style="参考文献", first=None)


def build_back(doc):
    h = doc.add_paragraph(style="Heading 1")
    add_rich(h, "致　谢", size=18, east=HEI)
    for seg in FM.ACKNOWLEDGEMENT:
        para(doc, seg, size=BODY_SIZE, line=20, first=2)

    h = doc.add_paragraph(style="Heading 1")
    add_rich(h, "在学期间的研究成果及发表的学术论文", size=18, east=HEI)
    for seg in FM.ACHIEVEMENTS:
        para(doc, seg, size=BODY_SIZE, line=20, first=0)


# ===========================================================================
# 分节：页眉页脚页码
# ===========================================================================
def set_pgnum(sec, fmt, start=None):
    sectPr = sec._sectPr
    pg = sectPr.find(qn("w:pgNumType"))
    if pg is None:
        pg = OxmlElement("w:pgNumType")
        cols = sectPr.find(qn("w:cols"))
        if cols is not None:
            cols.addprevious(pg)
        else:
            sectPr.append(pg)
    pg.set(qn("w:fmt"), fmt)
    if start is None:
        if pg.get(qn("w:start")) is not None:
            del pg.attrib[qn("w:start")]
    else:
        pg.set(qn("w:start"), str(start))


def add_page_field(p, size=10.5):
    def fc(kind):
        r = p.add_run()
        f = OxmlElement("w:fldChar")
        f.set(qn("w:fldCharType"), kind)
        r._r.append(f)
        font(r, size, SONG)

    fc("begin")
    r = p.add_run()
    ins = OxmlElement("w:instrText")
    ins.set(qn("xml:space"), "preserve")
    ins.text = " PAGE \\* MERGEFORMAT "
    r._r.append(ins)
    font(r, size, SONG)
    fc("separate")
    r = p.add_run("1")
    font(r, size, SONG)
    fc("end")


def configure_sections(doc):
    settings = doc.settings.element
    if settings.find(qn("w:evenAndOddHeaders")) is None:
        settings.append(parse_xml('<w:evenAndOddHeaders %s/>' % nsdecls("w")))
    for idx, sec in enumerate(doc.sections):
        sec.page_width, sec.page_height = PAGE_W, PAGE_H
        sec.top_margin, sec.bottom_margin = M_TOP, M_BOT
        sec.left_margin, sec.right_margin = M_LEFT, M_RIGHT
        sec.header_distance = Cm(1.5)
        sec.footer_distance = Cm(1.6)
        sec.gutter = Cm(0)
        sec.different_first_page_header_footer = False

        for even in (False, True):
            hdr = sec.even_page_header if even else sec.header
            hdr.is_linked_to_previous = False
            p = hdr.paragraphs[0]
            for r in list(p.runs):
                r._r.getparent().remove(r._r)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf = p.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            exact(pf, 15)
            indent_chars(pf, 0)

        ftr = sec.footer
        ftr.is_linked_to_previous = False
        fp = ftr.paragraphs[0]
        for r in list(fp.runs):
            r._r.getparent().remove(r._r)
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        exact(fp.paragraph_format, 15)
        indent_chars(fp.paragraph_format, 0)

        if idx == 2:                       # 摘要、目录、符号表：罗马数字
            add_page_field(fp)
            set_pgnum(sec, "upperRoman", 1)
        elif idx == 3:                     # 正文：阿拉伯数字从 1 起
            add_page_field(fp)
            set_pgnum(sec, "decimal", 1)
            p = sec.header.paragraphs[0]
            r = p.add_run(FM.TITLE)
            font(r, 10.5, SONG)
            bottom_border(p, sz=6, space=1)
            p = sec.even_page_header.paragraphs[0]
            r = p.add_run(FM.HEADER_EVEN)
            font(r, 10.5, SONG)
            bottom_border(p, sz=6, space=1)


# ===========================================================================
def load_refs():
    path = os.path.join(HERE, "..", "refs", "refs_final.md")
    out = []
    if os.path.exists(path):
        txt = io.open(path, encoding="utf-8").read()
        for line in txt.splitlines():
            line = line.strip()
            if re.match(r"^\[\d+\]", line):
                out.append(line)
    return out


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        HERE, "..", "福建理工大学硕士学位论文_终稿.docx")
    blocks = parse_md(os.path.join(HERE, "thesis_body.md"))

    abstract = [b[len("ABSTRACT|"):] for b in blocks if b.startswith("ABSTRACT|")]
    body = [b for b in blocks if not b.startswith(("TITLE_L", "ABSTRACT|", "KEYWORDS|"))]

    doc = Document()
    setup_styles(doc)
    build_cover(doc)
    doc.add_section(WD_SECTION.NEW_PAGE)
    build_declarations(doc)
    doc.add_section(WD_SECTION.NEW_PAGE)
    build_abstract_cn(doc, abstract)
    build_abstract_en(doc)
    build_toc(doc)
    build_symbols(doc)
    doc.add_section(WD_SECTION.ODD_PAGE)

    refs = load_refs()
    # 正文中遇到 "参考文献" 一级标题时插入参考文献条目
    idx = None
    for k, b in enumerate(body):
        if b.strip() == "# 参考文献":
            idx = k
            break
    if idx is not None:
        build_body(doc, body[:idx])
        build_references(doc, refs)
        build_back(doc)
    else:
        build_body(doc, body)

    configure_sections(doc)
    cp = doc.core_properties
    cp.author = FM.AUTHOR.replace(" ", "")
    cp.last_modified_by = cp.author
    cp.title = FM.TITLE
    cp.subject = "福建理工大学硕士学位论文"
    cp.comments = "按《福建理工大学硕士研究生学位论文格式及要求》排版"
    doc.save(out)
    print("saved:", os.path.abspath(out), "blocks:", len(body), "refs:", len(refs))


if __name__ == "__main__":
    main()
