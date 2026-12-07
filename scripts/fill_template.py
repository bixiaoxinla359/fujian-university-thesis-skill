# -*- coding: utf-8 -*-
"""M1 模板填充：把 thesis_body.md 的内容填进用户提供的模板 docx（保留模板样式与页眉页码）。

用法：
    python fill_template.py <模板.docx> <thesis_body.md> <输出.docx>

做法：
  1. 读取模板中的 Heading 1/2/3 段落，作为“锚点”；
  2. 解析 md，按标题切块；
  3. 每个锚点后、下一个锚点前，插入该节内容（正文段/图/表/公式/注）；
  4. 段落套用模板的 Normal 样式，字号行距沿用（不重设），只对上下标与中英文字体做最小处理；
  5. 保存后由 Word 更新目录域。
"""
import io
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import docx                                                   # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING  # noqa: E402
from docx.shared import Cm, Pt                                 # noqa: E402

import build_thesis as BT                                      # noqa: E402
import tables_def as TD                                        # noqa: E402
from docx.oxml.ns import qn                                    # noqa: E402

FIG = re.compile(r"^!\[[^\]]*\]\((.+)\)$")
EQ = re.compile(r"^EQ\|(.+?)\|([0-9A-Za-z\-]+)$")
EQ_TAIL = re.compile(r"^(.*?)[　 ]+\(([0-9]+-[0-9]+[a-z]?)\)$")


def parse_md(path):
    blocks = [b.strip() for b in io.open(path, encoding="utf-8").read().split("\n\n")
              if b.strip()]
    chapters = []          # [(heading_text, [blocks])]
    cur = None
    for b in blocks:
        if b.startswith("#"):
            text = re.sub(r"^#+\s*", "", b)
            cur = [text, []]
            chapters.append(cur)
        elif cur is not None:
            cur[1].append(b)
    return chapters


def heading_map(doc):
    out = []
    for p in doc.paragraphs:
        name = p.style.name or ""
        if name.startswith("Heading"):
            try:
                lvl = int(name.split()[-1])
            except ValueError:
                lvl = 1
            out.append((p, lvl, p.text.strip()))
    return out



IDENT_FUNC = {"ln", "exp", "min", "max", "log", "sin", "cos", "tan", "lg"}


def _eq(p, expr, number):
    """公式段：居中制表位 + 右端编号，变量斜体。"""
    from docx.enum.text import WD_TAB_ALIGNMENT
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    BT.exact(pf, 20)
    BT.indent_chars(pf, 0)
    pf.tab_stops.add_tab_stop(Cm(8.25), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT)
    BT.font(p.add_run("\t"), 12)
    for seg in re.split(r"(~[^~]{1,12}~|\^[^\^]{1,40}\^)", expr):
        if not seg:
            continue
        m = BT.TOKEN.fullmatch(seg)
        if m:
            r = p.add_run(m.group(1) if m.group(1) is not None else m.group(2))
            BT.font(r, 12, italic=True)
            if m.group(1) is not None:
                r.font.subscript = True
            else:
                r.font.superscript = True
            continue
        for tok in re.split(r"([A-Za-z\u03b1-\u03c9\u0391-\u03a9\u2032]+)", seg):
            if not tok:
                continue
            if re.fullmatch(r"[A-Za-z\u03b1-\u03c9\u0391-\u03a9\u2032]+", tok) \
                    and tok not in IDENT_FUNC:
                r = p.add_run(tok)
                BT.font(r, 12, italic=True)
            else:
                r = p.add_run(tok)
                BT.font(r, 12)
    BT.font(p.add_run("\t(%s)" % number), 12)



def _special_blocks(text):
    """参考文献、致谢、个人简历、成果页从 frontmatter / refs_final 取。"""
    import frontmatter as FM
    t = re.sub(r"\s+", "", text)
    root = os.path.dirname(HERE)
    if t.startswith("参考文献"):
        cands = [os.path.join(root, "refs", "refs_final.md"),
                 os.path.join(root, "过程材料", "refs", "refs_final.md")]
        path = next((x for x in cands if os.path.exists(x)), cands[0])
        out = []
        if os.path.exists(path):
            for line in io.open(path, encoding="utf-8"):
                line = line.strip()
                if line.startswith("["):
                    out.append(line)
        return out
    if t.startswith("致谢"):
        return list(FM.ACKNOWLEDGEMENT)
    if t.startswith("个人简历"):
        return list(FM.RESUME)
    if "研究成果" in t:
        return list(FM.ACHIEVEMENTS)
    return None



def fill_front(doc, md_path):
    """把 md 里的 ABSTRACT| / KEYWORDS| 填进模板的中英文摘要页。"""
    import frontmatter as FM
    cn = en = kw_cn = kw_en = None
    for line in io.open(md_path, encoding="utf-8"):
        t = line.strip()
        if t.startswith("ABSTRACT|"):
            cn = t.split("|", 1)[1]
        elif t.startswith("KEYWORDS|"):
            kw_cn = t.split("|", 1)[1]
    kw_en = FM.KEYWORDS_EN
    en_paras = list(FM.ABSTRACT_EN)

    def set_text(p, text, east=None, size=12, first_indent=True):
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        BT.add_rich(p, text, size=size, east=east or BT.SONG)
        pf = p.paragraph_format
        BT.exact(pf, 20)
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        BT.indent_chars(pf, 2 if first_indent else 0)

    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("（此处撰写中文摘要") and cn:
            set_text(p, cn)
        elif t.startswith("关键词：（") and kw_cn:
            for r in list(p.runs):
                r._r.getparent().remove(r._r)
            BT.exact(p.paragraph_format, 20)
            BT.indent_chars(p.paragraph_format, 2)
            BT.font(p.add_run("关键词："), 12, BT.HEI)
            BT.font(p.add_run(kw_cn), 12, BT.SONG)
        elif t.startswith("(Write the English abstract") and en_paras:
            set_text(p, en_paras[0], east=BT.TNR)
            anchor = p._p
            for seg in en_paras[1:]:
                np_ = doc.add_paragraph()
                set_text(np_, seg, east=BT.TNR)
                anchor.addnext(np_._p)
                anchor = np_._p
        elif t.startswith("Key words: (") and kw_en:
            for r in list(p.runs):
                r._r.getparent().remove(r._r)
            BT.exact(p.paragraph_format, 20)
            BT.indent_chars(p.paragraph_format, 2)
            BT.font(p.add_run("Key words: "), 12, BT.TNR, bold=True)
            BT.font(p.add_run(kw_en), 12, BT.TNR)
    print("前置件：中文摘要 %d 字，英文摘要 %d 段，关键词 %s"
          % (len(cn or ""), len(en_paras), "已填" if kw_cn else "缺"))



def strip_heading_indent(doc):
    """标题（Heading 1~4）一律无首行缩进：移除段落的直接 w:ind，并确保样式首行为 0。"""
    from docx.oxml.ns import qn as _qn
    n = 0
    for p in doc.paragraphs:
        name = p.style.name or ""
        if not (name.startswith("Heading") or name.startswith("标题")):
            continue
        ppr = p._p.pPr
        if ppr is None:
            continue
        ind = ppr.find(_qn("w:ind"))
        if ind is not None:
            ppr.remove(ind)
            n += 1
    for sname in ("Heading 1", "Heading 2", "Heading 3", "Heading 4"):
        try:
            st = doc.styles[sname]
        except KeyError:
            continue
        ppr = st.element.find(_qn("w:pPr"))
        if ppr is None:
            continue
        ind = ppr.find(_qn("w:ind"))
        if ind is not None:
            for attr in ("w:firstLine", "w:firstLineChars"):
                if ind.get(_qn(attr)) is not None:
                    ind.set(_qn(attr), "0")
            if ind.get(_qn("w:firstLineChars")) is None:
                ind.set(_qn("w:firstLineChars"), "0")
    print("标题首行缩进：清理 %d 段" % n)


class Cursor:
    def __init__(self, element):
        self.el = element

    def add(self, element):
        self.el.addnext(element)
        self.el = element


def new_para(doc):
    return doc.add_paragraph()


def fill(tpl_path, md_path, out_path):
    doc = docx.Document(tpl_path)
    chapters = parse_md(md_path)
    md_map = {}
    for text, blocks in chapters:
        md_map[re.sub(r"\s+", "", text)] = blocks

    anchors = heading_map(doc)
    print("模板标题 %d 个，md 标题 %d 个" % (len(anchors), len(chapters)))

    def lookup(text):
        # 编号兜底：1.2.2 / 3.5.1 这类编号一致即视为同一节
        key = re.sub(r"\s+", "", text)
        if key in md_map:
            return md_map[key]
        for k, v in md_map.items():
            a, b = (key, k) if len(key) <= len(k) else (k, key)
            if b.startswith(a) and len(a) >= 6:
                return v
        m = re.match(r"^(\d+(?:\.\d+)*)", key)
        if m:
            for k, v in md_map.items():
                mk = re.match(r"^(\d+(?:\.\d+)*)", k)
                if mk and mk.group(1) == m.group(1):
                    return v
        return None

    for i, (p, lvl, text) in enumerate(anchors):
        blocks = lookup(text)
        special = _special_blocks(text)
        if special is not None:
            blocks = special
            print("  后置件填充：", text, len(blocks), "段")
        elif blocks is None:
            print("  未匹配标题：", text)
            continue
        cur = Cursor(p._p)
        n_par = n_fig = n_tab = 0
        j = 0
        while j < len(blocks):
            b = blocks[j]
            m = FIG.match(b)
            if m:
                rel = m.group(1)
                cands = [os.path.join(HERE, rel),
                         os.path.join(HERE, "..", "过程材料", "build", rel),
                         os.path.join(HERE, "..", "build", rel)]
                path = next((x for x in cands if os.path.exists(x)), cands[0])
                cap = ""
                if j + 1 < len(blocks) and re.match(r"^图\d+-\d+", blocks[j + 1]):
                    cap = blocks[j + 1]
                    j += 1
                para = new_para(doc)
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
                para.paragraph_format.line_spacing = 1.5
                para.paragraph_format.space_before = Pt(6)
                para.paragraph_format.space_after = Pt(3)
                para.add_run().add_picture(path, width=Cm(14.2))
                cur.add(para._p)
                if cap:
                    head, _, tail = cap.partition("：")
                    cp = new_para(doc)
                    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    BT.add_rich(cp, head, size=10.5)
                    BT.exact(cp.paragraph_format, 18)
                    cp.paragraph_format.space_before = Pt(3)
                    cur.add(cp._p)
                    if tail:
                        tp = new_para(doc)
                        tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        BT.add_rich(tp, tail, size=9)
                        BT.exact(tp.paragraph_format, 14)
                        tp.paragraph_format.space_after = Pt(12)
                        cur.add(tp._p)
                n_fig += 1
                j += 1
                continue
            if b.startswith("@T "):
                tid = b[3:].strip()
                tbl = _table(doc, tid)
                cur.add(tbl._tbl)
                n_tab += 1
                j += 1
                continue
            m = EQ.match(b)
            if not m:
                m2 = EQ_TAIL.match(b)
                m = m2 if (m2 and len(b) < 300) else None
            if m:
                ep = new_para(doc)
                _eq(ep, m.group(1).strip(), m.group(2))
                cur.add(ep._p)
                j += 1
                continue
            if b.startswith("注："):
                np_ = new_para(doc)
                BT.add_rich(np_, b, size=9)
                BT.exact(np_.paragraph_format, 14)
                np_.paragraph_format.space_before = Pt(3)
                np_.paragraph_format.space_after = Pt(12)
                cur.add(np_._p)
                j += 1
                continue
            if b.startswith("表") and re.match(r"^表\d+-\d+", b):
                cap = new_para(doc)
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                BT.add_rich(cap, b, size=10.5)
                BT.exact(cap.paragraph_format, 18)
                cap.paragraph_format.space_before = Pt(12)
                cap.paragraph_format.space_after = Pt(3)
                cap.paragraph_format.keep_with_next = True
                BT.indent_chars(cap.paragraph_format, 0)
                cur.add(cap._p)
                j += 1
                continue
            # 普通段落
            pp = new_para(doc)
            pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            BT.exact(pp.paragraph_format, 20)
            BT.indent_chars(pp.paragraph_format, 2)
            BT.add_rich(pp, b, size=12)
            cur.add(pp._p)
            n_par += 1
            j += 1
        print("  %-30s 段%3d 图%2d 表%2d" % (text[:30], n_par, n_fig, n_tab))

    fill_front(doc, md_path)
    strip_heading_indent(doc)
    doc.save(out_path)
    print("saved:", os.path.abspath(out_path))


def _table(doc, tid):
    spec = TD.get(tid)
    header, rows = spec["header"], spec["rows"]
    size = spec.get("size", 10.5)
    ncol = len(header)
    t = doc.add_table(rows=1 + len(rows), cols=ncol)
    t.alignment = 1
    BT.table_borders(t)
    widths = BT.col_widths(tid, ncol, header, spec)
    tot = sum(widths)
    widths = [w * 16.5 / tot for w in widths]
    for j, h in enumerate(header):
        c = t.rows[0].cells[j]
        c.width = Cm(widths[j])
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        BT.exact(p.paragraph_format, size * 1.35)
        BT.indent_chars(p.paragraph_format, 0)
        BT.add_rich(p, h, size=size)
        BT.cell_bottom_border(c, sz=6)
    for i, rowdata in enumerate(rows):
        row = t.rows[i + 1]
        if isinstance(rowdata, str):
            merged = row.cells[0]
            for j in range(1, ncol):
                merged = merged.merge(row.cells[j])
            p = merged.paragraphs[0]
            BT.exact(p.paragraph_format, size * 1.35)
            BT.font(p.add_run(rowdata), size, BT.SONG)
            continue
        for j, val in enumerate(rowdata[:ncol]):
            c = row.cells[j]
            c.width = Cm(widths[j])
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            BT.exact(p.paragraph_format, size * 1.35)
            BT.indent_chars(p.paragraph_format, 0)
            BT.add_rich(p, str(val), size=size)
    return t


if __name__ == "__main__":
    if len(sys.argv) < 4:
        print(__doc__)
        sys.exit(2)
    fill(sys.argv[1], sys.argv[2], sys.argv[3])
