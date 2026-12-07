# -*- coding: utf-8 -*-
"""从《正文初稿.docx》抽取结构化的内容块、图片与表格，供重新排版使用。

输出：
  build/content.json   按正文顺序的内容块（含图片文件名、尺寸、表格索引）
  build/media/*.png    抽出的图片
  build/tables.json    表格的文本矩阵 + 原始 tbl XML（base64）
"""
import base64
import json
import os

import docx
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

SRC = r"C:\Users\24976\Desktop\学位论文\福建理工大学硕士学位论文_正文初稿.docx"
HERE = os.path.dirname(os.path.abspath(__file__))
MEDIA = os.path.join(HERE, "media")
os.makedirs(MEDIA, exist_ok=True)

doc = docx.Document(SRC)
part = doc.part

blocks = []
img_n = 0
tbl_n = 0
tables = []

body = doc.element.body
for child in body.iterchildren():
    if child.tag == qn("w:p"):
        p = Paragraph(child, doc)
        blips = child.findall(".//" + qn("a:blip"))
        if blips:
            for bl in blips:
                rid = bl.get(qn("r:embed")) or bl.get(qn("r:link"))
                img_part = part.related_parts[rid]
                ext = os.path.splitext(img_part.partname)[1] or ".png"
                img_n += 1
                fn = "img_%03d%s" % (img_n, ext)
                with open(os.path.join(MEDIA, fn), "wb") as fh:
                    fh.write(img_part.blob)
                # 图幅尺寸（EMU）
                ext_el = child.find(".//" + qn("wp:extent"))
                cx = int(ext_el.get("cx")) if ext_el is not None else None
                cy = int(ext_el.get("cy")) if ext_el is not None else None
                blocks.append({"type": "figure", "file": fn, "cx": cx, "cy": cy})
        else:
            blocks.append({"type": "text", "text": p.text})
    elif child.tag == qn("w:tbl"):
        t = Table(child, doc)
        rows = []
        for r in t.rows:
            rows.append([c.text.strip() for c in r.cells])
        xml = child.xml
        tables.append({"idx": tbl_n, "rows": rows, "nrow": len(rows),
                       "ncol": len(rows[0]) if rows else 0,
                       "xml_b64": base64.b64encode(xml.encode("utf-8")).decode("ascii")})
        blocks.append({"type": "table", "idx": tbl_n})
        tbl_n += 1

with open(os.path.join(HERE, "content.json"), "w", encoding="utf-8") as fh:
    json.dump(blocks, fh, ensure_ascii=False, indent=1)
with open(os.path.join(HERE, "tables.json"), "w", encoding="utf-8") as fh:
    json.dump(tables, fh, ensure_ascii=False, indent=1)

print("blocks", len(blocks), "images", img_n, "tables", tbl_n)
