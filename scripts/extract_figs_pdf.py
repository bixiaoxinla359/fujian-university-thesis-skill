# -*- coding: utf-8 -*-
"""从小论文 PDF 里取原图，并**同时抓取图下方的图题**，供后续按图题匹配替换。

用法：
    python extract_figs_pdf.py 论文.pdf 输出目录 [--dpi 600] [--mode auto|embed|render]

输出：
  输出目录/fig_p{页}_{序}.{ext}
  输出目录/manifest.csv
      列：文件, 来源页, 方式, 像素, 图题, 清晰度

为什么抓图题：同一张图在不同论文里编号不同，按顺序批量替换会串图；
正确做法是“目标稿图题 ↔ 源稿图注”文本匹配后再替换（配合 replace_figs.py）。
"""
import csv
import os
import re
import sys

import fitz

CAP_RE = re.compile(r"^(图|Fig\.?|Figure)\s*\d+([-–.]\d+)?\s*(.*)$", re.I)


def caption_below(page, bbox, max_dy=90):
    """在图块下方找图题：取与图块水平重叠、纵向距离最近、以“图/Fig”开头的文本行。"""
    best = None
    for b in page.get_text("dict")["blocks"]:
        if b.get("type") != 0:
            continue
        y0 = b["bbox"][1]
        dy = y0 - bbox[3]
        if dy < -5 or dy > max_dy:
            continue
        # 水平要有重叠
        if b["bbox"][2] < bbox[0] or b["bbox"][0] > bbox[2]:
            continue
        text = "".join(s["text"] for l in b["lines"] for s in l["spans"]).strip()
        if not text:
            continue
        m = CAP_RE.match(text)
        if not m:
            continue
        if best is None or dy < best[0]:
            best = (dy, text)
    return best[1] if best else ""


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    src, outdir = sys.argv[1], sys.argv[2]
    dpi, mode = 600, "auto"
    for i, a in enumerate(sys.argv):
        if a == "--dpi":
            dpi = int(sys.argv[i + 1])
        if a == "--mode":
            mode = sys.argv[i + 1]
    os.makedirs(outdir, exist_ok=True)

    doc = fitz.open(src)
    seen, rows = set(), []
    for pno in range(len(doc)):
        page = doc[pno]
        got = False
        if mode in ("auto", "embed"):
            for img in page.get_images(full=True):
                xref = img[0]
                if xref in seen:
                    continue
                seen.add(xref)
                info = doc.extract_image(xref)
                w, h = info["width"], info["height"]
                if w * h < 40000:
                    continue
                # 找该图在页面上的位置，用于抓下方图题
                cap = ""
                for b in page.get_text("dict")["blocks"]:
                    if b.get("type") == 1 and b.get("image") and seen:
                        pass
                for rect in page.get_image_rects(xref):
                    cap = caption_below(page, rect)
                    if cap:
                        break
                name = "fig_p%03d_%d.%s" % (pno + 1, len(rows) + 1, info["ext"])
                with open(os.path.join(outdir, name), "wb") as fh:
                    fh.write(info["image"])
                rows.append([name, pno + 1, "embed", "%dx%d" % (w, h), cap, "原始"])
                got = True
        if (not got) and mode in ("auto", "render"):
            pix = page.get_pixmap(dpi=dpi)
            name = "fig_p%03d_render.png" % (pno + 1)
            pix.save(os.path.join(outdir, name))
            rows.append([name, pno + 1, "render", "%dx%d" % (pix.width, pix.height),
                         "", "%d dpi" % dpi])

    with open(os.path.join(outdir, "manifest.csv"), "w", newline="",
              encoding="utf-8-sig") as fh:
        wr = csv.writer(fh)
        wr.writerow(["文件", "来源页", "方式", "像素", "图题", "清晰度"])
        wr.writerows(rows)
    withcap = sum(1 for r in rows if r[4])
    print("提取 %d 个图（带图题 %d 个）→ %s" % (len(rows), withcap, outdir))
    print("下一步：python replace_figs.py 目标.docx 该目录 --dry-run")
    return 0


if __name__ == "__main__":
    sys.exit(main())
