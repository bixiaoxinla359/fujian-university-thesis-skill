# -*- coding: utf-8 -*-
"""从小论文 PDF 里取原图，保证清晰度。

用法：
    python extract_figs_pdf.py 论文.pdf 输出目录 [--dpi 600] [--mode auto|embed|render]

模式：
  embed  —— 提取 PDF 内嵌的原图（无损，优先）
  render —— 按页整体/图区渲染成 600 dpi 位图（矢量图用）
  auto   —— 先 embed，某页没有位图但含矢量绘图时改用 render

输出：
  输出目录/fig_p{页}_{序}.{ext}
  输出目录/manifest.csv（文件｜来源页｜方式｜像素｜建议宽度 cm｜dpi）
"""
import csv
import io
import os
import sys

import fitz


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    src, outdir = sys.argv[1], sys.argv[2]
    dpi = 600
    mode = "auto"
    for i, a in enumerate(sys.argv):
        if a == "--dpi":
            dpi = int(sys.argv[i + 1])
        if a == "--mode":
            mode = sys.argv[i + 1]
    os.makedirs(outdir, exist_ok=True)

    doc = fitz.open(src)
    seen = set()
    rows = []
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
                if w * h < 40000:                 # 跳过图标级小图
                    continue
                ext = info["ext"]
                name = "fig_p%03d_%d.%s" % (pno + 1, len(rows) + 1, ext)
                with open(os.path.join(outdir, name), "wb") as fh:
                    fh.write(info["image"])
                rows.append([name, pno + 1, "embed", "%dx%d" % (w, h),
                             "", "原始"])
                got = True
        if (not got) and mode in ("auto", "render"):
            pix = page.get_pixmap(dpi=dpi)
            name = "fig_p%03d_render.png" % (pno + 1)
            pix.save(os.path.join(outdir, name))
            rows.append([name, pno + 1, "render", "%dx%d" % (pix.width, pix.height),
                         "", "%d dpi" % dpi])

    with open(os.path.join(outdir, "manifest.csv"), "w", newline="",
              encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["文件", "来源页", "方式", "像素", "建议宽度cm", "清晰度"])
        w.writerows(rows)
    print("提取 %d 个图 → %s" % (len(rows), outdir))
    print("提示：写进论文前按版面宽度 14~16.5 cm 放置，并保证折算 ≥300 dpi。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
