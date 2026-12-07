# -*- coding: utf-8 -*-
"""按「图题 ↔ 原稿图注」文本匹配，把目标 docx 里的低分辨率图替换成原图。

为什么不用“按顺序替换”：同一张图在不同小论文里编号不同，按顺序会串图。
本脚本先做文本匹配（difflib 相似度），相似度不足的一律不替换，交人确认。

用法：
    python replace_figs.py 目标.docx 图目录 [--dry-run] [--min-score 0.85] [--report 报告.md]

图目录需含 extract_figs_pdf.py 生成的 manifest.csv（列：文件, 来源页, 方式, 像素, 图题, 清晰度）。

输出：
    --dry-run 只出匹配报告，不改文件；
    否则生成 `目标_换图.docx`（原文件不动），并出报告。
"""
import csv
import difflib
import io
import os
import re
import sys

import docx
from docx.oxml.ns import qn
from docx.shared import Cm

TARGET_CAP = re.compile(r"^图\s?(\d+)[-–](\d+)\s*(.*)$")


def norm(s):
    s = re.sub(r"^图\s?\d+[-–]\d+\s*", "", s)
    # 去掉分图说明：从第一个 (a) / （a） 起截断
    s = re.split(r"[\(（]\s*a\s*[\)）]", s)[0]
    s = re.sub(r"[，。、；：（）()“”\"'’\s]", "", s)
    return s.lower()


def score(a, b):
    """相似度：完全相等 1.0；互为前缀 ≥0.92；否则 difflib。"""
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    if a.startswith(b) or b.startswith(a):
        return max(0.92, difflib.SequenceMatcher(None, a, b).ratio())
    return difflib.SequenceMatcher(None, a, b).ratio()


def load_manifest(figdir):
    path = os.path.join(figdir, "manifest.csv")
    if not os.path.exists(path):
        raise SystemExit("缺少 manifest.csv，请先跑 extract_figs_pdf.py")
    out = []
    with io.open(path, encoding="utf-8-sig") as fh:
        for row in csv.DictReader(fh):
            if not row.get("图题"):
                continue
            out.append({"file": os.path.join(figdir, row["文件"]),
                        "cap": row["图题"].strip(),
                        "key": norm(row["图题"]),
                        "px": row.get("像素", "")})
    return out


def image_paras(doc):
    """返回 [(段落序号, 宽度cm)]，只记含单张图的段落。"""
    out = []
    body = doc.element.body
    idx = -1
    for child in body.iterchildren():
        if child.tag != qn("w:p"):
            continue
        idx += 1
        drawings = child.findall(".//" + qn("w:drawing"))
        if len(drawings) == 1:
            ext = child.find(".//" + qn("wp:extent"))
            w = int(ext.get("cx")) / 360000.0 if ext is not None else 14.0
            out.append((idx, w))
    return out


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    target, figdir = sys.argv[1], sys.argv[2]
    dry = "--dry-run" in sys.argv
    score_min = 0.85
    if "--min-score" in sys.argv:
        score_min = float(sys.argv[sys.argv.index("--min-score") + 1])
    report = sys.argv[sys.argv.index("--report") + 1] if "--report" in sys.argv else \
        os.path.splitext(target)[0] + "_换图报告.md"

    src = load_manifest(figdir)
    doc = docx.Document(target)
    paras = doc.paragraphs
    pics = image_paras(doc)
    pic_idx = {i: w for i, w in pics}

    rows = []
    for i, p in enumerate(paras):
        t = p.text.strip()
        m = TARGET_CAP.match(t)
        if not m:
            continue
        tgt_key = norm(t)
        cand = sorted(((score(tgt_key, s["key"]), s) for s in src),
                      key=lambda x: -x[0])[:3]
        best, best_score = (cand[0][1], cand[0][0]) if cand else (None, 0.0)
        cand_txt = "；".join("%.2f:%s" % (sc, os.path.basename(x["file"]))
                             for sc, x in cand)
        # 找到图题上方最近的图片段
        pic_at = None
        for j in range(i - 1, max(-1, i - 4), -1):
            if j in pic_idx:
                pic_at = j
                break
        action = "替换" if (best and best_score >= score_min and pic_at is not None) else \
                 ("待确认（相似度不足）" if best and best_score < score_min else "未匹配")
        rows.append({"no": "图%s-%s" % (m.group(1), m.group(2)), "cap": t,
                     "src": best["file"] if best else "", "src_cap": best["cap"] if best else "",
                     "score": best_score, "pic_para": pic_at, "action": action,
                     "width": pic_idx.get(pic_at, 0) if pic_at is not None else 0,
                     "cand": cand_txt})

    if not dry:
        replaced = 0
        for r in rows:
            if r["action"] != "替换":
                continue
            p = paras[r["pic_para"]]
            for run in list(p.runs):
                run._r.getparent().remove(run._r)
            run = p.add_run()
            run.add_picture(r["src"], width=Cm(r["width"] or 14.0))
            replaced += 1
        out = os.path.splitext(target)[0] + "_换图.docx"
        doc.save(out)
        print("已替换 %d 张 → %s" % (replaced, out))

    lines = ["# 换图报告", "",
             "目标：`%s`｜匹配阈值 %.2f｜%s" % (os.path.basename(target), score_min,
                                              "只诊断（dry-run）" if dry else "已执行替换"),
             "", "| 图号 | 目标图题 | 源图 | 源图注 | 相似度 | 动作 |",
             "|---|---|---|---|---|---|"]
    for r in rows:
        lines.append("| %s | %s | %s | %s | %.2f | %s |"
                     % (r["no"], r["cap"][:22], os.path.basename(r["src"]),
                        r["src_cap"][:22], r["score"], r["action"]))
    pend_rows = [r for r in rows if r["action"] != "替换"]
    if pend_rows:
        lines += ["", "### 待确认/未匹配的候选（前 3）", ""]
        for r in pend_rows:
            lines.append("- **%s** %s → %s" % (r["no"], r["cap"][:20], r["cand"]))
    ok = sum(1 for r in rows if r["action"] == "替换")
    pend = sum(1 for r in rows if r["action"].startswith("待确认"))
    miss = sum(1 for r in rows if r["action"] == "未匹配")
    lines += ["", "合计：可替换 %d｜待确认 %d｜未匹配 %d" % (ok, pend, miss),
              "", "> 待确认与未匹配的图**不要盲替**：请人工把源图与图题对一遍，"
              "在 manifest.csv 里补/改图题后重跑，或直接手工替换。"]
    io.open(report, "w", encoding="utf-8").write("\n".join(lines))
    print("报告：%s（可替换 %d，待确认 %d，未匹配 %d）" % (report, ok, pend, miss))
    return 0


if __name__ == "__main__":
    sys.exit(main())
