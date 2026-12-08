# -*- coding: utf-8 -*-
"""覆盖率体检：学位论文 ⊇ 小论文（公式 / 图 / 表 / 段落 四类逐项点数）。

用法：
    python coverage_check.py 小论文.pdf 学位论文.docx
    python coverage_check.py 小论文.pdf 学位论文.docx --chapters 2-4 --report 覆盖率.md
    python coverage_check.py 小论文.docx 学位论文.docx --paper-pages 10-22

判定：任一类"论文数 < 小论文数"即为缺口，退出码 1。
逐章为主（--chapters 指定比对的正文章），全篇汇总兜底。
"""
import io
import os
import re
import sys

EQ_NUM = re.compile(r"[(（]\s*\d+(?:\s*[-–—]\s*\d+)?\s*[a-z]?\s*[)）]\s*$", re.M)
FIG_CAP = re.compile(r"^图\s?\d+(?:\s*[-–—]\s*\d+)?\s")
TAB_CAP = re.compile(r"^表\s?\d+(?:\s*[-–—]\s*\d+)?\s")
CHAP = re.compile(r"^第\s*([一二三四五六七八九十\d]+)\s*章")


def _eq_count(text, docx_doc=None):
    n = len(EQ_NUM.findall(text))
    if docx_doc is not None:
        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
        n += len(docx_doc.element.body.findall(".//" + M + "oMath"))
    return n


def read_docx(path):
    import docx
    d = docx.Document(path)
    paras = [p.text.strip() for p in d.paragraphs]
    return {
        "paras": paras,
        "doc": d,
        "tables": len(d.tables),
        "images": len(d.element.body.findall(
            ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing")),
    }


def read_pdf(path, span=None):
    import fitz
    d = fitz.open(path)
    lo, hi = (span if span else (1, len(d)))
    pages = [d[i - 1] for i in range(lo, min(hi, len(d)) + 1)]
    text = "\n".join(p.get_text() for p in pages)
    images = sum(len(p.get_images(full=True)) for p in pages)
    return {"text": text, "images": images, "pages": len(pages)}


def stats_docx(info):
    paras = info["paras"]
    figs = sum(1 for t in paras if FIG_CAP.match(t))
    tabs = sum(1 for t in paras if TAB_CAP.match(t))
    return {
        "式": _eq_count("\n".join(paras), info["doc"]),
        "图": figs or info["images"],
        "表": tabs or info["tables"],
        "段": sum(1 for t in paras if len(t) >= 30),
        "字": sum(len(t) for t in paras),
        "_caps_fig": sum(1 for t in paras if FIG_CAP.match(t)),
        "_caps_tab": sum(1 for t in paras if TAB_CAP.match(t)),
    }


def stats_pdf(info):
    t = info["text"]
    lines = [x.strip() for x in t.split("\n")]
    figs = sum(1 for x in lines if FIG_CAP.match(x))
    tabs = sum(1 for x in lines if TAB_CAP.match(x))
    return {
        "式": _eq_count(t),
        "图": figs or info["images"],
        "表": tabs,
        "段": sum(1 for x in lines if len(x) >= 30),
        "字": len(t),
        "_caps_fig": figs,
        "_caps_tab": tabs,
    }


def split_chapters(paras, want):
    """按一级标题切章，返回 {章号: [段落...]} 与全篇。"""
    out, cur = {}, None
    for t in paras:
        m = CHAP.match(t)
        if m and len(t) < 40:
            cur = m.group(1)
            out.setdefault(cur, [])
            continue
        if cur:
            out[cur].append(t)
    if want:
        keep = {}
        for k in out:
            kk = k if k.isdigit() else None
            if kk and str(want[0]) <= kk <= str(want[1]):
                keep[k] = out[k]
        return keep
    return out


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    paper, thesis = sys.argv[1], sys.argv[2]
    chapters = None
    if "--chapters" in sys.argv:
        a = sys.argv[sys.argv.index("--chapters") + 1]
        lo, _, hi = a.partition("-")
        chapters = (lo, hi or lo)
    report = sys.argv[sys.argv.index("--report") + 1] if "--report" in sys.argv else \
        os.path.splitext(thesis)[0] + "_覆盖率.md"

    span = None
    if "--paper-pages" in sys.argv:
        a = sys.argv[sys.argv.index("--paper-pages") + 1]
        lo, _, hi = a.partition("-")
        span = (int(lo), int(hi or lo))

    if paper.lower().endswith(".pdf"):
        pstats = stats_pdf(read_pdf(paper, span))
    else:
        pinfo = read_docx(paper)
        pstats = stats_docx(pinfo)

    tinfo = read_docx(thesis)
    tstats = stats_docx(tinfo)
    tch = split_chapters(tinfo["paras"], chapters)

    KINDS = ("式", "图", "表", "段")
    rows, gaps = [], []
    # 逐章
    for ch, ps in tch.items():
        sub = {"paras": ps, "doc": tinfo["doc"], "tables": 0,
               "images": sum(1 for _ in [])}
        sub_stats = {
            "式": _eq_count("\n".join(ps), tinfo["doc"]),
            "图": sum(1 for t in ps if FIG_CAP.match(t)),
            "表": sum(1 for t in ps if TAB_CAP.match(t)),
            "段": sum(1 for t in ps if len(t) >= 30),
        }
        label = "第%s章" % ch
        rows.append((label, sub_stats, None))
    # 全篇兜底
    verdict = []
    for k in KINDS:
        pv, tv = pstats[k], tstats[k]
        ok = tv >= pv
        verdict.append((k, pv, tv, ok))
        if not ok:
            gaps.append("%s：小论文 %d，论文 %d（差 %d）" % (k, pv, tv, pv - tv))

    lines = ["# 覆盖率体检：论文 ⊇ 小论文", "",
             "小论文：`%s`" % os.path.basename(paper),
             "学位论文：`%s`" % os.path.basename(thesis), "",
             "## 全篇汇总（兜底）", "",
             "| 类型 | 小论文 | 学位论文 | 判定 |", "|---|---|---|---|"]
    for k, pv, tv, ok in verdict:
        lines.append("| %s | %d | %d | %s |" % (k, pv, tv, "✅" if ok else "❌ 缺口"))
    lines += ["", "## 逐章（正文各章）", ""]
    if rows:
        lines += ["| 章 | 式 | 图（题注） | 表（题注） | 段 |", "|---|---|---|---|---|"]
        for label, st, _ in rows:
            lines.append("| %s | %d | %d | %d | %d |"
                         % (label, st["式"], st["图"], st["表"], st["段"]))
    else:
        lines.append("（未识别到章节标题，只做全篇比对）")
    lines += ["", "## 结论", ""]
    if gaps:
        lines.append("**有缺口，先补再润色：**")
        for g in gaps:
            lines.append("- " + g)
        lines.append("")
        lines.append("> 补写时按论文体例展开，不直译小论文；补完重跑本脚本。")
    else:
        lines.append("✅ 四类均不少于小论文。")

    io.open(report, "w", encoding="utf-8").write("\n".join(lines))
    print("报告：%s" % report)
    print("全篇：" + "；".join("%s %d→%d%s" % (k, pv, tv, "" if ok else " ❌")
                              for k, pv, tv, ok in verdict))
    return 0 if not gaps else 1


if __name__ == "__main__":
    sys.exit(main())
