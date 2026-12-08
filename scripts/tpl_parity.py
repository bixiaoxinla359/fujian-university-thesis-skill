# -*- coding: utf-8 -*-
"""模板 ↔ 骨架 一致性自检：模板里的固定内容，骨架必须带出来。

用法：
    python tpl_parity.py                       # 用默认模板 + 默认 toc 生成骨架再比对
    python tpl_parity.py 模板.docx 骨架.docx

检查项：声明三页、摘要框架、关键词占位、目录域、参考文献示例、致谢正文、
成果示例、页眉非空。缺任一项 → 退出码 1。
"""
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
SK = os.path.dirname(HERE)
TPL = os.path.join(SK, "templates", "默认模板_空白.docx")
TOC = os.path.join(SK, "templates", "toc_user.txt")
FM = os.path.join(SK, "templates", "frontmatter_template.py")

KEYS = [
    ("声明三页", ("学术行为规范", "独创性声明", "使用授权")),
    ("摘要框架", ("摘", "关键词")),
    ("英文摘要", ("Abstract", "Key words")),
    ("目录", ("目", "录")),
    ("参考文献示例", ("［示例］", "作者")),
    ("致谢正文", ("行文至此",)),
    ("成果示例", ("〈作者〉",)),
]


def load(path):
    import docx
    d = docx.Document(path)
    txt = "\n".join(p.text for p in d.paragraphs)
    hdr = "".join(s.header.paragraphs[0].text for s in d.sections
                  if s.header.paragraphs)
    return txt, hdr


def check(txt, hdr, label):
    ok, bad = [], []
    for name, keys in KEYS:
        if all(k in txt for k in keys):
            ok.append(name)
        else:
            bad.append(name)
    if hdr.strip():
        ok.append("页眉")
    else:
        bad.append("页眉")
    print("%s：通过 %d 项，缺 %d 项%s"
          % (label, len(ok), len(bad), ("（%s）" % "、".join(bad)) if bad else ""))
    return bad


def main():
    if len(sys.argv) >= 3:
        tpl, sk = sys.argv[1], sys.argv[2]
    else:
        tpl = TPL
        sk = os.path.join(tempfile.gettempdir(), "tpl_parity_skeleton.docx")
        subprocess.run([sys.executable, os.path.join(HERE, "make_skeleton.py"),
                        TOC, sk, FM], capture_output=True, text=True)

    bt, bh = load(tpl)
    st, sh = load(sk)
    bad_t = check(bt, bh, "默认模板")
    bad_s = check(st, sh, "骨架输出")
    missing = [x for x in bad_s if x not in bad_t]
    print("模板有、骨架缺（必须修）：", missing or "无")
    return 0 if not missing else 1


if __name__ == "__main__":
    sys.exit(main())
