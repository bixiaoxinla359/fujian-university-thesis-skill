# -*- coding: utf-8 -*-
"""把变量符号批量设为斜体，并把单位/缩写强制正体。

用法：
    python fix_symbols_italic.py 论文.docx [--dry-run] [--report 报告.md]

规则（规范 §11.6）：
  * 单个拉丁字母 / 单个希腊字母的 run → 斜体（视为变量）；
  * 命中单位与缩写的 run（MPa、kN、mm、CFRP、LUHPC、GPR、NSGA-II、AISC、GB、T6、S1…）→ 正体；
  * 其余 run 不动。

局限：若符号与汉字粘在同一个 run 里（如“强度σ为”），脚本无法只改 σ，
      会把它列进“需手工处理”清单——用 Word 通配符查找替换逐个符号改更稳。
"""
import io
import os
import re
import sys

GREEK = "αβγδεζηθικλμνξοπρστυφχψωΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ"
UNIT = re.compile(r"^(MPa|kN|mm|kg|GPa|με|Hz|dB|kg/m³|kg/m²|CO₂|CFRP|LUHPC|GPR|XGBoost|"
                  r"NSGA-II|AISC|GB|ISO|ASTM|EN|T6|S\d+)$")


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    src = sys.argv[1]
    dry = "--dry-run" in sys.argv
    rep = sys.argv[sys.argv.index("--report") + 1] if "--report" in sys.argv else \
        os.path.splitext(src)[0] + "_符号斜体报告.md"

    import docx
    d = docx.Document(src)
    done, upright, manual = [], [], []

    def scan(paras, where=""):
        for p in paras:
            for r in p.runs:
                t = r.text
                s = t.strip()
                if not s:
                    continue
                if UNIT.match(s):
                    if r.font.italic:
                        r.font.italic = False
                        upright.append((s, where))
                    continue
                if len(s) == 1 and (s in GREEK or (s.isascii() and s.isalpha())):
                    if not r.font.italic:
                        r.font.italic = True
                        done.append((s, where))
                    continue
                # 符号与汉字粘连：给出提示
                if len(t) > 2 and re.search(r"[%s]" % GREEK, t):
                    for ch in t:
                        if ch in GREEK:
                            manual.append((ch, p.text[:24], where))

    scan(d.paragraphs)
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                scan(cell.paragraphs, "[表格]")
    for sec in d.sections:
        for hf in (sec.header, sec.footer, sec.even_page_header, sec.even_page_footer):
            scan(hf.paragraphs, "[页眉页脚]")

    if not dry:
        out = os.path.splitext(src)[0] + "_符号斜体.docx"
        d.save(out)
        print("已保存：%s" % out)

    lines = ["# 符号斜体报告", "",
             "对象：`%s`｜%s" % (os.path.basename(src), "只诊断" if dry else "已修改"),
             "",
             "- 设为斜体：%d 处" % len(done),
             "- 强制正体：%d 处" % len(upright),
             "- 需手工处理（符号与汉字粘连）：%d 处" % len(manual), ""]
    if manual:
        lines += ["## 需手工处理", ""]
        for ch, ctx, where in manual[:40]:
            lines.append("- `%s` ｜ …%s… %s" % (ch, ctx, where))
        lines += ["", "> Word 里对每个符号做一次：查找 `σ` → 替换为 `σ` → 更多→格式→字体→斜体 → 全部替换。"]
    io.open(rep, "w", encoding="utf-8").write("\n".join(lines))
    print("报告：%s（斜体 %d，正体 %d，手工 %d）"
          % (rep, len(done), len(upright), len(manual)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
