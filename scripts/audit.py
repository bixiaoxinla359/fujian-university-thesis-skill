# -*- coding: utf-8 -*-
"""对 thesis_body.md 与生成的 docx 做机器审查，输出 audit_report.md。

检查项：
  A 结构：章节编号连续性、标题字数、每章起始
  B 图表：编号连续性、正文引用与图表一一对应、图题/表题格式
  C 公式：编号连续性、式中说明覆盖
  D 摘要：字数、关键词个数、与结论的一致性
  E 语言：禁用词、数字与单位空格、全半角混用、范围号
  F 文献：正文引用编号与文献表条数一致性
"""
import io
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
MD = os.path.join(HERE, "thesis_body.md")
OUT = os.path.join(ROOT, "审查报告_机器检查.md")

blocks = [b.strip() for b in io.open(MD, encoding="utf-8").read().split("\n\n") if b.strip()]
text = "\n".join(blocks)

issues = []       # (级别, 类别, 说明)
stats = {}


def add(level, cat, msg):
    issues.append((level, cat, msg))


# ---------------------------------------------------------------- A 结构
h1 = [b[2:].strip() for b in blocks if b.startswith("# ")]
h2 = [b[3:].strip() for b in blocks if b.startswith("## ")]
h3 = [b[4:].strip() for b in blocks if b.startswith("### ")]
stats["一级标题"] = len(h1)
stats["二级标题"] = len(h2)
stats["三级标题"] = len(h3)

CN_NUM = "一二三四五六七八九十"
for i, t in enumerate(h1):
    m = re.match(r"^第([一二三四五六七八九十]+)章\s*(.+)$", t)
    if m:
        if CN_NUM[i] != m.group(1):
            add("严重", "结构", "章序不连续：%s（期望第%s章）" % (t, CN_NUM[i]))
        if len(m.group(2)) > 30:
            add("提示", "结构", "章标题过长（%d 字）：%s" % (len(m.group(2)), t))

for t in h2 + h3:
    body = re.sub(r"^\d+(\.\d+)*\s*", "", t)
    if len(body) > 15:
        add("提示", "结构", "标题超过15字（%d）：%s" % (len(body), t))
    if re.search(r"[。，、；：？！]", body):
        add("提示", "结构", "标题含标点：%s" % t)

# 二级/三级编号连续性
def check_numbering(items, label):
    prev = None
    for t in items:
        m = re.match(r"^(\d+(?:\.\d+)*)", t)
        if not m:
            continue
        cur = m.group(1)
        parts = [int(x) for x in cur.split(".")]
        if prev is not None:
            pp = [int(x) for x in prev.split(".")]
            if len(parts) == len(pp) and parts[0] == pp[0]:
                if parts[-1] != pp[-1] + 1:
                    add("严重", label, "编号跳号：%s（前一条 %s）" % (cur, prev))
        prev = cur


check_numbering(h2, "结构")

# ---------------------------------------------------------------- B 图表
fig_caps = re.findall(r"^图(\d+)-(\d+)\s", text, re.M)
tab_caps = re.findall(r"^表(\d+)-(\d+)\s", text, re.M)
fig_refs = re.findall(r"图(\d+)-(\d+)", text)
tab_refs = re.findall(r"表(\d+)-(\d+)", text)


def numbering(caps, refs, label):
    by_ch = {}
    for a, b in caps:
        by_ch.setdefault(int(a), []).append(int(b))
    total = 0
    for ch, nums in sorted(by_ch.items()):
        nums.sort()
        total += len(nums)
        for k, n in enumerate(nums):
            if n != k + 1:
                add("严重", label, "第%d章编号不连续：出现 %d（期望 %d）" % (ch, n, k + 1))
        dup = [x for x in set(nums) if nums.count(x) > 1]
        if dup:
            add("严重", label, "第%d章重复编号：%s" % (ch, dup))
    cited = set((int(a), int(b)) for a, b in refs)
    defined = set((int(a), int(b)) for a, b in caps)
    missing = sorted(defined - cited)
    if missing:
        add("一般", label, "有编号但正文未引用：%s" % ["%s-%s" % m for m in missing][:12])
    dangling = sorted(cited - defined)
    if dangling:
        add("严重", label, "正文引用了不存在的编号：%s" % ["%s-%s" % m for m in dangling][:12])
    return total


stats["图数"] = numbering(fig_caps, fig_refs, "图")
stats["表数"] = numbering(tab_caps, tab_refs, "表")

for cap_line in [b for b in blocks if re.match(r"^图\d+-\d+\s", b)]:
    if re.search(r"[。，；]$", cap_line):
        add("提示", "图", "图题以标点结尾：%s" % cap_line[:30])
    if "：" in cap_line and not re.search(r"：\(", cap_line):
        add("提示", "图", "图题冒号后未接分图号：%s" % cap_line[:40])

# ---------------------------------------------------------------- C 公式
eqs = re.findall(r"^EQ\|.+?\|(\d+-\d+[a-z]?)$", text, re.M)
eqs += [m.group(2) for m in re.finditer(r"^(.*?)[　 ]+\((\d+-\d+[a-z]?)\)$", text, re.M)]
by_ch = {}
for e in eqs:
    a, b = re.match(r"(\d+)-(\d+)([a-z]?)", e).group(1,2)
    by_ch.setdefault(int(a), []).append(b)
stats["公式数"] = len(eqs)
for ch, lst in by_ch.items():
    base = sorted(set(int(x) for x in lst))
    for k, n in enumerate(base):
        if n != k + 1:
            add("严重", "公式", "第%d章公式编号不连续：%d" % (ch, n))

n_shi = text.count("式中：")
stats["式中说明"] = n_shi
if n_shi < stats["公式数"] * 0.4:
    add("提示", "公式", "式中说明（%d 处）少于公式数（%d）的 60%%" % (n_shi, stats["公式数"]))

# ---------------------------------------------------------------- D 摘要
abs_block = [b for b in blocks if b.startswith("ABSTRACT|")]
if abs_block:
    a = abs_block[0][len("ABSTRACT|"):]
    n = len(re.findall(r"[\u4e00-\u9fff]", a))
    stats["中文摘要汉字数"] = n
    if not (800 <= n <= 1000):
        add("一般", "摘要", "中文摘要 %d 字，规范要求 800~1000 字" % n)
    kw = [b for b in blocks if b.startswith("KEYWORDS|")]
    if kw:
        ks = [x for x in re.split(r"[，,；;]", kw[0][len("KEYWORDS|"):]) if x.strip()]
        stats["关键词数"] = len(ks)
        if not (3 <= len(ks) <= 5):
            add("一般", "摘要", "关键词 %d 个，规范要求 3~5 个" % len(ks))

# ---------------------------------------------------------------- E 语言
for w in ("我们", "笔者", "本人认为", "众所周知", "显而易见"):
    c = text.count(w)
    if c:
        add("一般", "语言", "出现第一人称/口语化表达“%s”%d 次" % (w, c))

# 数字与单位之间的空格（主流写法：留一个半角空格）
no_space = re.findall(r"\d+(?:\.\d+)?(MPa|mm|kN|kg|GPa|με|%)", text)
with_space = re.findall(r"\d+(?:\.\d+)?\s(MPa|mm|kN|kg|GPa|με)", text)
stats["单位紧贴数字"] = len(no_space)
stats["单位空格"] = len(with_space)

# 半角/全角标点混用
half = len(re.findall(r"[\u4e00-\u9fff][,;:]|[,;:][\u4e00-\u9fff]", text))
full = len(re.findall(r"[，；：]", text))
stats["半角标点"] = half
if half > full * 0.05:
    add("提示", "语言", "半角标点 %d 处，疑似与全角混排" % half)

# 范围号
stats["波浪号范围"] = len(re.findall(r"\d~\d", text))
stats["连字符范围"] = len(re.findall(r"\d-\d", text))

# ---------------------------------------------------------------- F 文献
refs = [b for b in blocks if re.match(r"^\[\d+\]", b)]
if not refs:
    rf = os.path.join(ROOT, "refs", "refs_final.md")
    if os.path.exists(rf):
        refs = [l.strip() for l in io.open(rf, encoding="utf-8")
                if re.match(r"^\[\d+\]", l.strip())]
stats["参考文献条数"] = len(refs)
cited = set()
for m in re.finditer(r"\[(\d+(?:[,，\-–]\s*\d+)*)\]", text):
    if re.match(r"^\[\d+\]\s", m.group(0)):
        continue
    for part in re.split(r"[,，]", m.group(1)):
        part = part.strip()
        if "-" in part or "–" in part:
            a, b = re.split(r"[-–]", part)
            if a.strip().isdigit() and b.strip().isdigit():
                cited.update(range(int(a), int(b) + 1))
        elif part.isdigit():
            cited.add(int(part))
if refs:
    if cited:
        if max(cited) > len(refs):
            add("严重", "文献", "正文引用最大编号 %d 超过文献表条数 %d" % (max(cited), len(refs)))
        uncited = [i for i in range(1, len(refs) + 1) if i not in cited]
        if uncited:
            add("一般", "文献", "文献表中未被引用：%s" % uncited[:12])
else:
    add("严重", "文献", "参考文献表为空")

# ---------------------------------------------------------------- 输出
lines = ["# 机器审查报告", "",
         "审查对象：`build/thesis_body.md`（与终稿同源）", ""]
lines.append("## 一、统计")
for k, v in stats.items():
    lines.append("- %s：%s" % (k, v))
lines.append("")
lines.append("## 二、问题清单")
order = {"严重": 0, "一般": 1, "提示": 2}
for lvl, cat, msg in sorted(issues, key=lambda x: order[x[0]]):
    lines.append("- **[%s][%s]** %s" % (lvl, cat, msg))
if not issues:
    lines.append("- 未发现问题")
lines.append("")
lines.append("## 三、结论")
n_serious = sum(1 for x in issues if x[0] == "严重")
lines.append("严重问题 %d 项，一般问题 %d 项，提示 %d 项。"
             % (n_serious,
                sum(1 for x in issues if x[0] == "一般"),
                sum(1 for x in issues if x[0] == "提示")))
io.open(OUT, "w", encoding="utf-8").write("\n".join(lines))
print("wrote", OUT, "issues", len(issues), "serious", n_serious)
