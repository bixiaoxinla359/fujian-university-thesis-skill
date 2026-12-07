# -*- coding: utf-8 -*-
"""参考文献库合并与正文引用落地。

子命令：
  merge   把 refs_zh.json / refs_en.json 合并为 refs_library.json（编号 Z01.. / E01..）
  strip   删除 thesis_body.md 中已有的 ^[..]^ 引用标记，回到"无引用"状态
  apply   把正文中的 @@ID,ID@@ 占位替换为上标引用，按首次出现重排编号，
          并写出 refs/refs_final.md；未使用的条目列入 unused
"""
import io
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
MD = os.path.join(HERE, "thesis_body.md")
REFS = os.path.join(ROOT, "refs")


def gbt_en(x):
    a = x["authors"]
    if len(a) > 3:
        au = ", ".join(a[:3]) + ", et al"
    else:
        au = ", ".join(a)
    s = "%s. %s[J]. %s, %s" % (au, x["title"], x["journal"], x["year"])
    if x.get("volume"):
        s += ", %s" % x["volume"]
        if x.get("issue"):
            s += "(%s)" % x["issue"]
        if x.get("pages"):
            s += ": %s" % x["pages"]
    s += "."
    if x.get("doi"):
        s += " DOI: %s." % x["doi"]
    return s


def gbt_zh(x):
    a = x["authors"]
    if len(a) > 3:
        au = "，".join(a[:3]) + "，等"
    else:
        au = "，".join(a)
    if x.get("type") == "D":
        return "%s．%s[D]．%s：%s，%s．" % (au, x["title"], x.get("city", ""),
                                           x.get("school", ""), x["year"])
    s = "%s．%s[J]．%s，%s" % (au, x["title"], x["journal"], x["year"])
    if x.get("volume"):
        s += "，%s" % x["volume"]
        if x.get("issue"):
            s += "（%s）" % x["issue"]
        if x.get("pages"):
            s += "：%s" % x["pages"]
    return s + "．"


def merge():
    lib = []
    zh = os.path.join(REFS, "refs_zh.json")
    import glob
    en = os.path.join(REFS, "refs_en.json")
    zitems = []
    for f in sorted(glob.glob(os.path.join(REFS, "refs_zh*.json"))):
        zitems.extend(json.load(open(f, encoding="utf-8")))
    if zitems:
        for i, x in enumerate(zitems, 1):
            x["id"] = "Z%02d" % i
            x["lang"] = "zh"
            x["gbt"] = gbt_zh(x)
            lib.append(x)
    if os.path.exists(en):
        for i, x in enumerate(json.load(open(en, encoding="utf-8")), 1):
            x["id"] = "E%02d" % i
            x["lang"] = "en"
            x["gbt"] = gbt_en(x)
            lib.append(x)
    json.dump(lib, open(os.path.join(REFS, "refs_library.json"), "w",
                        encoding="utf-8"), ensure_ascii=False, indent=1)
    zh_n = sum(1 for x in lib if x["lang"] == "zh")
    print("library %d 条（中 %d，英 %d）" % (len(lib), zh_n, len(lib) - zh_n))


def strip():
    t = io.open(MD, encoding="utf-8").read()
    n = len(re.findall(r"\^\[[^\]]+\]\^", t))
    t = re.sub(r"\^\[[^\]]+\]\^", "", t)
    io.open(MD, "w", encoding="utf-8").write(t)
    print("stripped", n)


def apply_():
    lib = {x["id"]: x for x in json.load(
        open(os.path.join(REFS, "refs_library.json"), encoding="utf-8"))}
    t = io.open(MD, encoding="utf-8").read()
    order = []

    def rep(m):
        ids = [s.strip() for s in m.group(1).split(",") if s.strip()]
        nums = []
        for i in ids:
            if i not in lib:
                print("!! 未知条目", i)
                continue
            if i not in order:
                order.append(i)
            nums.append(order.index(i) + 1)
        return "^[%s]^" % ",".join(str(n) for n in sorted(set(nums)))

    t = re.sub(r"@@([^@]+)@@", rep, t)
    # 把句末引用移到句号前（GB/T 7714 顺序编码制）
    t = re.sub(r"。(\^\[[^\]]+\]\^)", r"\1。", t)
    io.open(MD, "w", encoding="utf-8").write(t)

    lines = ["# 参考文献", ""]
    for k, i in enumerate(order, 1):
        lines.append("[%d] %s" % (k, lib[i]["gbt"]))
        lines.append("")
    io.open(os.path.join(REFS, "refs_final.md"), "w",
            encoding="utf-8").write("\n".join(lines))
    unused = [i for i in lib if i not in order]
    print("引用 %d 条，未引用 %d 条" % (len(order), len(unused)))
    if unused:
        print("未引用:", unused)
    zh = sum(1 for i in order if lib[i]["lang"] == "zh")
    print("被引中英比 %d:%d" % (zh, len(order) - zh))


if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else "merge"
    {"merge": merge, "strip": strip, "apply": apply_}[cmd]()
