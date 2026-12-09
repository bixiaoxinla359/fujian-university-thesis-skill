# -*- coding: utf-8 -*-
"""按用户确认的清单删除重复段落（只删确认过的，逐段回读校验）。

流程（必须由 agent 与人配合，不许脚本自行删）：
  1) python dup_check.py thesis_body.md --plan dup_plan.json
     自动识别跨章重复，生成候选清单（含相似度、章段位、两段原文、建议保留哪一处）。
  2) agent 用 ask_user_question 把候选逐条摆给人看：删 A / 删 B / 都留（改写）？
  3) 人确认后：python dup_apply.py thesis_body.md dup_plan.json --keep 2,5 --drop-b 1,3
     其中 --keep 是“保留 B 段、删 A 段”的编号，--drop-b 是“保留 A 段、删 B 段”的编号。
  4) 删完必须复核：图号/表号是否前移、交叉引用是否悬空、字数变化。

用法示例：
  python dup_apply.py work/thesis_body.md work/dup_plan.json --keep 1,4 --backup
"""
import argparse
import io
import json
import os
import re
import shutil
import sys


def blocks(path):
    return [b for b in io.open(path, encoding="utf-8").read().split("\n\n") if b.strip()]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("md")
    ap.add_argument("plan")
    ap.add_argument("--keep", default="", help="编号列表：删 A 段、保留 B 段")
    ap.add_argument("--drop-b", default="", help="编号列表：删 B 段、保留 A 段")
    ap.add_argument("--backup", action="store_true")
    a = ap.parse_args()

    plan = json.load(io.open(a.plan, encoding="utf-8"))
    by_id = {int(x["id"]): x for x in plan}
    keeps = [int(x) for x in a.keep.split(",") if x.strip()]
    drops = [int(x) for x in a.drop_b.split(",") if x.strip()]

    targets = []
    for i in keeps:
        if i in by_id:
            targets.append(by_id[i]["text_a"])
    for i in drops:
        if i in by_id:
            targets.append(by_id[i]["text_b"])
    if not targets:
        print("没有要删的段落（--keep/--drop-b 为空或编号不存在）")
        return 2

    if a.backup:
        shutil.copyfile(a.md, a.md + ".bak")
    t = io.open(a.md, encoding="utf-8").read()
    removed, failed = 0, []
    for txt in targets:
        blk = txt.strip()
        if blk and blk in t:
            t = t.replace(blk + "\n\n", "", 1)
            t = t.replace(blk, "", 1)
            removed += 1
        else:
            failed.append(blk[:24])
    io.open(a.md, "w", encoding="utf-8").write(t)
    print("已删除 %d 段；未匹配 %d 段 %s" % (removed, len(failed), failed[:3]))
    print("删除后字数：%d" % len(t))
    print("复核提示：图号/表号可能前移，跑 toc_guard.py 与 audit.py 复查交叉引用。")
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
