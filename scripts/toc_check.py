# -*- coding: utf-8 -*-
"""目录规范化检查（只报告，不修改）。

用法：python toc_check.py <toc_user.txt>
返回码：0 无硬问题（可能仍有提示）；1 有硬问题。

级别说明：
  [问题] 必须改（层级跳级、章序用阿拉伯数字、标题带标点、标题与编号粘连）
  [提示] 建议改，但若为作者目录原样可保留（标题超 15 字、同级字数悬殊、含糊词）
"""
import io
import re
import sys
from collections import defaultdict

CN = "一二三四五六七八九十"
FUZZY = ("其他", "其它", "有关问题", "若干问题", "相关内容", "概述", "简介")


def load(path):
    out = []
    for n, line in enumerate(io.open(path, encoding="utf-8"), 1):
        s = line.strip()
        if s:
            out.append((n, s))
    return out


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    items = load(sys.argv[1])
    hard, soft = [], []

    prev_depth = None
    for lineno, s in items:
        m = re.match(r"^第([一二三四五六七八九十\d]+)章\s*(.*)$", s)
        if m:
            if m.group(1).isdigit():
                hard.append((lineno, "章序用阿拉伯数字", s, "改为第一章/第二章"))
            if not m.group(2).strip():
                hard.append((lineno, "章标题为空", s, "补标题"))
            prev_depth = 0
            continue
        m = re.match(r"^(\d+)\s+(\S.*)$", s)
        if m:
            prev_depth = 0
            continue
        m = re.match(r"^(\d+\.\d+(?:\.\d+)?)\s*(\S.*)$", s)
        if m:
            depth = m.group(1).count(".")
            if prev_depth is not None and depth > prev_depth + 1:
                hard.append((lineno, "层级跳级", s, "先补上一级"))
            prev_depth = depth
            body = m.group(2)
            if re.search(r"[。，、；：？！]$", s):
                hard.append((lineno, "标题末尾带标点", s, "删去标点"))
            if len(body) > 20:
                hard.append((lineno, "标题过长（>20 字）", s, "精简"))
            elif len(body) > 15:
                soft.append((lineno, "标题超 15 字", s, "规范 ≤15；若为原目录可保留"))
            if any(k in body for k in FUZZY):
                soft.append((lineno, "标题含糊", s, "改为具体表述"))
            continue
        if re.search(r"[。，、；：？！]$", s):
            hard.append((lineno, "标题末尾带标点", s, "删去标点"))
        prev_depth = None

    # 编号分隔符：只看行首编号，不看标题里的“360-16”这类
    for n, s in items:
        m = re.match(r"^(\d+[．\-–]\d+)", s)
        if m:
            hard.append((n, "编号分隔符不统一", s, "改为半角点号 1.1"))

    # 同级字数：只对二级及以下，阈值放宽到 12 字
    groups = defaultdict(list)
    for n, s in items:
        m = re.match(r"^(\d+(?:\.\d+)+)\s*(\S.*)$", s)
        if m:
            groups[m.group(1).count(".")].append((n, len(m.group(2)), s))
    for depth, lst in groups.items():
        if len(lst) < 4:
            continue
        lens = [x[1] for x in lst]
        if max(lens) - min(lens) > 12:
            soft.append((0, "同级标题字数悬殊（%d~%d 字）" % (min(lens), max(lens)),
                         "层级 %d 共 %d 条" % (depth, len(lst)), "统一长度"))

    print("目录 %d 条：问题 %d 项，提示 %d 项" % (len(items), len(hard), len(soft)))
    for tag, lst in (("问题", hard), ("提示", soft)):
        for n, kind, s, fix in lst:
            print("  [%s] 行%-3s %-20s %-28s → %s" % (tag, n, kind, s[:28], fix))
    if not hard:
        print("  目录规范化：无硬问题（提示项可与作者确认后保留）")
    return 0 if not hard else 1


if __name__ == "__main__":
    sys.exit(main())
