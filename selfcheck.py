# -*- coding: utf-8 -*-
"""skill 自检：SKILL.md 引用的文件是否存在、目录树、字数统计。"""
import io
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

s = io.open("SKILL.md", encoding="utf-8").read()
refs = set(re.findall(r"(references/[^\s`）)]+\.(?:md|txt|json))", s))
refs |= set(re.findall(r"(scripts/[^\s`）)]+\.py)", s))
refs |= set(re.findall(r"(templates/[^\s`）)]+)", s))
refs |= set(re.findall(r"(assets/[^\s`）)]+)", s))
def _exists(r):
    """引用可能省略 templates/ 前缀，两处都找。"""
    return os.path.exists(r) or os.path.exists(os.path.join("templates", r))


miss = [r for r in sorted(refs) if not _exists(r)]
print("SKILL.md 引用文件 %d 个，缺失：%s" % (len(refs), miss or "无"))

print("\n目录树：")
for root, dirs, files in os.walk("."):
    dirs[:] = [d for d in dirs if d not in (".git", "__pycache__")]
    lvl = root.count(os.sep)
    print("  " * lvl + os.path.basename(os.path.abspath(root)) + "/")
    for f in sorted(files):
        if f.endswith((".pyc",)):
            continue
        size = os.path.getsize(os.path.join(root, f))
        print("  " * (lvl + 1) + "%-42s %7.1f KB" % (f, size / 1024))

core = io.open("references/01-写作风格.md", encoding="utf-8").read()
n = len(re.findall(r"[\u4e00-\u9fff]", core))
print("\n写作规范：%d 汉字，%d 个一级节" % (n, core.count("\n## ")))
print("SKILL.md：%d 行" % (s.count("\n") + 1))
total = sum(os.path.getsize(os.path.join(r, f))
            for r, d, fs in os.walk(".") for f in fs)
print("总计：%.2f MB" % (total / 1024 / 1024))
