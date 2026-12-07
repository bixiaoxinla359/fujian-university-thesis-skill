# -*- coding: utf-8 -*-
"""目录一致性闸门：用户目录 vs 成稿标题，逐条比对。

用法：
    python toc_guard.py toc_user.txt build/thesis_body.md
    python toc_guard.py toc_user.txt 骨架.docx

toc_user.txt 每行一条：编号 + 空格 + 标题（"1 绪论"、"1.1 研究背景"、"第一章 绪论" 均可）。
函数 compare() 也可被其他脚本 import。

规则（见 SKILL.md 铁律 1）：
  * 章标题允许补"第×章"三个字；
  * 编号分隔符 ".", "．", " " 视为等价；
  * 其余字符必须逐字一致（全角/半角括号、连字符不豁免）。
返回：多出、缺失、改字 三类清单；任一非空则退出码 1。
"""
import io
import re
import sys

CN = "一二三四五六七八九十"


def norm(s):
    s = s.strip()
    s = re.sub(r"[\.．]", ".", s)
    s = re.sub(r"\s+", " ", s)
    m = re.match(r"^第([一二三四五六七八九十]+)章\s*(.+)$", s)
    if m:
        s = "%d %s" % (CN.index(m.group(1)) + 1 if len(m.group(1)) == 1
                       else 99, m.group(2))
    m = re.match(r"^(\d+(?:\.\d+)*)\s*(\S.*)$", s)
    if m:
        return m.group(1), m.group(2).strip()
    return "", s


def load_user(path):
    out = []
    for line in io.open(path, encoding="utf-8"):
        line = line.strip()
        if line:
            out.append(line)
    return out


def load_headings_docx(path):
    """从 docx 读取标题（Heading 1/2/3 样式）。"""
    import docx
    out = []
    for p in docx.Document(path).paragraphs:
        name = (p.style.name or "")
        if name.startswith("Heading") or name.startswith("标题"):
            try:
                lvl = int(name.split()[-1])
            except ValueError:
                lvl = 1
            t = p.text.strip()
            if t:
                out.append((lvl, t))
    return out


def load_headings(md_path):
    out = []
    for line in io.open(md_path, encoding="utf-8"):
        m = re.match(r"^(#{1,4})\s+(.+)$", line.strip())
        if m:
            out.append((len(m.group(1)), m.group(2).strip()))
    return out


def compare(user, heads):
    u = [norm(x) for x in user]
    h = []
    for lvl, text in heads:
        h.append(norm(text))
    u_keys = [x for x in u if x[0]]
    h_keys = [x for x in h if x[0]]
    u_map = dict(u_keys)
    h_map = dict(h_keys)
    missing = [k for k in u_map if k not in h_map]
    extra = [k for k in h_map if k not in u_map]
    changed = [(k, u_map[k], h_map[k]) for k in u_map
               if k in h_map and u_map[k] != h_map[k]]
    # 无编号条目（参考文献、致谢等）按标题文字比对
    u_free = [x[1] for x in u if not x[0]]
    h_free = [x[1] for x in h if not x[0]]
    return {"missing": missing, "extra": extra, "changed": changed,
            "user_free": u_free, "head_free": h_free}


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    user = load_user(sys.argv[1])
    target = sys.argv[2]
    heads = (load_headings_docx(target) if target.lower().endswith(".docx")
             else load_headings(target))
    res = compare(user, heads)
    ok = not (res["missing"] or res["extra"] or res["changed"])
    print("用户目录 %d 条｜成稿标题 %d 条" % (len(user), len(heads)))
    if res["missing"]:
        print("成稿缺少：", res["missing"])
    if res["extra"]:
        print("成稿多出：", res["extra"])
    if res["changed"]:
        for k, a, b in res["changed"]:
            print("改字 %s：用户《%s》→ 成稿《%s》" % (k, a, b))
    uf = set(x.replace(" ", "") for x in res["user_free"])
    hf = set(x.replace(" ", "") for x in res["head_free"])
    if uf != hf:
        print("后置件差异（提示）：目录有而稿中没有 %s；稿中有而目录没有 %s"
              % (sorted(uf - hf), sorted(hf - uf)))
    if ok:
        print("目录一致：通过")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
