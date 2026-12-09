# scripts 使用说明

## 环境

- Windows + Python 3.10
- `pip install python-docx pymupdf`（读 docx、抽 PDF 文本/渲染页面）
- `pip install pywin32`（调 Word 更新域、导 PDF；没有 Word 时只能用 python-docx 生成 docx，目录域需手动 F9）
- 字体：宋体、黑体、楷体、Times New Roman（Windows 自带）

## 两条起点，选一条

### A0. 用户没有任何模板（先出空白模板）

```bash
python scripts/make_default_template.py      # 生成 templates/默认模板_空白.docx
```

该文件封面字段、论文题目、章节标题全部留空，只有版式与样式；声明三页、摘要页框架、目录域、符号表标题保留。

### A. 只有目录 + 几篇小论文（最常见）

```bash
# 1) 生成骨架：目录 → 定好字体字号页眉页码的 docx
python scripts/make_skeleton.py templates/toc_user.txt 骨架.docx templates/frontmatter_template.py

# 2) 把 frontmatter_template.py 复制到工作目录改名为 frontmatter.py，填封面/摘要/符号表/致谢
# 3) 用 build_thesis.py 的样式函数把正文写进去，或按 08-小论文组装.md 逐章装配
# 4) 装配完 → audit.py 审查 → batch_pdf.py 更新域并导 PDF
python scripts/audit.py
python scripts/batch_pdf.py 终稿.docx
```

### B. 已有初稿 docx（内容齐、格式乱）

```bash
python scripts/extract.py        # 初稿 → content.json + media/ + tables.json
python scripts/gen_md.py         # 内容块 → thesis_body.md（含上下标恢复表）
python scripts/apply_patches.py  # 定稿级修订：补公式、改编号、去占位
python scripts/build_thesis.py   # md → docx
python scripts/batch_pdf.py 终稿.docx
python scripts/audit.py
```

## 每个脚本干什么

| 脚本 | 输入 | 输出 | 何时用 |
|---|---|---|---|
| `make_skeleton.py` | toc_user.txt、frontmatter.py | 骨架 docx | 从零开始，先定结构 |
| `make_default_template.py` | —（内置空白 frontmatter） | `templates/默认模板_空白.docx` | 用户没有模板时的基底 |
| `extract.py` | 初稿 docx | content.json、media/、tables.json | 有初稿时第一步 |
| `gen_md.py` | content.json、tokens.json、初稿 docx | thesis_body.md | 把 docx 转成可编辑母本 |
| `apply_patches.py` | thesis_body.md | 修订后的 thesis_body.md | 补缺失公式、清占位、改编号 |
| `splice_12.py` | thesis_body.md、new_12.py | 扩写后的 1.2 节 | 综述扩写（按需改 new_12.py） |
| `refs_tool.py` | refs_zh*.json、refs_en.json | refs_library.json、refs_final.md | `merge` 建库；`apply` 落引用并按首引重排 |
| `refs_en_topup.py` | refs_verified.json | refs_en.json（补足到指定条数） | 英文文献不足时 |
| `insert_cites.py` | cite_map.json、refs | 带引用的 thesis_body.md | 已有综述、只补引用时 |
| `build_thesis.py` | thesis_body.md、tables_def.py、frontmatter.py、refs_final.md | 终稿 docx | 排版主程序 |
| `tables_def.py` | tables.json（或手写） | 19 个表的表题/表头/列宽 | 改表结构时 |
| `frontmatter.py` | — | 封面信息、英文摘要、符号表、致谢 | 换人换校时改这里 |
| `toc_guard.py` | toc_user.txt、thesis_body.md | 目录差异报告 | 每次改结构后 |
| `audit.py` | thesis_body.md、refs_final.md | 审查报告_机器检查.md | 每次交付前 |
| `dup_check.py` | thesis_body.md | 跨章内容重复清单 | 交付前，方法类重复清零 |
| `refs_ratio.py` | refs_final.md | 文献语种比体检（目标 6:4） | 交付前 |
| `symbol_style_scan.py` | 源小论文 docx | symbols_style.json（斜体/正体白名单） | 组装前 |
| `batch_pdf.py` | docx | 更新域 + PDF + 页数 | 每次生成后 |
| `fit_capacity.py` | 试验/有限元数据（脚本内） | 承载力公式系数 | 需要回归系数时 |

## 换成自己的项目要改哪几处

1. `extract.py`、`gen_md.py` 顶部的 `SRC`（初稿 docx 路径）；
2. `build_thesis.py` 的 `load_refs()` 路径与 `frontmatter.py` 的全部字段；
3. `tables_def.py` 的表定义（表题、表头、列宽、字号）；
4. `apply_patches.py` 的 `REPLACE` / `DROP` / `SUB`（按本项目的缺口写）；
5. `new_12.py` / `splice_12.py` 只在需要重写 1.2 节时用。

## 约定

- 正文母本 `thesis_body.md` 的语法：`# 第X章`、`## X.Y`、`### X.Y.Z`、`![图题](media/x.png)`、`@T t01`（表）、`EQ|表达式|2-1`（公式）、`x~sub~`/`x^sup^`（上下标）。
- 图表题、表注、附图说明由 `tables_def.py` 与 `build_thesis.py` 统一样式，不要在正文里手写格式。
- 所有脚本以 UTF-8 读写；Windows 控制台请先 `chcp 65001` 或设 `PYTHONIOENCODING=utf-8`。
