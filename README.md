# 福建理工大学学位论文 Skill（fujian-university-thesis）

把"写一篇福建理工大学硕士学位论文"这件事，拆成**可判断的模式 + 可执行的步骤 + 可验收的产物**。

配套 3.6 万字的通用写作规范、学校《格式要求》全文、74 条严格审查清单、9 篇本院优秀学位论文的精读报告，以及一套可跑的 Python 脚本（生成骨架 / 排版 / 目录闸门 / 机器审查 / 文献库与引用）。

> A skill for writing Fujian University of Technology master's theses: 11 workflow modes, a 36k-character style guide, the school's format specification, a 74-item review checklist, and runnable Python tooling.

---

## 它解决什么问题

学位论文翻车很少是"研究不行"，多半是三件事：

1. **结构不是作者的**——被通用模板改写；
2. **格式不合规**——页边距、字号、行距、图表题、文献著录逐项扣分；
3. **事实对不上**——正文说 0.983、表里是 1.025；文献表 115 条、正文一条没引。

这个 skill 把三件事拆成有产物、有验收标准的步骤，并且**先判断你属于哪种情况**，再决定走哪条路。

## 11 种模式（先定位，再动手）

| 模式 | 前提 | 第一步 | 产物 |
|---|---|---|---|
| M1 模板填充 | 有排版好的模板 docx | 盘点到节（现有字数、缺口） | 填完的 docx |
| M2 骨架生成 | 有目录、无模板 | 目录规范化 → 生成骨架 | 骨架 docx |
| M3 结构共创 | 无目录、无模板 | 给三套骨架方案供选 | 目录 + 骨架 |
| M4 内容补齐 | 结构有、内容缺 | 写内容母本（要点+数据+图表位） | 母本 → 正文 |
| M5 格式整改 | 内容齐、格式乱 | 格式体检表 | 整改后 docx |
| M6 小论文组装 | 有多篇小论文 | 映射表 | 逐章装配的正文 |
| M7 只审查 | 已成稿 | 74 条清单逐页读 | 问题单 |
| M8 答辩后修订 | 有评审意见 | 意见 → 修改说明表 | 修订稿 + 销项记录 |
| M9 降重与语言 | 重复率高/语言差 | 13 字窗口定位 | 改写对照表 |
| M10 图表规范化 | 图表不合规 | 图表清单 | 三线表 / 中文标注 |
| M11 冲突裁决 | 模板 ≠ 学校规范 | 逐条比对 | 冲突表 + 处置 |

复合场景按"先结构、后内容、再格式、最后审查"串。详见 `references/00-模式路由.md`。

## 目录结构

```
├─ SKILL.md                     总入口：铁律、模式路由、8 步工作流、关键参数、8 个已知坑
├─ references/
│  ├─ 00-模式路由.md            11 种模式的判断树与各自的第一步
│  ├─ 01-写作风格.md            3.6 万字通用规范（23 节，含 75 条句式、58 条清单）
│  ├─ 02-格式要求原文.txt        学校规范全文（146 段），排版唯一依据
│  ├─ 03-交稿检查清单.md         五组勾选清单
│  ├─ 04-严格审查清单.md         74 条审查项（结构/格式/事实/文献/语言）
│  ├─ 05-交付与修订说明示例.md
│  ├─ 06-机器审查报告示例.md
│  ├─ 07-文献库示例115条.json    中 46∶英 69，含 DOI/URL
│  ├─ 08-小论文组装.md           映射表、逐章装配、统一口径、四道闸
│  ├─ 09-完整工作流提示词.md     端到端 prompt（含阶段门，可直接粘给 agent）
│  ├─ 10-各模式提示词.md         M2—M11 可复制 prompt
│  └─ 精读报告/A—E.md           9 篇样本的逐篇量化分析
├─ scripts/                     生成骨架 / 排版 / 目录闸门 / 审查 / 文献
├─ templates/                   默认空白模板、目录样例、frontmatter 模板
└─ selfcheck.py                 自检：引用断链、目录树、字数
```

## 快速开始

依赖：Windows + Python 3.10，`pip install python-docx pymupdf pywin32`；装 Office/Word（更新目录域、导 PDF）；字体宋体/黑体/楷体/Times New Roman。

```bash
# 一、没有模板：先生成空白默认模板（个人信息与章节标题留空）
python scripts/make_default_template.py

# 二、有目录、无模板：目录体检 → 生成骨架 → 目录闸门
python scripts/toc_check.py templates/toc_user.txt
python scripts/make_skeleton.py templates/toc_user.txt 骨架.docx templates/frontmatter_template.py
python scripts/toc_guard.py templates/toc_user.txt 骨架.docx

# 三、有初稿 docx：抽取 → 母本 → 排版
python scripts/extract.py && python scripts/gen_md.py && python scripts/apply_patches.py
python scripts/build_thesis.py

# 四、交付前：审查 + 导 PDF
python scripts/audit.py
python scripts/batch_pdf.py 终稿.docx
```

## 关键格式参数（照抄即可）

- 页面 A4；上 25、下 20、左 25、右 20 mm。
- 正文宋体小四、固定行距 20 pt、首行缩进 2 字符。
- 章标题黑体小二居中、段后 30~36 pt、每章另起页；一级/二级/三级节标题黑体三号/小三/小四。
- 图表题宋体五号、题末无标点；附图说明小五；三线表；图 1.5 倍行距、表 1 倍行距。
- 参考文献宋体五号、固定 17 pt、段前 3 pt；GB/T 7714—2015 顺序编码制。
- 页眉从第 1 章起（奇页论文题目、偶页"福建理工大学硕士学位论文"）；正文页码从 1 起。

## 已知坑（实测）

上下标丢失、占位符残留、目录域需 Word 更新、三线表边框、表格跨页、单位空格、文献与引用脱节、PowerShell 反引号转义——详见 `SKILL.md` 的"已知坑"。

## 适用与不适用

- **适用**：福建理工大学硕士/博士学位论文的结构设计、内容填充、格式整改、文献与引用、送审前审查、答辩后修订。
- **不适用**：期刊投稿（用 `journal-fit` / `es-journal-revision`）、从零做研究（用 `paper-writer`）、纯语言润色（用 `scipilot-writing-skill`）、模拟审稿（用 `academic-paper-reviewer`）。

## 说明

- `references/精读报告/` 是对 9 篇已归档学位论文的写作分析（页数、图表密度、句长、常见缺陷），仅作风格证据；如需公开分发请自行确认版权与隐私。
- `07-文献库示例115条.json` 中的条目均经 Crossref 核验或期刊官网题录核对；中文核刊 DOI 未在 Crossref 注册，故以题录方式录入。
- 本仓库不含任何真实作者的学位论文全文；模板与示例中的姓名、学号、基金号均为占位符。

## 许可

MIT License，见 `LICENSE`。
