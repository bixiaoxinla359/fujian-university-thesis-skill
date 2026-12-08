# 福建理工大学学位论文 Skill（fujian-university-thesis）

![工作流](docs/workflow.png)

> 三个功能：**组装**（完整工作流）、**审查**（只列问题）、**润色**（按问题单改稿）。可交互版：[docs/workflow.html](docs/workflow.html)

---

## 三个功能

### ① 组装 —— 完整工作流

把模板、几篇小论文或初稿做成一本可送审的论文。**小论文组装必须做成超集**：公式、图、表、论证段落、方法细节只能多不能少。默认走完 7 步：

> 收料 → 定结构 → 建骨架 → 组装内容 → 排图表 → 引文献 → 交付

**怎么和 agent 说（按你的情况挑一句）：**

> **有模板，只差正文：** 模板在 `〈模板.docx〉`，章节、样式、页眉页码都就位了。只往各章各节填正文，模板一律不改。先出《模板盘点表》（每节现有字数、已有图表、内容来源、计划字数、缺口），确认后逐章写，每章停下等我确认。

> **没目录：** 我还没有目录，现有资料是 `〈初稿/小论文/开题报告〉`。请从我的资料里提炼三套候选骨架（章名到三级、页数预算、图表预估、风险），不要套通用八股，我选定后再落地成目录。

> **有目录、没模板：** 目录在 `〈toc_user.txt〉`，用仓库里的 `templates/默认模板_空白.docx` 作基底。先跑 `toc_check.py` 给目录体检清单，确认后生成骨架，再用 `toc_guard.py` 核对零差异。

> **几篇小论文合成一篇：** 我有 `〈N〉` 篇小论文在 `〈路径〉`，目录在 `〈toc_user.txt〉`。先出映射表（目录节点 ← 哪篇哪节；标可复用/需新写/风险；列重复风险），确认后再逐章装配。

细节：`references/09-完整工作流提示词.md`（端到端，含阶段门）、`references/10-提示词库.md`（分步 prompt）、`references/08-小论文组装.md`

### ② 审查 —— 只列问题，不改稿

> 只审不改。稿子在 `〈PDF/docx〉`，按 `references/04-严格审查清单.md` 的 74 条逐页读，按结构/格式/事实/文献/语言五组出问题单（页码｜原文｜问题｜改法｜级别），最后给"最该先改的 5 条"。

### ③ 润色 —— 按问题单改稿

> 稿子审查过了，问题单在 `〈路径〉`。按问题单逐段改：缺解释补因果句、缺边界补边界句、缺过渡补过渡句；删 AI 指纹词和防御性词，长句拆到 80 字内，每段分号 ≤1。数据、编号、引用位置一个都不能动，**按句替换，不要整段重写**。每批 20~30 段，出对照表。

顺序固定 **审查 → 润色**：先润色再审查会把问题改丢。

---

## 开工前它会先问四件事

1. **有没有排版好的模板 docx？**（有 → 你上传；没有 → 用默认模板）
2. **目录定了吗？**（有 → 你上传或粘贴；没有 → 它给三套方案你选）
3. **材料是什么？**（小论文几篇 / 初稿 / 只有数据图表）
4. **图表有原始文件吗？**（没有 → 只能从 PDF 取内嵌图，再没有就列清单，清晰度补不回来）

由你决定"自己上传"还是"让它定"；说"你定"时它先给方案和理由，不会闷头开工。

## 三条铁律

1. **目录优先**：章、节、层级、标题文字逐字照用，不增不删不改写。
2. **不动数据**：数字、试件编号、图号表号式号、文献编号只能搬运；矛盾只报告。
3. **改写不粘贴**：连续 13 字与小论文相同即返工。

---

## 安装（含让 agent 代装）

```
把 https://github.com/bixiaoxinla359/fujian-university-thesis-skill 这个 skill 装到本机：
克隆到 %USERPROFILE%\.dsh\skills\fujian-university-thesis，装依赖
pip install python-docx pymupdf pywin32，然后 cd 进去跑 python selfcheck.py，
报告安装路径、版本、自检结果与任何报错。只做安装，不要改我的论文文件。
```

手动装、装在项目内、升级与卸载、常见问题，见 **[INSTALL.md](INSTALL.md)**。

## 仓库结构

```
├─ SKILL.md                     总入口：开工四问、三个功能、关键参数、已知坑
├─ README.md                    本文件
├─ INSTALL.md                   安装
├─ selfcheck.py                 自检
├─ docs/                        workflow.png / workflow.html
├─ references/
│  ├─ 00-模式路由.md            开工四问 + 三个功能的路由
│  ├─ 01-写作风格.md            3.6 万字写作规范
│  ├─ 02-格式要求原文.txt        学校规范全文
│  ├─ 04-严格审查清单.md         74 条
│  ├─ 08-小论文组装.md          组装：多篇小论文 → 章节
│  ├─ 09-完整工作流提示词.md     组装：端到端 prompt（含阶段门）
│  ├─ 10-提示词库.md            组装各步 + 审查 + 润色 的可复制 prompt
│  └─ 13-改稿纪律与验收.md       改稿的坑与正确解法
├─ scripts/                     模板、骨架、目录体检、排版、文献、审查、导 PDF
├─ templates/                   默认模板_空白.docx、toc_user.txt
└─ assets/                      脱敏样例 PDF
```

## 脚本快速开始

依赖：Windows + Python 3.10，`pip install python-docx pymupdf pywin32`；装 Word；字体宋体/黑体/楷体/Times New Roman。

```bash
python scripts/make_default_template.py                       # 空白默认模板（含官方封面）
python scripts/toc_check.py templates/toc_user.txt            # 目录体检
python scripts/make_skeleton.py templates/toc_user.txt 骨架.docx templates/frontmatter_template.py
python scripts/toc_guard.py templates/toc_user.txt 骨架.docx  # 目录闸门
python scripts/check_docx.py 终稿.docx                         # 成稿体检
python scripts/check_extra.py 终稿.docx                        # 连带下标 / 缩进 / 符号斜体
python scripts/polish_lint.py 终稿.docx                        # 润色体检
python scripts/term_guard.py 改前.docx 改后.docx                # 术语护栏：术语被替换即报
python scripts/batch_pdf.py 终稿.docx                          # 更新域 + 导 PDF
```

## 关键格式参数

A4；上 25 下 20 左 25 右 20 mm；正文宋体小四、固定行距 20 pt、首行缩进 2 字符；章标题黑体小二居中段后 30~36 pt；图表题宋体五号、题末无标点、附图说明小五；三线表；参考文献五号、固定 17 pt；页眉从第 1 章起；正文页码从 1 起。

## 适用与不适用

- **适用**：福建理工大学硕士/博士学位论文的结构、内容、格式、文献、审查、答辩修订。
- **不适用**：期刊投稿、从零做研究、纯语言润色、模拟审稿。

## 说明

- **校名图片**（`templates/assets/校名logo.png`）版权归 **福建理工大学**，取自学校官网，**仅限用于本校学位论文**。
- `references/精读报告/` 涉及他人学位论文，未包含在公开仓库。
- `assets/` 样例 PDF 已脱敏（姓名替换、学号导师基金为占位符）。

## 许可

除 `templates/assets/校名logo.png` 外，其余内容采用 MIT License，见 `LICENSE`。
