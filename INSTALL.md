# 安装（含「让 agent 帮你装」）

三种方式，任选其一。**推荐方式 A**：把一段话丢给 agent，它装完会自检并报给你。

---

## 方式 A：让 agent 代装（推荐）

把下面整段复制给你的 agent（Claude Code / DeepSeek Harness / Cursor / Codex 等任何能执行命令的 agent）：

```
# 任务

把 GitHub 上的「福建理工大学学位论文 skill」安装到本机，装完自检并报告。只做安装，不要改我的论文文件。

【仓库】https://github.com/bixiaoxinla359/fujian-university-thesis-skill
【目标目录】
  Windows:  %USERPROFILE%\.dsh\skills\fujian-university-thesis
  macOS/Linux:  ~/.dsh/skills/fujian-university-thesis

【步骤】
1. 检查 git 是否可用；不可用就用下面任一方式下载压缩包：
   - curl -L https://github.com/bixiaoxinla359/fujian-university-thesis-skill/archive/refs/heads/main.zip -o skill.zip
   - 或 gh api repos/bixiaoxinla359/fujian-university-thesis-skill/zipball/main > skill.zip
2. 克隆或解压到目标目录（目录已存在则先备份为 .bak 再覆盖）。
   注意：压缩包解压后通常多一层同名目录，要把里面的内容提到目标目录根部。
3. 安装依赖（缺哪个装哪个，不要升级其他包）：
   pip install python-docx pymupdf pywin32
   （pywin32 仅 Windows 需要，用于调 Word 更新目录域、导 PDF）
4. 自检：
   cd 目标目录 && python selfcheck.py
   期望输出：引用文件 0 缺失、打印目录树与写作规范字数（约 3.6 万字）。
5. 抽查脚本能否运行（不产出文件也可以）：
   python scripts/toc_check.py templates/toc_user.txt
   期望：输出「目录 74 条：问题 N 项，提示 M 项」。
6. 报告：安装路径、版本（读 SKILL.md 的 metadata.version）、自检结果、依赖安装情况、任何报错原文。

【约束】
- 不要修改仓库里的任何文件，不要改我的论文或桌面文件。
- 不要把 skill 装进项目仓库（除非我明确要求），默认装到用户级 skills 目录。
- 装完不要自动开始改论文，等我下一步指令。
```

agent 装完后，你这边**新开一个会话**，说「用 fujian-university-thesis skill」即可被识别。

---

## 方式 B：手动安装

```bash
# 1) 取仓库
git clone https://github.com/bixiaoxinla359/fujian-university-thesis-skill.git
# 或下载 zip 后解压

# 2) 放到用户级 skills 目录
# Windows（PowerShell）
Move-Item .\fujian-university-thesis-skill "$env:USERPROFILE\.dsh\skills\fujian-university-thesis"
# macOS / Linux
mv fujian-university-thesis-skill ~/.dsh/skills/fujian-university-thesis

# 3) 依赖
pip install python-docx pymupdf pywin32

# 4) 自检
cd ~/.dsh/skills/fujian-university-thesis && python selfcheck.py
```

---

## 方式 C：只在某个项目里用（不装到用户级）

```bash
cd 你的论文目录
git clone https://github.com/bixiaoxinla359/fujian-university-thesis-skill.git .thesis-skill
```

然后在该目录里把 `.thesis-skill/SKILL.md` 的路径告诉 agent，或把 `.thesis-skill` 加入项目的 skills 搜索路径。

---

## 验证安装成功

```bash
cd ~/.dsh/skills/fujian-university-thesis
python selfcheck.py                 # 引用文件无缺失
python scripts/toc_check.py templates/toc_user.txt
python scripts/make_default_template.py /tmp/测试模板.docx   # 能生成 9 页空白模板
```

三条都通过即安装成功。

---

## 升级

```bash
cd ~/.dsh/skills/fujian-university-thesis && git pull
```

如果你装的是 zip 包，重新下载覆盖即可（先备份自己的 `frontmatter.py` 等私人修改）。

## 卸载

删除该目录即可；不会影响你的论文文件（skill 只在被调用时读写你指定的文件）。

## 常见问题

| 现象 | 原因 | 处理 |
|---|---|---|
| agent 说找不到 skill | 装到了项目目录而非 `~/.dsh/skills` | 移到用户级 skills 目录，重开会话 |
| `selfcheck.py` 报文件缺失 | 解压时多套了一层目录 | 把内层目录内容提到根部 |
| 生成 docx 报 `No module named docx` | 依赖没装 | `pip install python-docx` |
| 目录页码不更新 | 没装 Word 或 pywin32 | Windows 装 Office + `pip install pywin32`；无 Word 时在 Word 里手动 F9 |
| 中文乱码 | 控制台编码 | `chcp 65001` 或设 `PYTHONIOENCODING=utf-8` |
| 校名图片缺失 | `templates/assets/校名logo.png` 没随包 | 从仓库重新拉取；缺图时代码自动回退文字校名 |
