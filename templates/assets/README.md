# templates/assets 使用说明

## 校名logo.png

- **内容**：校徽 + 林纾手迹书法校名 “福建理工大学” + 英文校名。
- **来源**：福建理工大学官网（www.fjut.edu.cn）首页头部标识图。
- **版权**：归 **福建理工大学** 所有。
- **使用范围**：**仅限用于本校学位论文封面**；不得用于其他用途、不得再分发、不得修改后另作他用。
- **在模板中的位置**：封面，居中，宽 9.6 cm（`build_thesis._cover_logo()`、`make_default_template`）。
- **缺图回退**：若该文件缺失，代码自动退回“文字校名 + 下横线”的旧版式，不会中断生成。

## frontmatter_template.py

封面/摘要占位字段模板，复制为 `frontmatter.py` 后按实际情况填写。

## toc_user.txt

目录输入样例（74 条），供 `make_skeleton.py` / `toc_guard.py` 使用。
