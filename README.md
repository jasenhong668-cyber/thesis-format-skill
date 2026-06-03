# Thesis Format Skill

一个用于 Codex 的中文论文格式检查与排版 Skill，适合高校课程论文、学位论文或类似 `.docx` 学术文档的格式审查和自动修复。

## 功能

- 按论文规范检查中文摘要、英文摘要、目录、正文、图表、公式、参考文献、附录和致谢等部分。
- 区分“只检查”和“生成修正版”两种流程，避免在用户只要求审查时改动原文档。
- 复用内置脚本完成 `.docx` 结构审查、格式修复、Word/PDF 渲染和页面截图检查。
- 默认生成新的修正版文档，并保留源文件备份，不覆盖原始论文。

## 目录结构

```text
.
├── SKILL.md
├── agents/
│   └── openai.yaml
└── scripts/
    ├── thesis_check_pipeline.py
    ├── thesis_docx_format.py
    ├── thesis_fix_pipeline.py
    ├── thesis_format_audit.py
    ├── thesis_render_check.py
    └── thesis_word_finalize.py
```

## 安装

将本仓库复制或克隆到 Codex skills 目录：

```powershell
git clone https://github.com/jasenhong668-cyber/thesis-format-skill.git "$env:USERPROFILE\.codex\skills\thesis-format"
```

如果目录已存在，请先备份或改用其他目标目录。

## 使用示例

在 Codex 中可以这样请求：

```text
使用 thesis-format 检查这篇论文的格式。
```

```text
使用 thesis-format 修复这篇论文的格式，并生成修正版。
```

```text
先检查并指出问题，再按 thesis-format 生成修正版。
```

## 工作流程

- 只检查：运行只读审查流程，输出格式问题、规范要求和修改建议，不改动原文档。
- 修复排版：复制原文档并生成新的修正版 `.docx`。
- 检查并修复：先审查原文档，再生成修正版，最后对修正版再次检查。

## 注意事项

- 本 Skill 面向 Word `.docx` 文档。
- 页面渲染检查依赖本机可用的 Microsoft Word、LibreOffice 或 Poppler 等环境。
- 如果渲染环境不可用，仍可完成结构和样式审查，但无法完成最终页面截图视觉检查。
- 论文规范细节以 `SKILL.md` 中的要求为准。
