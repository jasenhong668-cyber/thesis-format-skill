---
name: thesis-format
description: Apply the complete Chinese thesis formatting requirements from the provided specification screenshots. Use when generating, revising, checking, or formatting thesis content or thesis documents, including Chinese and English abstracts, table of contents, body text, headings, figures, tables, formulas, references, appendices, acknowledgements, symbol descriptions, and figure or table lists.
---

## 固定检查与修改入口

本 skill 必须区分“检查”和“修改”两个流程，除非用户明确要求修改，否则不得生成修正版或改动原文件。

- 当用户说“检查、审查、复查、看看哪里有问题”时，只运行只读检查入口：

```powershell
& "C:\Users\HONG\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" "C:\Users\HONG\.codex\skills\thesis-format\scripts\thesis_check_pipeline.py" "输入文件.docx"
```

只读检查入口会运行结构/样式审查和 Word/PDF/PNG 页面视觉检查；不得修改输入 `.docx`。

- 当用户说“修改、修复、排版、改好、生成修正版、按 thesis-format 改”时，运行修复入口：

```powershell
& "C:\Users\HONG\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" "C:\Users\HONG\.codex\skills\thesis-format\scripts\thesis_fix_pipeline.py" "输入文件.docx"
```

修复入口必须复制原文件并生成新 `.docx`，默认输出 `原文件名_thesis-format-fixed.docx`，同时保留 `原文件名_thesis-format-fixed.source-backup.docx`。除非用户明确要求覆盖，不得覆盖原文件。

- 当用户说“检查并修改”时，先运行只读检查入口，再运行修复入口，最后对修正版运行检查入口。

正常情况下不要重新编写同类预处理、审查、Word 导出、渲染或修复脚本；优先复用本 skill 的 `scripts/` 中已有脚本。

## 快速 DOCX 审查/排版入口

当用户要求用本 skill 审查、检查、修改或排版 `.docx` 论文时，优先使用 bundled script，避免重新编写临时 Python 脚本。

1. 先确认输入文件路径；如果用户没有指定输出路径，默认输出为原文件同目录下的 `原文件名_thesis-format.docx`，不得覆盖原文件。
2. 只读审查时运行：

```powershell
& "C:\Users\HONG\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" "C:\Users\HONG\.codex\skills\thesis-format\scripts\thesis_docx_format.py" "输入文件.docx" --audit
```

3. 需要生成修正版时运行：

```powershell
& "C:\Users\HONG\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" "C:\Users\HONG\.codex\skills\thesis-format\scripts\thesis_docx_format.py" "输入文件.docx"
```

4. 脚本覆盖摘要、目录、正文标题、正文段落、图题、表题、公式编号、参考文献、附录和致谢的基础格式。封面重建、动态目录刷新、页眉页脚和最终渲染检查仍按具体文档情况处理。
5. 若脚本报错或分类明显不符合文档结构，再读取脚本或文档内容进行针对性修复；不要在正常路径下重新生成同类预处理脚本。

# 论文格式规范

## 全局字体优先规则

无论摘要、目录、标题、正文、图表题注、公式编号、参考文献、附录或致谢，凡出现英文字符、阿拉伯数字、罗马数字、公式编号、文献编号、页码、英文标点参与的英文片段，均使用 Times New Roman。中文字符仍按对应栏目要求使用黑体、宋体等中文字体。检查格式时不得因纯英文或数字片段未使用中文字体而判为不合格。

## 使用范围

当用户需要生成、修改、检查或排版论文文档时，按照以下格式规范执行。所有格式要求必须严格遵循，不得省略截图或用户提供规范中的任何文字信息。

## 执行流程

1. 识别文档中的中文摘要、英文摘要、目录、正文、图表、公式、参考文献、附录、致谢、符号说明、图和附表清单等部分。
2. 将每个部分映射到本 skill 对应条目，不得混用“摘要”“目录”“正文”“其它”的格式。
3. 生成、修改或检查文档时，逐项匹配栏目名称、示例和要求。
4. 中文字体、英文字体、字号、行距、段前、段后、缩进、对齐方式、编号规则、题注位置必须按对应条目执行。
5. 若用户提供 Word、Markdown、LaTeX 或其他文档内容，应根据本 skill 将对应部分转换或排版为对应格式规范。
6. 若用户要求检查格式，应逐项指出不符合规范的位置，并给出应修改为的格式。

## 1. 摘要格式规范

|  | 中 文 摘 要 | 英 文 摘 要 |
|---|---|---|
| 标题 | 黑体三号字居中，1.5 倍行距，段前 1.5 行，段后 1.5 行 | Times New Roman 字体 20 磅居中，1.5 倍行距，段前 1.5 行，段后 1.5 行 |
| 摘要正文 | 宋体小四号字，1.5 倍行距，段前段后 0 行 | Times New Roman 字体 16 磅，行距 20 磅，段前段后 0 磅 |
| 关键词 | 同上，“关键词”三字加粗 | 同上，“Key Words”两词加粗 |

## 2. 目录格式规范

|  | 示 例 | 要 求 |
|---|---|---|
| 标题 | 目录 | 黑体三号，加粗居中，1.5 倍行距，段前 1.5 行，段后 1.5 行 |
| 前言、摘要、ABSTRACT |  | 黑体四号，罗马数字Ⅰ、Ⅱ、Ⅲ等标明页码，1.5 倍行距，段前 0 行，段后 0 行，两端对齐，页码右对齐 |
| 一级节标题目录 | 1 绪论 | 黑体四号，页码按照实际标注，1.5 倍行距，段前 0 行，段后 0 行，两端对齐，页码右对齐 |
| 二级节标题目录 | 1.1<br>1.2 | 宋体四号字，页码按照实际标注，1.5 倍行距，段前 0 行，段后 0 行，两端对齐，页码右对齐 |
| 参考文献、致谢、附录 |  | 黑体四号字，页码按照实际标注，1.5 倍行距，段前 0 行，段后 0 行，两端对齐，页码右对齐 |

## 3.8 正文

|  | 示 例 | 要 求 |
|---|---|---|
| 一级标题 | 1 ××× | 黑体三号居中，1.5 行距，段前 1.5 行，段后 1.5 行，章序号与章名间空一个汉字符，每章另起一页 |
| 二级标题 | 1.3 ××× | 黑体四号顶左，1.5 倍行距，段前 1 行，段后 1 行，序号与题名间空一个汉字符 |
| 三级标题 | 1.3.1 ××× | 黑体小四号字顶左，1.5 倍行距，段前 1 行，段后 1 行，序号与题名间空一个汉字符 |
| 四级标题 | 1.3.1.1 ××× | 宋体小四号字顶左，1.5 倍行距，段前 1 行，段后 1 行，序号与题名间空一个汉字符 |
| 段落文字 | ××××××<br>××××××<br>××××××<br>××× | 宋体小四号字（英文用 Times New Roman 体 12 磅），两端对齐书写，段落首行左缩进 2 个汉字符。1.5 倍行距（段落中有数学表达式时，可根据表达需要设置该段的行距），段前 0 行，段后 0 行。 |
| 图序、图名 | 图 2.1 ××× | 置于图的下方，宋体五号字居中，1.5 倍行距，段前 0 行，段后 0 行，图序号与图名文字之间空一个汉字符宽度 |
| 表序、表名 | 表 3.1 ××× | 置于表的上方，宋体五号字居中，1.5 倍行距，段前 0 行，段后 0 行，表序号与表名文字之间空一个汉字符宽度 |
| 公式 | （3.2） | 序号加圆括号，右顶格排 |

## 3.9 其它

| 内 容 | 要 求 |
|---|---|
| 图和附表清单 | 标题要求同各章标题，正文部分：宋体五号字（英文用 Times New Roman 体 10.5 磅），1.5 行距，段前段后 0 行 |
| 符号说明 | 标题要求同各章标题，正文部分：宋体五号字（英文用 Times New Roman 体 10.5 磅），1.5 行距，段前段后 0 行 |
| 参考文献 | 标题要求同各章标题，正文部分：宋体五号字（英文用 Times New Roman 体 10.5 磅），1.5 倍行距，段前段后 0 行 |
| 附录 | 标题要求同各章标题，正文部分：宋体小四号字（英文用 Times New Roman 体 12 磅），两端对齐书写，段落首行左缩进 2 个汉字符。1.5 倍行距（段落中有数学表达式时，可根据表达需要设置该段的行距），段前 0 行，段后 0 行。 |
| 致谢 | 标题要求同各章标题，正文部分宋体小四号字，1.5 倍行距，段前段后 0 行 |

## 页面渲染检查流程

完成 `.docx` 结构和样式属性检查后，必须尝试运行页面渲染检查脚本：

```powershell
& "C:\Users\HONG\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" "C:\Users\HONG\.codex\skills\thesis-format\scripts\thesis_render_check.py" "输入文件.docx" --output-dir "输出渲染目录" --emit-pdf
```

脚本优先使用 Microsoft Word COM：先复制输入 `.docx` 到渲染目录，再只读打开副本并导出 PDF，随后用 Poppler/pdftoppm 生成页面 PNG。若 Word 导出失败，再尝试 LibreOffice/soffice。视觉检查重点看目录、页码、标题分页、图表题注、公式编号、表格、页眉页脚、文字溢出和重叠。

脚本还会输出页面稀疏度扫描结果：`PAGE_SCAN_OK` 表示未发现疑似空白/稀疏页；`PAGE_SCAN: page-XX.png blank-like` 表示疑似空白页；`PAGE_SCAN: page-XX.png sparse` 表示内容很少，需结合目录、英文关键词页、参考文献末页等上下文判断是否正常。不得把稀疏页自动判定为错误，必须打开对应 PNG 视觉确认。

若输出 `RENDER_SKIPPED`，说明当前机器缺少 Word 自动化、Poppler 或 LibreOffice；此时可以继续给出结构/样式检查结论，但必须明确说明未完成页面截图视觉检查。

正常情况下不要重新编写渲染探测脚本；优先复用本 skill 的 `scripts/thesis_render_check.py`。

## 检查输出要求

检查格式时，按“位置 / 当前问题 / 规范要求 / 修改建议”的形式输出。若无法从源文件判断某项格式，例如 Word 样式属性未保留或 PDF 文字无法反推字号，应明确标注“需在原始可编辑文件中确认”，不要臆测为合格。
