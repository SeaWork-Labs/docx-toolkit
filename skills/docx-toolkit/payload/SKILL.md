---
name: docx-toolkit
display_name: Word高效办公
display_name_en: Word Efficient Office
description: Process Microsoft Word .docx documents - create, read, edit, format, review, merge, convert, and validate them, with structural inspection and page-level rendering checks. Use this skill when the user mentions Word, DOCX, office documents, reports, proposals, contracts, templates, tracked changes, comments, document layout, or converting/exporting DOCX to PDF or Markdown.
description_zh: 创建、读取、编辑、排版、审阅、合并、转换和校验 Word DOCX 文档，支持导出为 PDF / Markdown / 纯文本，并通过结构检查与逐页渲染保证交付质量。
description_en: Create, read, edit, format, review, merge, convert, and validate Word DOCX documents, export to PDF/Markdown/plain text, with structural and visual quality checks.
category: writing
version: 1.0.0
author: 半夏
agent_created: true
---

# Word高效办公

围绕 `.docx`（Microsoft Word）文档及面向 Word 的交付物工作。守住一条底线：用户给的内容、格式、语言、文件名、输出范围都不擅自改；除非用户明确要求，不要用 PDF / Markdown / 纯文本去替换 DOCX 本身。

## 任务路由

动手前先归类，再走对应流程：

- 读取/审阅：把正文、标题、表格、页眉页脚、批注、修订信息提出来，保留原有的章节与标签语义。
- 新建：先想清楚受众、用途、篇幅和视觉风格；缺失但不影响正确性的细节，用专业、克制的默认值补齐。
- 编辑：默认留原件、出新版，只做用户要求的局部改动；不无缘由重写全文，也不破坏既有样式。
- 套模板：以模板的页面、样式、编号、页眉页脚、表格规则为准，只替换要变的内容。
- 合并/拆分：保持源文件的顺序、标题层级、分页，保证可追溯；会变样的地方明说。
- 导出其它格式：把 DOCX 转成 PDF / Markdown / 纯文本，版式和内容尽量一致；命令见 @references/operations.md 的“转换与导出”。
- 高级审阅能力（批注、修订、目录、域、脚注、内容控件）：优先走可验证的 Word / LibreOffice 或 OOXML 路径；做不到的如实说明限制。

常见操作和代码示例见 @references/operations.md，交付前的检查项见 @references/quality-checklist.md。

## 默认工作流

1. 先确认输入文件存在、是有效 DOCX，以及是否需要保留原件。
2. 读入与任务相关的结构：文本、表格、图片、分节、样式、页眉页脚、批注、修订。
3. 选最小且可验证的实现方式：
   - 常规创建和编辑用 `python-docx`；
   - 格式转换、逐页渲染优先用 LibreOffice；
   - `python-docx` 够不着的特性才直接改 OOXML，且改前备份原文件。
4. 中间产物放独立临时目录，最终文件写到用户指定位置；没指定就用清楚、不会误覆盖的名字。
5. 对成品跑结构检查：

   ```bash
   python3 scripts/inspect_docx.py output.docx
   ```

6. 凡是新建、排版或动了布局的，再跑渲染检查：

   ```bash
   python3 scripts/render_docx.py output.docx --output-dir render
   ```

7. 逐页看渲染图。发现裁切、重叠、乱码、孤行、异常分页、表格溢出、页眉页脚错位，就修掉再渲染。
8. 只交付用户要的最终文件，并简要说明做了什么。除非用户要求，不把临时 PDF、页面图、调试文件也交出去。

## 创建与排版要求

- 标题用真正的 Word 样式，列表用编号，表格用表格结构；别拿空格、连续换行、特殊字符去硬凑版式。
- 先定页面、页边距、字体、字号、段落间距、标题层级、颜色、表格规则，再填内容。
- 中文正文优先常见中文字体，并配上兼容的拉丁字体；别依赖目标机器上可能没有的冷门字体。
- 表格列宽按内容分，允许正文换行，不锁死可能截断文字的行高；跨页表格要重复表头。
- 图片保纵横比、限制在版心宽度内；需要就加题注和替代文本。
- 目录、交叉引用、页码这类域，交付前更新；没有可靠更新手段时，说明首次用 Word 打开可能要“更新域”。
- 内容正确优先于好看。正式文档用克制、统一、能打印的视觉风格。

## 编辑与安全边界

- 不覆盖原文件，除非用户明确要求覆盖。
- 改动前记好源文件和目标文件；批量操作前先列出会动到的范围。
- 合同、证书、财务等敏感文档，不擅自改事实、数字、签名、印章、法律措辞。
- 不把密码、令牌、个人敏感信息写进脚本、模板、日志或技能文件。
- 删批注、接受修订、清元数据、解保护、去水印，都会改变审阅或合规状态，只在用户明确要求时做。
- 遇到损坏、加密、受保护或带宏的文件，先报状态；本技能只处理 `.docx`，不要把 `.docm` 静默改名成 `.docx`。

## 交付门槛

全部满足才算交付：

- 文件能正常作为 ZIP/OOXML 包打开，核心 XML 可解析；
- 正文、表格、图片、页眉页脚、分页都符合用户要求；
- 新建或动了布局的，已完成逐页渲染检查；
- 没混入多余批注、修订、外部链接、临时文本、占位符；
- 最终回复明确给出 DOCX 路径，且只说实际完成并验证过的结果。

如果 LibreOffice 或渲染工具不可用，可以只做结构检查后交付，但必须明说“未完成视觉渲染校验”，不能声称版式已通过检查。
