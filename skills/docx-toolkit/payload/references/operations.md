# DOCX 操作参考

仅在对应任务需要时读取本文件。优先采用能保留原文档结构且便于验证的方法。

## 依赖探测

开工前先确认环境里有哪些工具可用，再决定走哪条路径：

- `python-docx`：常规创建、读取、编辑的主力库。`python3 -c "import docx"` 能导入即可用。
- LibreOffice（`libreoffice` / `soffice`）：格式转换和逐页渲染的唯一可靠手段。`which libreoffice` 能找到即可。
- PDF 栅格化：`PyMuPDF`（`import fitz`）或 `pdf2image`+poppler，用于把渲染出的 PDF 转成 PNG。
- 缺失时直接告诉用户需要装什么，不要假装成功。

## 创建新文档

最省事也最稳的做法是从零用 `python-docx` 搭：

```python
from docx import Document
from docx.shared import Pt, RGBColor, Inches

doc = Document()
# 用内置标题样式，不要手工敲空格模拟层级
doc.add_heading("第一章 概述", level=1)
doc.add_paragraph("正文段落。")

# 表格：先定列宽，让文字可换行，不锁死行高
table = doc.add_table(rows=1, cols=3)
table.style = "Light Grid Accent 1"
hdr = table.rows[0].cells
hdr[0].text, hdr[1].text, hdr[2].text = "项目", "负责人", "状态"

doc.save("output.docx")
```

要点：标题用样式、字体用常见中文族（如宋体/微软雅黑）并配 Latin 字体、表格跨页要重复表头、图片限在版心宽度内并保纵横比。

## 读取与审阅

提取文本、表格、批注、修订：

```python
from docx import Document
doc = Document("input.docx")

for p in doc.paragraphs:
    print(p.style.name, p.text)

for t_idx, table in enumerate(doc.tables, 1):
    for row in table.rows:
        print([c.text for c in row.cells])

# 修订与批注属于高级能力，python-docx 只读得到有限信息，
# 更可靠的来源是 OOXML 里的 word/comments.xml 与 word/settings.xml
```

批注、修订、域、内容控件这类高级结构，直接读 OOXML 比依赖库更准；动它们前先备份原文件。

## 局部编辑

默认保留原件、输出新文件，只做用户要求的改动：

- 替换某段文字：定位 `paragraph`，改 `.runs` 的文本，避免整段重写破坏格式。
- 改样式：用 `paragraph.style = doc.styles["样式名"]`，不要手工拼格式。
- 批量替换：先列出匹配范围给用户确认，再写新文件。

## 图片

- 插入：`doc.add_picture("fig.png", width=Inches(6))`，尺寸用 `Inches`/`Cm`，不要像素硬塞。
- 提取：DOCX 是 ZIP 包，图片在 `word/media/` 下，用标准库 `zipfile` 直接读出来即可。

## 转换与导出

把 DOCX 导出成其它格式（新增能力，依赖 LibreOffice）：

```bash
# 转 PDF
python3 scripts/convert_docx.py input.docx --to pdf

# 转 Markdown（需 pandoc）
python3 scripts/convert_docx.py input.docx --to markdown

# 转纯文本
python3 scripts/convert_docx.py input.docx --to text
```

`scripts/convert_docx.py` 会在缺少 LibreOffice / pandoc 时给出可执行安装提示，不会静默失败。

## 结构检查与渲染检查

交付前两步验证：

```bash
# 结构检查：能否作为 OOXML 包打开、核心 XML 是否可解析、元素统计
python3 scripts/inspect_docx.py output.docx

# 渲染检查：逐页出 PNG，肉眼看版式
python3 scripts/render_docx.py output.docx --output-dir render
```

只有创建、排版或布局敏感的修改才必须做渲染检查；纯文本/结构类任务完成结构检查即可，但都要明确告诉用户做了哪一级验证。

## 直接改 OOXML 的边界

`python-docx` 不支持的高级特性（如复杂域、自定义部件）才直接解包改 XML。规则只有一条：改前备份，改完用 `inspect_docx.py` 验证包仍可正常打开。
