---
name: doc-format-match
description: 按一份范文 PDF 的版式，把 Word 稿排成同样格式的 PDF；或把 PDF 转成保留表格、图片的 Word。用户说"按这个格式做""照范文排版""PDF 转 Word 注意格式"时使用。
---

# 按范文排版 / PDF 转 Word

本 skill 所在目录记为 `$SKILL_DIR`（即本仓库根目录）。字体在 `$SKILL_DIR/fonts/`（Liberation Serif ≈ Times New Roman，Noto Serif SC ≈ 宋体），脚本在 `$SKILL_DIR/scripts/`。

依赖：`pip install pymupdf python-docx typst`（缺就装），以及 poppler 的 `pdftoppm`。

## A. 按范文排版成 PDF

1. **量范文**：`python3 $SKILL_DIR/scripts/inspect_pdf.py 范文.pdf 1,2,末页`，得到纸张、边距、首行缩进、各级标题/正文/图题/参考文献的字体字号和行距。再查看生成的 `/tmp/sample-*.png`，确认视觉细节：标题是否居中加粗、表格是否三线表、图题位置、参考文献是否另起页、引用是否上标、页码位置。
2. **读用户稿**：用 python-docx 按 body 顺序遍历段落和表格；保留 run 的斜体和上下标；图片从 `a:blip` 的 `r:embed` 取出；按文本规则识别类型（题目、摘要/关键词、"1　"一级标题、"2.1　"二级标题、"图n/表n"题注、参考文献条目）。用户自己改过的内容以用户版为准，不要擅自补回或删除。
3. **生成 typst**：参照 `scripts/docx_to_pdf_like_sample.py`。要点：
   - 所有文字转义 typst 特殊字符；标题用纯文本，不要塞带格式的 run（容易括号不配对）。
   - 图片放进 `block(width: 100%, ..., align(center, image(...)))`，**必须 `width: 100%`，否则不居中**。很高的图缩到约 0.7 倍，避免大片留白。
   - 公式图片改写成 typst 数学 `$ ... $`，右侧放编号 (n)。
   - 表题和表格包进 `block(breakable: false)`，防止分页拆开；三线表用 `table.hline`。
   - 正文引用 [n] 转上标；参考文献统一 [n] 编号，"DOI:" 转成 https://doi.org/ 链接。
4. **编译与检查**：`typst.compile('x.typ', output='x.pdf', font_paths=['$SKILL_DIR/fonts'])`。用 `pdftoppm` 渲染成图，逐页检查居中、分页留白、表格、公式和参考文献，修好再交付。

## B. PDF 转 Word（保留表格和图片）

pdf2docx 直接转会把矢量图表拆成碎表格，不要直接交付。参照 `scripts/pdf_to_docx_reference.py`：

- 用 PyMuPDF 逐行取文字，保留粗斜体、上下标和 Symbol 字体私用区字符映射；去掉页眉页码；按缩进分段，拼接跨行连字符。
- 图和公式按页面坐标裁成 300 dpi 图片插入；数据表重建成真正的 Word 表格（含合并单元格），数值与 PDF 原文逐一核对。
- **图片所在段落的行距必须设为单倍**，否则会被正文的固定行距压成一条线。

## 交付

交付文件时用一句话说明做了什么、有哪些取舍（例如公式保留为图片、参考文献保留英文）。
