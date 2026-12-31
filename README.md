# doc-format-match

按一份范文（PDF）的版式，把 Word 文稿重新排成同样格式的 PDF；也提供把论文 PDF 转成保留表格与图片的 Word 的参考脚本。

## 作为 Skill 使用

仓库根目录的 `SKILL.md` 是标准 Agent Skill 格式。以 Claude Code 为例：

```
git clone https://github.com/hanhang379-oss/doc-format-match.git ~/.claude/skills/doc-format-match
```

之后对它说"按这份范文的格式排版"或"把这个 PDF 转成 Word"，就会按 SKILL.md 的流程处理。

## 目录结构

```
doc-format-match/
├── fonts/                          # 排版用字体（与 scripts/ 同级，在仓库根目录）
│   ├── LiberationSerif-*.ttf       # 替代 Times New Roman
│   ├── NotoSerifSC*.otf            # 替代宋体
│   └── README.txt                  # 字体许可说明
├── scripts/
│   ├── inspect_pdf.py              # 量范文版式
│   ├── docx_to_pdf_like_sample.py  # Word → 范文格式 PDF
│   └── pdf_to_docx_reference.py    # PDF → Word 参考
├── SKILL.md                        # Agent skill 说明（Claude Code 等可直接加载）
├── README.md
└── LICENSE
```

请在仓库根目录运行下面的命令，`font_paths=['fonts']` 才能找到字体。

## 依赖

```bash
pip install pymupdf python-docx typst pillow
# 另需 poppler 的 pdftoppm（用于把页面渲染成图片检查）
```

## 1. 量范文的版式

```bash
python3 scripts/inspect_pdf.py 范文.pdf 1,2,15
```

输出纸张尺寸、常见左边距、各行字体字号、行距，并把这些页渲染到 `/tmp/sample-*.png`，用来目视确认标题样式、三线表、图题位置、参考文献格式等。

## 2. Word → 范文格式的 PDF

```bash
python3 scripts/docx_to_pdf_like_sample.py 我的稿子.docx paper.typ
python3 -c "import typst; typst.compile('paper.typ', output='paper.pdf', font_paths=['fonts'])"
```

脚本按段落文字识别结构：
- 第一段为标题；`摘要：` / `关键词：` 开头的段落；
- `1　引言` 形式为一级标题，`2.1　…` 为二级标题（数字后是全角空格）；
- `图 1　…` / `表 1　…` 为题注（表题与表格不跨页拆开）；
- `参考文献` 之后的段落为文献条目，统一成 `[n]`，`DOI:10.xxx` 转为 doi.org 链接；
- 正文里的 `[n]` 引用转成上标；Word 表格转成三线表（支持合并单元格）；图片居中。

版式参数（A4、页边距、10.5pt 正文、首行缩进 2 字、标题字号等）写在脚本末尾的 `pre` 里，按 `inspect_pdf.py` 量出的结果改即可。可选：在 `EN_ABS` / `EN_KW` 填英文摘要，在 `EQS` 填公式的 typst 写法替换公式图片。

字体：`fonts/` 内的 Liberation Serif（与 Times New Roman 等宽）和 Noto Serif SC（宋体替代），均为 SIL Open Font License。

## 3. PDF → Word（参考）

`scripts/pdf_to_docx_reference.py`：用 PyMuPDF 逐行提取文字（保留粗斜体、上下标），去页眉页码，按缩进分段；在 `R` 里填每页图/公式的纵向范围，裁成 300dpi 图片插入。经验：

- pdf2docx 直接转会把矢量图表拆成碎表格，不适合直接交付；
- 插图段落必须用单倍行距，否则会被正文的固定行距压成一条线；
- 数据表最好重建成真正的 Word 表格，并与原文核对数值。

## 常见坑

- typst 里图片要放进 `block(width: 100%, align(center, …))`，否则不会居中；
- 标题不要带格式 run 拼接，容易括号不配对；
- 生成后渲染成图逐页检查留白、分页和表格。

## License

MIT（脚本）。字体见各自许可。
