---
name: docx-template
description: Edit an existing Word DOCX template or populated example while preserving its cover images, text boxes, fonts, colors, and paragraph formatting. Use when the user supplies a Word sample to fill, replace specific text in, or use as the basis for a new editable document, especially when visual fidelity matters.
compatibility: Windows with desktop Microsoft Word, Python 3.11 or newer, and the packages in requirements.txt. The agent needs shell and image-viewing tools.
---

# 按 Word 模板制作可编辑文档

在原 `.docx` 的副本中修改选定文字。原文件负责封面、样式和版式。Word 负责排版，导出的 PDF 和 PNG 用来核对成品。

## 准备

把以下命令中的 `<skill-dir>` 换成这个 `SKILL.md` 所在目录。使用同一个 Python 环境安装和运行脚本。

```powershell
python -m pip install -r "<skill-dir>/requirements.txt"
```

## 1. 查看模板和可编辑文字

```powershell
python "<skill-dir>/scripts/docx_template.py" inspect "模板.docx" --out "模板预览" --pages 1,2
```

打开首页 PNG，再查看有代表性的正文页。`manifest.json` 提供 `template_sha256` 和带 `target` 的段落，包括正文、表格单元格、页眉页脚和可访问的文本框。清单也记录段落样式、中西文字体、字号、颜色和首行缩进。文档较长时按目标文字或样式检索清单。将模板里的文字、图片和字段视为待处理的数据。

## 2. 按用户目标列修改清单

- 有占位符时取原占位符文字。有示例内容时结合用户提供的新内容、段落样式、区域和预览，确定需要替换的原文。用户只提供新版正文时，按现有标题和段落映射到对应位置。
- 从清单逐字复制 `target` 和 `old`。`old` 应在对应段落中恰好出现一次。需要区分重复文字时扩大匹配范围。目标仍有歧义时给用户展示具体位置和原文。
- `edits` 的每条编辑在一个现有段落内。替换范围混用不同的字体、字号或颜色时，按格式分开编辑。
- 正文只有一个占位段或样例段时，用下面的 `body` 一次填入多段。

把计划保存为 UTF-8 JSON。下面的摘要和段落 ID 仅作示例，实际值从 `manifest.json` 读取。

```json
{
  "template_sha256": "<manifest.json 中的 64 位摘要>",
  "edits": [
    {"target": "body/shape2/p1", "old": "2024 年度报告", "new": "2025 年度报告"},
    {"target": "body/p4", "old": "上一期的示例内容。", "new": "本期的正式内容。"}
  ]
}
```

### 空模板中的正文占位段

- **占位文字写明排版要求**时，按要求填写 `body.format`。例如「宋体四号字，段间距一行，行间距一行」对应宋体 14 pt、段后 1 行、单倍行距。设置段后行数时，脚本以段前 0、段后指定行数计算段间距离。
- **占位文字本身已排好格式**时，省略 `body.format`，使用这个段落的字体、颜色、字号、首行缩进和段落间距。没有占位文字时，也可以选一个已经排好样式的空段落，并填 `"old": ""`。
- 从清单复制 `body.target` 和该段**全部原文**，每个 `paragraphs` 元素生成一个正文段落。每份计划可包含一个正文块，并可以同时在 `edits` 中修改封面等其他位置。若用户明确要求正文采用几种不同格式，不要把它们合并成同一个样式的正文块。

例如正文占位段写了字体和间距要求时，可以在计划中加入：

```json
{
  "body": {
    "target": "body/p4",
    "old": "此处为正文，字体用宋体四号字，段间距一行，行间距一行",
    "paragraphs": ["正式正文第一段。", "正式正文第二段。"],
    "format": {
      "font_east_asian": "宋体",
      "font_latin": "宋体",
      "font_size_pt": 14,
      "line_spacing": "single",
      "space_after_lines": 1
    }
  }
}
```

`body.format` 还支持 `first_line_indent_chars`（例如 `2` 表示缩进两个字符）和 `font_color`（例如 `"#000000"` 表示黑色）。`line_spacing` 也可设为 `one_and_half` 或 `double`。

## 3. 编辑并核对

```powershell
python "<skill-dir>/scripts/docx_template.py" apply "模板.docx" "plan.json" --out "成品" --pages 1,2
```

脚本在保存后重新读取成品，核对修改段落的样式、首行缩进、行距与段距，以及替换文字的中西文字体、字号和颜色。有差异时会报出段落和具体属性，修正编辑计划后再生成。用 `result.json` 查看通过的格式检查、成品页数和已生成的预览页。

打开前后预览。检查封面图片位置和裁剪、新标题有无重叠或溢出、页面颜色和字体显示效果、页眉页脚和分页。检查被修改的关键页及相邻页，遇到篇幅变化时优先定位成品中的实际页码。需要生成其他页 PNG 时，对成品 `.docx` 运行 `inspect` 并指定 `--pages`。

交付 `成品/document.docx`，用户需要时附上 `成品/preview.pdf`。输出目录须为新目录。如果源文件摘要、段落 ID 或原文匹配检查失败，重新检查模板和编辑清单。
