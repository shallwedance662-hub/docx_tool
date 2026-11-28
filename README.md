# docx_tool

让 Agent 直接在**你现有的 Word 模板**上生成或填写文档：保留封面图片、文本框、页眉页脚、字体和段落版式，并在交付前用 PDF 和页面图片核对效果。

仓库中的 Skill：[`skills/docx-template`](skills/docx-template)

## 它解决什么问题

用 `python-docx` 读模板，很容易漏掉浮动图片、文本框和“首页不同”的页眉页脚；重排正文后，封面和版式也常常走样。

这个 Skill 换了一个思路：**不重建文档，只改原模板副本中指定的文字**。封面、样式和版式仍由原文件负责，排版由桌面 Word 完成，最后导出 PDF 和关键页 PNG 供人工或 Agent 复查。

适合课程实验报告、公文、合同、周报等已经有一份既定模板的文档。

## 主要能力

- **原位修改**：正文、表格单元格、页眉页脚、文本框里的指定文字。
- **多段正文**：把一个占位段或样例段扩展为多段，继承样例的字体、字号、颜色、缩进和间距；也可以按占位文字里的要求设置格式，例如“宋体四号、段后 1 行、单倍行距”。
- **格式回读校验**：保存后重新打开成品 DOCX，逐项核对样式、首行缩进、行距、段距、中西文字体、字号和颜色，能抓出“标题被改成蓝色”这类问题。
- **视觉验收**：导出 PDF，并把指定页渲染成 PNG，便于对比修改前后的封面、分页和图表。
- **防误改**：编辑计划绑定模板 SHA-256；用“段落 ID + 唯一原文”定位；拒绝重叠编辑、过期计划和不存在的原文；输出目录必须是新目录，不覆盖已有文件。

## 环境要求

| 项目 | 要求 |
| --- | --- |
| 操作系统 | Windows 10/11（必须） |
| Office | 桌面版 Microsoft Word 2016/2019/2021/365 |
| Python | 3.11 或更高 |
| Python 依赖 | `pywin32`、`pypdfium2`、`Pillow` |
| Agent | 支持 Skills，并能执行 shell 命令、查看图片 |

WPS、LibreOffice 和无桌面会话的服务器环境不支持。微软也不支持在无人值守的服务端自动调用 Word。

## 安装

1. 克隆或下载本仓库。

2. 把 [`skills/docx-template`](skills/docx-template) 整个文件夹复制到 Agent 客户端的 Skills 目录：

   | 客户端 | 全局目录 | 项目目录 |
   | --- | --- | --- |
   | Claude Code | `%USERPROFILE%\.claude\skills\` | `.claude/skills/` |
   | OpenCode | `%USERPROFILE%\.config\opencode\skills\` | `.opencode/skills/` |
   | 其他支持 Skills 的客户端 | 其 Skills 根目录 | 同左 |

3. 安装 Python 依赖：

   ```powershell
   python -m pip install -r "<skill-dir>\requirements.txt"
   ```

### PowerShell 一键安装（Claude Code 全局目录示例）

```powershell
$dst = "$env:USERPROFILE\.claude\skills"
New-Item -ItemType Directory -Force $dst | Out-Null
git clone --depth 1 https://github.com/shallwedance662-hub/docx_tool.git "$env:TEMP\docx_tool_skill"
Copy-Item -Recurse -Force "$env:TEMP\docx_tool_skill\skills\docx-template" $dst
python -m pip install -r "$dst\docx-template\requirements.txt"
```

已手动下载仓库时，可以跳过 `git clone`，把 `Copy-Item` 的源路径换成你本地的 `skills\docx-template`。

### 验证安装

```powershell
python "$env:USERPROFILE\.claude\skills\docx-template\scripts\docx_template.py" --help
```

能打印 `inspect` 和 `apply` 两个子命令即可。

## 快速开始

把模板和新内容交给 Agent，例如：

> 用 `docx-template` Skill 按这份报告排版。封面改成「2025 年度巡检报告」，把示例正文换成附件里的文字。核对首页图片、标题和分页，给我可编辑的 Word 文件和 PDF。

Agent 会依次完成：查看模板和页面预览 → 生成编辑计划 → 修改副本 → 回读校验格式 → 交付 DOCX、PDF 和预览图。

### 手动使用

```powershell
# 1. 查看模板，生成段落清单和页面预览
python "<skill-dir>\scripts\docx_template.py" inspect "模板.docx" --out "模板预览" --pages 1,2

# 2. 按 manifest.json 写编辑计划 plan.json（见下）

# 3. 应用计划，输出成品和验收文件
python "<skill-dir>\scripts\docx_template.py" apply "模板.docx" "plan.json" --out "成品" --pages 1,2
```

`inspect` 生成 `manifest.json` 和 `page-001.png` 等预览图。`apply` 生成 `document.docx`、`preview.pdf`、页面 PNG 和 `result.json`。

最小编辑计划：

```json
{
  "template_sha256": "<manifest.json 中的 64 位摘要>",
  "edits": [
    {"target": "body/shape2/p1", "old": "2024 年度报告", "new": "2025 年度报告"},
    {"target": "body/p4", "old": "上一期的示例内容。", "new": "本期的正式内容。"}
  ]
}
```

正文只有一个占位段时，用 `body` 一次填入多段：

```json
{
  "template_sha256": "<manifest.json 中的 64 位摘要>",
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

`body.format` 还支持 `first_line_indent_chars`（如 `2`）和 `font_color`（如 `"#000000"`）；`line_spacing` 可取 `single`、`one_and_half`、`double`。

更完整的字段说明、定位规则和验收步骤见 [`SKILL.md`](skills/docx-template/SKILL.md)。

## 工作原理

1. **inspect**：把模板复制到临时目录，只读打开，列出正文、表格、页眉页脚和文本框中的段落，并记录样式、字体、字号、颜色、缩进；同时导出 PDF 和页面图片。
2. **规划**：Agent 结合用户目标、页面预览和段落清单，写出 `edits` 或 `body`，`old` 必须是对应段落中恰好出现一次的原文。
3. **apply**：校验模板摘要和原文，确认没有域代码、修订或重叠编辑；在副本中替换文字，保存。
4. **回读校验**：重新打开保存后的 DOCX，核对修改段落的段落格式和替换文字的字符格式，有差异直接报错。
5. **交付**：导出 PDF 和指定页 PNG，供人工检查封面、分页和图表；不通过就修正计划重来。

## 目录结构

```text
skills/docx-template/
├── SKILL.md                # Agent 使用说明与约束
├── requirements.txt
└── scripts/
    └── docx_template.py    # inspect / apply 命令入口
```

## 已知限制

- 仅支持 Windows + 桌面版 Word，不支持 macOS、Linux、WPS、LibreOffice。
- 只处理 `.docx`；一次编辑计划只支持一个多段正文块。
- 每条编辑必须落在同一个现有段落内，不新增或删除章节、不自动生成目录。
- 含域代码或修订的段落会被拒绝修改；链接文本框会跳过。
- 正文篇幅变化会导致 Word 重新分页，交付前必须对照页面预览检查。
- 输出目录必须不存在，避免覆盖已有成品。

## 常见问题

| 现象 | 原因与处理 |
| --- | --- |
| `This skill requires Windows and desktop Word.` | 当前不是 Windows 环境，或缺少桌面版 Word。 |
| `Install the skill's requirements.txt first.` | 未安装依赖，按上文第 3 步执行 `pip install`。 |
| `Word opened the working copy read-only.` | 模板被 Word 或其他程序占用，关闭后重试。 |
| `Output already exists: ...` | 换一个新的 `--out` 目录，工具不会覆盖已有文件。 |
| `old text must occur exactly once` | 原文不唯一或与清单不一致；扩大匹配范围，重新从 `manifest.json` 复制。 |
| `The template changed since inspection.` | 模板在检查后被修改，重新 `inspect`。 |
| 标题变成蓝色/字体不对 | 工具会在回读时报告差异；按提示修正 `plan.json` 后重跑。 |

## 安全与隐私

- 文档只在本机处理，不上传网络。
- 打开文档时强制禁用宏，不更新外部链接。
- `manifest.json` 和预览图可能包含文档原文，分享前注意脱敏。

## 许可证

[GPL-3.0](LICENSE)

## Contributing

欢迎提交 issue 和 PR。反馈问题时请附上 Word 版本、复现步骤和脱敏后的模板，便于定位。

---

## English summary

`docx_tool` is an agent skill for editing an existing Word template in place. It keeps cover images, text boxes, headers and layout intact, verifies fonts/colors/indentation after saving, and exports PDF plus page images for visual review. Requirements: Windows, desktop Microsoft Word, Python 3.11+, and the packages in `skills/docx-template/requirements.txt`.
