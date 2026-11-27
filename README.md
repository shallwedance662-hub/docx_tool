# docx_tool
处理已经有既定模板的文档，使agent严格根据模板文档规范你的文档。

## Word 模板 Agent Skill

把一份已有内容的 Word 文档作为底稿。Agent 读取段落清单并查看实际页面，提交指定文字的替换计划。脚本调用桌面 Word 编辑副本，生成可编辑的 DOCX，以及用于验收的 PDF 和页面图片。

## 安装

将整个 [`skills/docx-template`](skills/docx-template) 文件夹放进 Agent 客户端的 Skills 目录。OpenCode 项目可使用 `.opencode/skills/docx-template/`，Claude Code 项目可使用 `.claude/skills/docx-template/`。

运行机器需要 Windows、桌面版 Microsoft Word、可登录的桌面会话，以及 Python 3.11 或更高版本。安装 Python 依赖时使用 Skill 目录中的 `requirements.txt`。

## 用法

把 Word 模板和新内容交给 Agent，例如：

> 用 `docx-template` Skill 按这份报告排版。封面改成「2025 年度巡检报告」，把示例正文换成附件里的文字。核对首页图片、标题和分页，给我可编辑的 Word 文件和 PDF。

支持替换现有段落内的文字，包括常见的封面文本框、表格单元格和页眉页脚。正文只有占位段落时，可以填入多段文字，沿用示例段落的格式或按占位文字里的要求设置格式。脚本重新读取成品，核对修改段落的样式、首行缩进、行距、段距、中西文字体、字号和颜色。交付前对照页面预览确认封面和分页。包含 Word 字段或修订的段落，以及链接文本框，需单独处理。

命令、编辑计划示例和验收步骤见 [SKILL.md](skills/docx-template/SKILL.md)。
