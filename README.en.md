# Word Layout Assistant

[简体中文](README.md) | [English](README.en.md)

A Windows desktop tool for batch-detecting Word document structure, normalizing fonts and sizes, adding missing titles, and generating multi-level numbering.

The UI uses a file list on the left, a role/style scheme table on the right, and preview / batch-format actions at the bottom.

> The current GUI is in Chinese. Button labels below are shown in Chinese with English explanations.

![UI preview](docs/界面预览.png)

## Features

- Batch-import `.docx` files, including folders and subfolders.
- Convert legacy `.doc` files to temporary `.docx` files with the locally installed Microsoft Word. Word must be installed and must not be running during conversion.
- Detect structure from:
  - Word `Title`, `Heading 1-4`, and `Caption` styles
  - outline levels
  - manual numbering patterns
  - figure/table captions
  - font-size and bold cues
  - standalone short heading lines
- Add a document title automatically when the document has none.
- Generate `1 / 1.1 / 1.1.1 / 1.1.1.1` numbering and remove the original manual numbering to avoid results such as `1 一、`.
- Apply real Word `Title` and `Heading 1-4` styles when enabled, so the Navigation pane and automatic table of contents work.
- Create, delete, import, export, and save style schemes. Double-click a table cell to edit font, size, bold, line spacing, first-line indent, or paragraph spacing.
- Output modes: create a new file next to the source, overwrite the source after creating a `.bak.docx` backup, or write to a chosen folder.
- Optional page numbers, removal of the title border, underline removal, original color preservation, and duplicate-number cleanup.

## Quick Start

Requirements: Windows and Python 3.10 or newer.

```powershell
cd "this-folder"
python -m pip install -r requirements.txt
python word_layout_assistant.py
```

You can also double-click `启动排版助手.bat`. The launcher checks for `python-docx` and installs it when needed. If you run the `.py` file directly, install `requirements.txt` first.

The optional `vendor/tkinterdnd2` package enables drag and drop for files and folders. The app still runs without `vendor/`; drag and drop is disabled, but the **添加文件** (Add Files) and **添加文件夹** (Add Folder) buttons continue to work.

`tkinterdnd2` is a third-party MIT component: <https://github.com/Eliav2/tkinterdnd2>. Its license is included at `vendor/tkinterdnd2-0.7.0.dist-info/licenses/LICENSE`.

## Usage

1. **Add files**: click **添加文件** (Add Files) to choose `.docx/.doc` files, click **添加文件夹** (Add Folder), or drag files/folders into the window.
2. **Choose a scheme**: select `毕业规格 / 公文标准 / 工作报告 / 论文通用` from the preset list.
3. **Fine-tune formatting**: double-click any cell in the scheme table to edit font, size, bold, line spacing, first-line indent, or before/after spacing.
4. **Preview detection**: click **预览识别** (Preview Detection). The log shows counts for titles, level-1/2/3/4 headings, body paragraphs, captions, and tables, plus the first 80 paragraphs. This does not modify files.
5. **Format documents**: choose an output mode and click **开始排版** (Start Formatting). Each file's detection counts and output path are written to the log.

**识别文档样式** (Detect Document Style) recommends a scheme based on the body font size, body font family, and heading levels. You can switch to the recommendation directly.

## Detection Rules

Priority, highest first:

1. Word `Title`, `Heading 1-4`, and `Caption` styles, plus outline levels.
2. Manual numbering:
   - `第一章`, `一、`, `1、`, `1. 标题` → Heading 1
   - `（一）`, `第一节`, `1.1 标题` → Heading 2
   - `（1）`, `1.1.1 标题` → Heading 3
   - `①`, `1.1.1.1 标题` → Heading 4
3. Figure and table captions such as `图 1`, `表 2-1`, and `注：`.
4. Font-size and bold cues: short paragraphs clearly larger than the body text, or fully bold short paragraphs.
5. Completely plain text: a conservative short-line rule only treats independent lines with no terminal punctuation and a longer following paragraph as headings.
6. Everything else is body text.

Title detection: use the `Title` style first; otherwise use the first short paragraph that is centered, larger than the body text, or bold. If none is found, add a title automatically.

> Automatic numbering is written into the heading text (`1 项目背景`, `1.1 现状问题`), not as a Word multi-level list field.
> This is the most compatible approach across Word, WPS, and PDF. Re-running the tool regenerates the numbers.
> If you need native Word numbering that updates when headings are moved, bind the heading styles to a multi-level list in Word.

## Output and Layout Options

| Option | Default | Description |
|---|---|---|
| 源文件旁生成新文件 (new file next to source) | On | Writes `原名_排版.docx` without changing the source |
| 覆盖原文件 (overwrite source, back up first) | Off | Copies `原名.bak.docx`, then overwrites the source |
| 输出到指定文件夹 (write to a folder) | Off | Can preserve the source folder structure |
| 文件名后缀 (filename suffix) | `_排版` | Used only by "next to source"; cannot be empty |
| 页脚加页码 (footer page numbers) | Off | Writes `第 X 页 / 共 Y 页`; skips a footer that already has a `PAGE` field |
| 去掉标题装饰线 (remove title border) | Off | Removes the bottom border that comes with the Word `Title` style |
| 保留原文字颜色 (preserve text color) | Off | When off, text is normalized to black |
| 含子文件夹 (include subfolders) | Off | Applies when adding folders and preserving output folders |
| 清除文字下划线 (clear underline) | On | Removes underlines from body text and headings |
| 标题改为自动编号 (automatic heading numbering) | On | Generates `1 / 1.1 / 1.1.1` and removes manual numbers |
| 标题套用 Word 样式 (apply Word heading styles) | On | Enables the Navigation pane and automatic TOC |

Two defaults do not have a checkbox in the UI:

- **Add a document title when missing**: on by default; disable it with `--no-title`.
- **Skip already formatted files**: off by default to avoid skipping valid files; enable it with `--skip-processed`.

## Scheme Files

Schemes are saved to `user_schemes.json` next to the script. **导出方案** (Export Scheme) produces JSON similar to:

```json
{
  "version": 1,
  "scheme": {
    "name": "毕业规格",
    "description": "黑体标题 + 宋体正文，20pt 固定行距",
    "roles": [
      {
        "key": "body",
        "label": "正文",
        "font_cn": "宋体",
        "font_latin": "Times New Roman",
        "size": 10.5,
        "bold": "不加粗",
        "line_mode": "exact",
        "line_value": 20,
        "indent": 2,
        "before": 0,
        "after": 0,
        "pattern": ""
      }
    ]
  }
}
```

`line_mode` values: `single`, `multiple` (for example `1.5`), and `exact` (a fixed point value such as `20`).
`bold` values: `加粗`, `不加粗`, and `保持原样`.
Custom roles may include a `pattern` regular expression, for example `^摘\\s*要`, to detect special paragraphs such as an abstract.

## Command Line

The GUI is designed for daily use; the CLI is useful for batch jobs:

```powershell
# One file, explicit output path
python word_layout_assistant.py "source.docx" --output "formatted.docx" --scheme 毕业规格

# A whole folder, recursive, output to "out"
python word_layout_assistant.py "documents" --outdir "out" --recursive --page-numbers

# Overwrite the source after creating a .bak.docx backup
python word_layout_assistant.py "source.docx" --overwrite

# Disable automatic numbering, automatic titles, and Word styles
python word_layout_assistant.py "source.docx" --no-number --no-title --no-styles

# Remove the title border and add footer page numbers
python word_layout_assistant.py "source.docx" --remove-border --page-numbers
```

Other options: `--preserve-color`, `--skip-processed`, and `--suffix "_已排版"`.

## Example

The repository does not commit generated `.docx` or `.pdf` samples, to keep binary documents and document metadata out of version control.

Generate a demo source document locally:

```powershell
python make_demo_docx.py
```

This creates `示例_未排版.docx`. Follow the steps above to format it. `docs/排版效果.png` shows page 1 of the formatted result.

![Formatted example](docs/排版效果.png)

## FAQ

**Why does `.doc` conversion fail?**
Microsoft Word must be installed locally, and Word must not be running when the tool starts. Alternatively, save the file as `.docx` in Word and import that.

**Why is there a line under the title?**
The built-in Word `Title` style includes a decorative bottom border. Enable **去掉标题装饰线** (Remove title border), or keep the border if you prefer it.

**Why is a heading at the wrong level?**
Use **预览识别** (Preview Detection) to see how each paragraph was classified. Common causes are manual numbering formats that are not covered by the rules, or a heading that is not on its own line. You can edit the source, adjust the level's formatting in the scheme table, or add a custom role with a regex pattern.

**Will the source file be modified?**
Not by default. Only **覆盖原文件** (Overwrite the source) modifies it, and the tool writes `原名.bak.docx` first.

**What if the footer already has content?**
Existing footer content is preserved and a new paragraph is appended for page numbers. If a `PAGE` field already exists, page numbers are not added again.

## License

This project is released under the [MIT License](LICENSE).

The bundled `tkinterdnd2` component is also MIT licensed; its full license is at
`vendor/tkinterdnd2-0.7.0.dist-info/licenses/LICENSE`.

## Project Layout

```text
word_layout_assistant.py   Main application (GUI, CLI, and layout engine)
make_demo_docx.py          Generate a demo source document
requirements.txt           python-docx
启动排版助手.bat            Double-click launcher
安装依赖.bat                Install python-docx
LICENSE                    MIT license
README.md                  Chinese README
README.en.md               English README
.gitignore                 Ignore caches, schemes, backups, and temporary files
.gitattributes             Keep .bat files CRLF; treat binaries as binary
vendor/                    Optional tkinterdnd2 drag-and-drop support (MIT)
docs/                      UI and result screenshots
user_schemes.json          Saved custom schemes (created at runtime; ignored)
```
