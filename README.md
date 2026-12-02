# Word 排版助手

[简体中文](README.md) | [English](README.en.md)

批量识别 Word 文档结构、统一字体字号、自动补标题、自动生成多级编号的小工具。
界面采用左侧文件列表、右侧字号方案表、底部预览 / 批量排版的布局。

![界面预览](docs/界面预览.png)

## 功能一览

- 批量导入 `.docx`，支持文件夹与子文件夹；
- `.doc` 自动调用本机 Word 转成临时 `.docx`（需要安装 Word，且处理期间不要开着 Word）；
- 自动识别：Word 标题样式 / 大纲级别 / 手工编号 / 图表题注 / 字号加粗线索 / 短标题行；
- 没有标题时，自动用文档属性或文件名补一个标题；
- 自动生成 `1 / 1.1 / 1.1.1 / 1.1.1.1` 多级编号，并清除原来的手工编号，避免“1 一、”这种叠加；
- 勾选“标题套用 Word 样式”后写入真正的 `Title`、`Heading 1~4` 样式，Word 导航窗格、自动目录都可以直接用；
- 字号方案可新建、删除、导入、导出、保存，表格里双击即可改字号、字体、行距、缩进、段距；
- 输出支持：源文件旁生成、覆盖原文件并备份 `.bak.docx`、输出到指定文件夹；
- 可选：页脚页码、去掉标题装饰线、清除下划线、保留原文字颜色、清除编号重复。

## 快速启动

要求：Windows + Python 3.10 及以上。

```powershell
cd "本文件夹"
python -m pip install -r requirements.txt
python word_layout_assistant.py
```

也可以直接双击 `启动排版助手.bat`，启动器会检测并安装缺失的 `python-docx`。直接运行 `.py` 时，请先安装 `requirements.txt`。

`vendor/` 里附带了可选的 `tkinterdnd2`，用于把文件/文件夹直接拖进窗口。删掉 `vendor/` 也能运行，只是不能拖拽，改用“添加文件/添加文件夹”即可。

`tkinterdnd2` 是第三方 MIT 组件（<https://github.com/Eliav2/tkinterdnd2>），其许可证随包放在 `vendor/tkinterdnd2-0.7.0.dist-info/licenses/LICENSE`。

## 使用步骤

1. **添加文件**：点“添加文件”选 `.docx/.doc`，或“添加文件夹”；也可以直接把文件/文件夹拖进窗口。
2. **选方案**：在“预设方案”里选 `毕业规格 / 公文标准 / 工作报告 / 论文通用`。
3. **微调格式**：双击表格里的任意单元格可以改字体、字号、加粗、行距、首行缩进、段前段后。
4. **预览识别**：点“预览识别”，日志里会列出标题、一级、二级、正文、图注、表格的数量和前 80 个段落，先确认识别对不对，不会改文件。
5. **开始排版**：设置输出方式，点“开始排版”。每个文件的识别数量、输出路径都会写进运行日志。

“识别文档样式”会根据正文基准字号、正文字体和标题层级给出方案建议，可以直接切换。

## 自动识别规则

优先级从高到低：

1. Word 自带的 `Title`、`Heading 1~4`、`Caption` 样式和大纲级别；
2. 手工编号：
   - `第一章`、`一、`、`1、`、`1. 标题` → 一级标题；
   - `（一）`、`第一节`、`1.1 标题` → 二级标题；
   - `（1）`、`1.1.1 标题` → 三级标题；
   - `①`、`1.1.1.1 标题` → 四级标题；
3. 图表题注：`图 1`、`表 2-1`、`注：` 等；
4. 字号 / 加粗线索：明显大于正文的短段、全加粗短段；
5. 没有编号也没有样式的纯文本：只对“独立成行、后面接长段、无句末标点”的短行做保守识别；
6. 其余按正文处理。

标题识别：优先 `Title` 样式；否则取第一段“居中 / 大字号 / 加粗”的短段；都没有时自动补标题。

> 自动编号是写进标题文本的（`1 项目背景`、`1.1 现状问题`），并不是 Word 的多级列表域。
> 这样做兼容性最好，WPS / Word / PDF 都不会跑版；重新运行脚本会重新编号。
> 如果你需要 Word 里“拖动标题后编号自动更新”的原生多级列表，可以在 Word 中把标题样式绑定到多级列表。

## 输出与版式选项

| 选项 | 默认 | 说明 |
|---|---|---|
| 源文件旁生成新文件 | 选中 | 输出 `原名_排版.docx`，不改原文件 |
| 覆盖原文件（先备份 .bak.docx） |  | 先复制 `原名.bak.docx`，再覆盖 |
| 输出到指定文件夹 |  | 可保留文件夹相对结构 |
| 文件名后缀 | `_排版` | 仅“源文件旁”模式使用，不能为空 |
| 页脚加页码 |  | 写入 `第 X 页 / 共 Y 页`，已有页码则不重复加 |
| 去掉标题装饰线 |  | 去掉 Word `Title` 样式自带的底部横线 |
| 保留原文字颜色 |  | 不勾选时统一为黑色 |
| 含子文件夹 |  | 添加文件夹、输出相对目录时生效 |
| 清除文字下划线 | 勾选 | 去掉正文/标题的下划线 |
| 标题改为自动编号 | 勾选 | 生成 1 / 1.1 / 1.1.1 并清除原编号 |
| 标题套用 Word 样式 | 勾选 | 让导航窗格和自动目录可用 |

还有两个默认项没有占用界面位置：

- **无标题时补文档标题**：默认开启；命令行用 `--no-title` 关闭；
- **跳过已排版文件**：默认关闭（避免误跳过正常文件）；命令行用 `--skip-processed` 开启。

## 方案文件

方案保存在脚本同目录的 `user_schemes.json`。点“导出方案”会得到类似：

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

`line_mode` 取值：`single`（单倍）、`multiple`（倍数，如 1.5）、`exact`（固定磅值，如 20pt）。
`bold` 取值：`加粗`、`不加粗`、`保持原样`。
自定义角色可以带 `pattern` 正则，例如 `^摘\\s*要`，用于识别“摘要”等特殊段落。

## 命令行

图形界面适合日常使用，命令行适合批处理：

```powershell
# 单文件，输出到指定文件
python word_layout_assistant.py "原稿.docx" --output "排版稿.docx" --scheme 毕业规格

# 整个文件夹，递归处理，输出到 out 文件夹
python word_layout_assistant.py "稿件" --outdir "out" --recursive --page-numbers

# 覆盖原文件，先备份 .bak.docx
python word_layout_assistant.py "原稿.docx" --overwrite

# 不自动编号、不补标题、不套 Word 样式
python word_layout_assistant.py "原稿.docx" --no-number --no-title --no-styles

# 去掉标题装饰线 + 页脚页码
python word_layout_assistant.py "原稿.docx" --remove-border --page-numbers
```

其他参数：`--preserve-color`、`--skip-processed`、`--suffix "_已排版"`。

## 示例

仓库不提交生成的 `.docx/.pdf` 样例，避免二进制文档和文档元数据进入版本库。

想自己生成一份演示原稿：

```powershell
python make_demo_docx.py
```

会得到 `示例_未排版.docx`，再按上面的步骤排版即可。`docs/排版效果.png` 是排版后的第 1 页截图。

![排版效果](docs/排版效果.png)

## 常见问题

**Q：为什么 `.doc` 转换失败？**
需要本机安装 Microsoft Word，并且运行脚本时 Word 不能正在运行。也可以先在 Word 里“另存为 .docx”再导入。

**Q：为什么标题下面有一条横线？**
Word 内置 `Title` 样式自带装饰线。勾选“去掉标题装饰线”，或者只勾选“标题套用 Word 样式”但保留线也可以。

**Q：编号没有按我想要的层级？**
先点“预览识别”看段落被识别成了哪一级。常见原因是手工编号规则不在这套规则里，或者标题没有独立成行。可以改原文，或在方案表里调整各级格式；自定义角色也支持用正则补充识别。

**Q：原文件会被改吗？**
默认不会。只有选择“覆盖原文件”时才会改，而且会先写 `原名.bak.docx`。

**Q：页脚已经有内容怎么办？**
脚本会保留原有页脚内容，另起一段加页码；如果检测到已经有 `PAGE` 域，不会重复添加。

## 许可证

本项目使用 [MIT License](LICENSE)。

第三方组件 `tkinterdnd2` 同样使用 MIT License，其许可证全文位于
`vendor/tkinterdnd2-0.7.0.dist-info/licenses/LICENSE`。

## 文件说明

```text
word_layout_assistant.py   主程序（图形界面 + 命令行 + 排版引擎）
make_demo_docx.py          生成未排版示例
requirements.txt           python-docx
启动排版助手.bat            双击启动
安装依赖.bat                安装 python-docx
LICENSE                    MIT 许可证
README.md                  中文说明
README.en.md               英文说明
.gitignore                 排除缓存、方案、备份和临时文件
.gitattributes             .bat 保持 CRLF，二进制文件按 binary 处理
vendor/                    可选拖拽支持 tkinterdnd2（MIT）
docs/                      界面与效果截图
user_schemes.json          运行后保存的自定义方案（初始不存在，已忽略）
```
