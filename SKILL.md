---
name: "code-to-word-block"
description: "把 Python、MATLAB、C/C++、前端、Shell 或配置代码排成有框外行号和语法着色的 Word 代码块，可选配色并追加到已有 docx。用户要求排版代码附录、转换源码或指定语言和配色时使用。"
---

# 代码转 Word 代码块（LaTeX listings 风格）

把代码文本或源码文件排成 Word 里的代码块，行号在细边框外右侧对齐，中文宋体，西文等宽。可新建文档，也可直接追加到已有 `.docx` 末尾。

## 什么时候用

- 用户要把代码放进 Word 论文/报告的附录，要求"像论文里那样"的代码块
- 用户给了源码、脚本或配置文件，让你"排成代码块""做成附录"
- 用户要把多段代码接在同一个 Word 文档里，每段带小标题

## 环境

使用 Python 3.9 或更新版本。当前环境缺少依赖时，在技能目录安装 [requirements.txt](requirements.txt) 中的版本：

```bash
python -m pip install -r requirements.txt
```

## 在对话中指定语言

明确指定时传入 `--lang <语言>`。例如「把这个 .h 按 C++ 排版」用 `--lang cpp`，「用暖纸色排版这段 PowerShell」用 `--lang powershell --theme warm-paper`。

- Python `python`，MATLAB / Octave `matlab`
- C `c`，C++ `cpp`
- JavaScript `javascript`，TypeScript `typescript`，JSX `jsx`，TSX `tsx`
- Bash `bash`，PowerShell `powershell`，Windows 批处理 `batch`
- JSON `json`，YAML `yaml`，TOML `toml`
- HTML `html`，CSS `css`，XML `xml`，纯文本 `text`

文件输入默认按[后缀表](README.md#支持的语言和文件)识别，`.h` 默认按 C。对话给了代码文本并说出语言时，传入对应的 `--lang`。如果希望原样排版，可以传入 `--lang text`。源码文件使用 UTF-8。

## 在对话中选择配色

根据用户在当前任务里说的配色名称或编号，给脚本传入 `--theme <编号>`。

| 用户说的配色 | 脚本编号 |
|---|---|
| 默认、原配色 | `default` |
| VS Code 深色、VS Code Dark+ | `vscode-dark` |
| PyCharm 浅色、PyCharm Classic Light | `pycharm-light` |
| 暖纸色、米白底 | `warm-paper` |

例如，用户说「用暖纸色把这个 .m 文件追加到 Word 附录」，就传入 `--theme warm-paper` 和 `--append`。用户直接给出编号时按编号执行，省略配色时使用 `default`。如果名称无法对应上表，列出四套配色请用户选择。追加时只给新增的代码块应用本次配色。

详见 [Word 效果预览](README.md#word-效果预览)。

## 用法

在技能目录运行以下命令。Windows 也可以使用 `py` 启动 Python：

```bash
# 从文件后缀识别语言
python scripts/code2docx.py main.c "main.c：舵机控制"

# 手动指定语言，覆盖 .h 的 C 默认值
python scripts/code2docx.py driver.h "driver.h：C++ 接口" --lang cpp --theme vscode-dark

# 直接给代码文本
python scripts/code2docx.py --text "clear;clc;
t=-20:0.01:20;
plot(t,sin(t));" "sinc_plot.m：绘制正弦" matlab

# 指定输出 / 改一级标题
python scripts/code2docx.py 代码.py "config.py：常量定义" --out 结果.docx --title "附录 2：核心代码"

# 追加到已有文档末尾
python scripts/code2docx.py 代码.m "step.m：阶跃响应" --append 已有.docx --out 新文档.docx --theme warm-paper
```

## 版式规格

| 项目 | 值 |
|---|---|
| 页面 | A4，左右边距 75.6pt，上下 72pt |
| 代码 | 等宽 9pt（中文宋体），单倍行距（可切 exact 10.5pt） |
| 行号 | Times New Roman 8pt，默认灰色 #808080，右对齐，排在边框外 |
| 边框 | 0.375pt 细线，默认黑色，代码区左右 87.5–515.3pt |
| 代码列 | 行号列 16pt + 代码列 427.8pt，表格左缩进 −4.1pt |
| 框内留白 | 上 1.95 / 下 0.9 / 左 3.1 / 右 3.4pt（行号列右侧 6.8pt） |
| 小标题 | 文件名等宽粗体 12pt + 中文黑体 12pt，与代码框同页 |
| 页脚 | 居中页码，Times New Roman 12pt |

默认配色使用白底，注释 `#008000`，字符串和文档字符串 `#BF00BF`，关键字与内置函数 `#0000FF`，其余代码用黑色。其他配色沿用相同的语法分类。

## 关键实现要点（踩过的坑）

1. **一行一个表格行**。行号列和代码列如果各放一整段，8pt 行号和 9pt 代码的行高不同，行号会逐行漂移；单倍行距下含中文的行被宋体撑高后更明显。改成"每行代码占一个表格行"，行号自然贴住自己那行，任何行高都不错位。
2. **OOXML 子元素有顺序**。`rPr` / `pPr` / `tblPr` / `tcPr` 里节点顺序错了 Word 会静默忽略属性，必须按 schema 顺序重排（脚本里 `reorder()`）。
3. **`tblPr` 不能有重复节点**。重复的 `w:jc` / `w:tblW` 会让 Word 报"内容有问题"，写入前先删旧的。
4. **`w:tblGrid` 必须手写**。只给 `tblW` 不给 `gridCol` 时 LibreOffice/Word 会平均分配列宽。
5. **关掉中西文自动间距和 kerning**。`autoSpaceDE/autoSpaceDN=0`、`kern=0`，否则中文与英文/数字之间会多出 1.5pt 空隙。
6. **`cantSplit` + `keep_with_next`**：表格行不跨页、标题跟代码框同页。
7. **Word 占用文件时保存会 Permission denied**：如果目标 docx 正在 Word 里打开，写到新文件名再交付。
8. 代码里的 Tab 会替换成 4 个空格（MATLAB 编辑器默认）。

## 验收

```bash
soffice --headless --convert-to pdf --outdir /tmp/out 结果.docx
pdftoppm -r 140 -png /tmp/out/结果.pdf /tmp/out/p
```

或直接数一遍：代码 9pt、行号 8pt、行号右缘 80.8pt、边框左右 87.5/515.3pt、行距（exact 模式）10.5pt。中文行在单倍行距下会略高于纯英文行，属正常现象；要严格等距就把 `LINE_MODE` 改成 `'exact'`。

## 转换脚本

直接运行 [scripts/code2docx.py](scripts/code2docx.py)。脚本和文档路径均以当前命令所在目录为基准。

## 自定义

- 换字体：改 `CODE_FONT`（原稿是 DejaVu Sans Mono，Windows 一般没有，用 Consolas）
- 换字号：改 `CODE_SIZE` / `NUM_SIZE`；行号列宽 `NUM_COL_PT` 至少留到"字号 × 2 × 0.6"才能容纳两位数
- 修改边框落点：`TBL_IND_PT = 75.6 − (NUM_COL_PT 与边距之差)`，当前值让左边框落在 87.5pt
