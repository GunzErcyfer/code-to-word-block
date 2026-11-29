# 代码转 Word 代码块

把源码文件或一段代码文本排成 Word 附录中的代码块。输出带细边框、框外行号和语法着色，可以新建 `.docx`，也可以追加到已有文档。

## 支持的语言和文件

| 语言 | 自动识别的文件后缀 | `--lang` |
|---|---|---|
| Python / MATLAB | `.py`、`.pyw` / `.m` | `python` / `matlab` |
| C | `.c`、`.h` | `c` |
| C++ | `.cpp`、`.cc`、`.cxx`、`.hpp`、`.hh`、`.hxx` | `cpp` |
| JavaScript / TypeScript | `.js`、`.mjs`、`.cjs` / `.ts`、`.mts`、`.cts` | `javascript` / `typescript` |
| JSX / TSX | `.jsx` / `.tsx` | `jsx` / `tsx` |
| Bash | `.sh`、`.bash` | `bash` |
| PowerShell | `.ps1`、`.psm1`、`.psd1` | `powershell` |
| Windows 批处理 | `.bat`、`.cmd` | `batch` |
| JSON / YAML / TOML | `.json` / `.yaml`、`.yml` / `.toml` | `json` / `yaml` / `toml` |
| HTML / CSS / XML | `.html`、`.htm` / `.css` / `.xml` | `html` / `css` / `xml` |
| 纯文本 | `.txt` | `text` |

`.h` 默认按 C 处理。C++ 头文件可用 `--lang cpp` 覆盖。直接传入代码文本时可用 `--lang` 指定语言，省略时按 Python 处理。

## 在对话中选择配色

启用技能后，可以直接说「用 VS Code 深色把这个 C 文件排成 Word 附录」或「这个 `.h` 是 C++ 头文件，用暖纸色追加到报告末尾」。省略配色时使用原样式 `default`。

## Word 效果预览

四套使用相同的 Python 和 MATLAB 示例，由 Microsoft Word 渲染。图中包含多行注释、文档字符串、关键字、内置函数、数字、运算符和两位数行号。

### 现有默认 `default`

白底黑框，蓝色关键字、绿色注释、品红字符串。

![现有默认配色的 Python 和 MATLAB 代码块](assets/preview.png)

### VS Code 深色 `vscode-dark`

炭黑底、浅灰正文、蓝色关键字、绿色注释、橙色字符串。参考 [VS Code Dark+](https://github.com/microsoft/vscode/blob/main/extensions/theme-defaults/themes/dark_plus.json)。

![VS Code 深色配色的 Python 和 MATLAB 代码块](assets/preview-vscode-dark.png)

### PyCharm 浅色 `pycharm-light`

浅蓝灰底、深蓝关键字、灰色注释、深绿字符串。参考 [PyCharm Classic Light](https://www.jetbrains.com/help/pycharm/configuring-colors-and-fonts.html)。

![PyCharm 浅色配色的 Python 和 MATLAB 代码块](assets/preview-pycharm-light.png)

### 暖纸色 `warm-paper`

米白底、砖红关键字、棕灰注释、深青字符串。

![暖纸色配色的 Python 和 MATLAB 代码块](assets/preview-warm-paper.png)

## 在 Windows 上运行

在仓库目录打开 PowerShell。安装 Python 3.9 或更新版本后，运行：

```powershell
py -m pip install -r requirements.txt
py scripts/code2docx.py --text "for value in range(3): print(value)" "Python 示例" --out "代码示例.docx"
```

也可以传入 UTF-8 编码的源码文件，或把代码块追加到已有文档并另存：

```powershell
py scripts/code2docx.py "main.c" "main.c：舵机控制" --theme vscode-dark --out "代码附录.docx"
py scripts/code2docx.py "driver.h" "driver.h：C++ 接口" --lang cpp --out "接口附录.docx"
py scripts/code2docx.py "demo.m" "demo.m：MATLAB 示例" --theme warm-paper --append "报告.docx" --out "报告_含代码.docx"
```

用 `py scripts/code2docx.py --help` 查看参数。macOS 和 Linux 可将上述命令中的 `py` 换成 `python3`。

## 在支持 Agent Skills 的客户端使用

1. 下载或克隆本仓库，将目录命名为 `code-to-word-block`。保留根目录的 `SKILL.md`、`scripts/` 和 `requirements.txt`。
2. 按客户端支持的方式导入整个目录。支持项目级 `.agents/skills/` 的客户端，可将目录放在 `.agents/skills/code-to-word-block/`。如果客户端要求 ZIP，请压缩整个 `code-to-word-block` 目录后再导入。
3. 确认 Agent 可以执行 Python 3.9 或更新版本，并且运行环境已安装 [requirements.txt](requirements.txt) 中的依赖。启用后，按[对话示例](#在对话中选择配色)直接描述任务，或在客户端的技能列表中选择 `code-to-word-block`。

技能目录格式见 [Agent Skills 规范](https://agentskills.io/specification)。触发条件、排版参数和验收步骤见 [SKILL.md](SKILL.md)。
