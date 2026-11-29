# 代码转 Word 代码块

把 Python、MATLAB 源文件或一段代码文本排成 Word 附录中的代码块。输出带细边框、框外行号和语法着色，可以新建 `.docx`，也可以追加到已有文档。

## 在对话中选择配色

启用技能后，可以直接说「用 VS Code 深色把这个 Python 文件排成 Word 附录」或「配色用 `warm-paper`，把这段 MATLAB 代码追加到报告末尾」。省略配色时使用原样式 `default`。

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

在仓库目录打开 PowerShell。安装 Python 3 后，运行：

```powershell
py -m pip install -r requirements.txt
py scripts/code2docx.py --text "for value in range(3): print(value)" "Python 示例" --out "代码示例.docx"
```

也可以传入 UTF-8 编码的源码文件，或把代码块追加到已有文档并另存：

```powershell
py scripts/code2docx.py "example.py" "example.py：示例代码" --theme vscode-dark --out "代码附录.docx"
py scripts/code2docx.py "demo.m" "demo.m：MATLAB 示例" --theme warm-paper --append "报告.docx" --out "报告_含代码.docx"
```

用 `py scripts/code2docx.py --help` 查看参数。macOS 和 Linux 可将上述命令中的 `py` 换成 `python3`。

## 在 Claude 中使用

将 `code-to-word-block` 文件夹压缩为 ZIP。若用 GitHub 的 **Download ZIP** 下载，先解压并把目录名改为 `code-to-word-block`，再打包。保留其中的 `SKILL.md`、`scripts/` 和 `requirements.txt`，然后在 Claude 的 **Customize → Skills** 上传。启用后可以调用 `/code-to-word-block`，或直接请 Claude 把源码排成 Word 代码附录。

触发条件、排版参数和验收步骤见 [SKILL.md](SKILL.md)。
