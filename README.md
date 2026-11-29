# 代码转 Word 代码块

把 Python、MATLAB 源文件或一段代码文本排成 Word 附录中的代码块。输出带细边框、框外行号和语法着色，可以新建 `.docx`，也可以追加到已有文档。

## Word 效果预览

![Microsoft Word 中的示例代码块，展示框外行号、细边框及 Python 和 MATLAB 语法着色](assets/preview.png)

预览来自脚本生成的示例文档，由 Microsoft Word 渲染。

## 在 Windows 上运行

在仓库目录打开 PowerShell。安装 Python 3 后，运行：

```powershell
py -m pip install -r requirements.txt
py scripts/code2docx.py --text "print('Hello, Word!')" "Python 示例" --out "代码示例.docx"
```

也可以传入 UTF-8 编码的源码文件，或把代码块追加到已有文档并另存：

```powershell
py scripts/code2docx.py "example.py" "example.py：示例代码" --out "代码附录.docx"
py scripts/code2docx.py "demo.m" "demo.m：MATLAB 示例" --append "报告.docx" --out "报告_含代码.docx"
```

用 `py scripts/code2docx.py --help` 查看参数。macOS 和 Linux 可将上述命令中的 `py` 换成 `python3`。

## 在 Claude 中使用

将 `code-to-word-block` 文件夹压缩为 ZIP。若用 GitHub 的 **Download ZIP** 下载，先解压并把目录名改为 `code-to-word-block`，再打包。保留其中的 `SKILL.md`、`scripts/` 和 `requirements.txt`，然后在 Claude 的 **Customize → Skills** 上传。启用后可以调用 `/code-to-word-block`，或直接请 Claude 把源码排成 Word 代码附录。

触发条件、排版参数和验收步骤见 [SKILL.md](SKILL.md)。
