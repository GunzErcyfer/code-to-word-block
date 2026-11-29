---
name: "code-to-word-block"
description: "把代码文本或 .py/.m 等源码文件转换成 Word 里的 LaTeX listings 风格代码块（行号在细边框外、语法着色），或追加到已有 docx。当用户要求\"把代码排成 word 代码块/附录代码\"、给出源码文件要排版、或要复刻论文里的代码块样式时使用。"
---

# 代码转 Word 代码块（LaTeX listings 风格）

把一段代码文本或 `.py` / `.m` 源文件排成 Word 里的代码块：行号在细边框外右侧对齐、注释绿、字符串品红、关键字蓝，中文宋体、西文等宽。可新建文档，也可直接追加到已有 `.docx` 末尾。

## 什么时候用

- 用户要把代码放进 Word 论文/报告的附录，要求"像论文里那样"的代码块
- 用户给了 `.py` / `.m` / 其他源码文件，让你"排成代码块""做成附录"
- 用户要把多段代码接在同一个 Word 文档里，每段带小标题

## 环境

依赖 `python-docx`（多数环境已装）：

```bash
python3 -c "import docx" || pip install python-docx --break-system-packages
```

## 用法

先把下面的脚本完整写入工作目录的 `code2docx.py`，然后：

```bash
# 源码文件（.m 自动按 MATLAB 着色，.py 按 Python）
python3 code2docx.py 代码.m "文件名：中文说明"

# 直接给代码文本
python3 code2docx.py --text "clear;clc;
t=-20:0.01:20;
plot(t,sin(t));" "sinc_plot.m：绘制正弦" matlab

# 指定输出 / 改一级标题
python3 code2docx.py 代码.py "config.py：常量定义" --out 结果.docx --title "附录 2：核心代码"

# 追加到已有文档末尾
python3 code2docx.py 代码.m "step.m：阶跃响应" --append 已有.docx --out 新文档.docx
```

## 版式规格

| 项目 | 值 |
|---|---|
| 页面 | A4，左右边距 75.6pt，上下 72pt |
| 代码 | 等宽 9pt（中文宋体），单倍行距（可切 exact 10.5pt） |
| 行号 | Times New Roman 8pt，灰色 #808080，右对齐，排在边框外 |
| 边框 | 0.375pt 黑色细线，代码区左右 87.5–515.3pt |
| 代码列 | 行号列 16pt + 代码列 427.8pt，表格左缩进 −4.1pt |
| 框内留白 | 上 1.95 / 下 0.9 / 左 3.1 / 右 3.4pt（行号列右侧 6.8pt） |
| 小标题 | 文件名等宽粗体 12pt + 中文黑体 12pt，与代码框同页 |
| 页脚 | 居中页码，Times New Roman 12pt |

配色：注释 `#008000`，字符串/文档字符串 `#BF00BF`，关键字与内置函数 `#0000FF`，其余黑色。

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

## 脚本全文

```python
# -*- coding: utf-8 -*-
"""
把代码文件（.py/.m/任意文本）排成 LaTeX listings 风格的 Word 代码块：
行号在细边框外右侧对齐，注释绿 / 字符串品红 / 关键字蓝，中文宋体、西文等宽。

用法：
    python code2docx.py 代码.py "文件名：说明"            # 新建，自动判断 .py/.m
    python code2docx.py 代码.m "文件名：说明" --out 结果.docx
    python code2docx.py 代码.m "文件名：说明" --append 已有.docx   # 接在文档末尾
语言可显式指定：python / matlab
"""
import os
import re
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---------------------------------------------------------------- 版式常量
CODE_FONT = 'Consolas'   # 原稿是 DejaVu Sans Mono；Consolas 是 Office 自带等宽字体
CJK_FONT = '宋体'                  # 代码里的中文
HEAD_FONT = '黑体'                 # 标题
CODE_SIZE = 9.0                    # 代码字号 pt
NUM_SIZE = 8.0                     # 行号字号 pt
LINE_MODE = 'single'               # 'single' 真单倍行距；'exact' 固定 10.5pt（中文行不会被撑高）
LINE_PT = 10.5                     # exact 模式的行距
NUM_COLOR = RGBColor(0x80, 0x80, 0x80)
COLOR_BLACK = RGBColor(0x00, 0x00, 0x00)
COLOR_COMMENT = RGBColor(0x00, 0x80, 0x00)
COLOR_STRING = RGBColor(0xBF, 0x00, 0xBF)
COLOR_KEYWORD = RGBColor(0x00, 0x00, 0xFF)

NUM_COL_PT = 16.0                  # 行号列宽（8pt 的两位数不换行）
CODE_COL_PT = 427.8                # 代码列宽（含左右边框）
TBL_IND_PT = -4.1                  # 表格左缩进，使边框左缘落在 87.5pt
PAD_TOP, PAD_BOTTOM = 1.95, 0.9    # 框内上下留白
PAD_LEFT, PAD_RIGHT = 3.1, 3.4
NUM_PAD_RIGHT = 6.8
BORDER_SZ = 3                      # 边框 1/8 pt → 0.375pt ≈ 原稿 0.4pt

PY_KEYWORDS = {
    'def', 'class', 'from', 'import', 'return', 'if', 'elif', 'else', 'for',
    'while', 'in', 'not', 'and', 'or', 'is', 'as', 'with', 'try', 'except',
    'finally', 'raise', 'pass', 'break', 'continue', 'lambda', 'None', 'True',
    'False', 'global', 'nonlocal', 'assert', 'yield', 'del',
}
PY_BUILTINS = {
    'float', 'int', 'str', 'bool', 'len', 'round', 'range', 'max', 'min', 'abs',
    'dict', 'tuple', 'list', 'sorted', 'sum', 'any', 'all', 'set', 'enumerate',
    'isinstance', 'map', 'print', 'open', 'zip', 'super', 'type',
}
M_KEYWORDS = {
    'if', 'elseif', 'else', 'end', 'for', 'while', 'switch', 'case',
    'otherwise', 'function', 'return', 'break', 'continue', 'try', 'catch',
    'global', 'persistent', 'classdef', 'properties', 'methods', 'events',
    'parfor', 'spmd', 'true', 'false',
}
M_BUILTINS = {
    'clear', 'clc', 'close', 'clf', 'figure', 'plot', 'plot3', 'hold', 'grid',
    'xlabel', 'ylabel', 'zlabel', 'title', 'legend', 'axis', 'xlim', 'ylim',
    'subplot', 'linspace', 'zeros', 'ones', 'eye', 'rand', 'randn', 'size',
    'length', 'numel', 'sum', 'max', 'min', 'abs', 'sqrt', 'exp', 'log',
    'sin', 'cos', 'tan', 'asin', 'acos', 'atan', 'atan2', 'sinc', 'disp',
    'fprintf', 'sprintf', 'error', 'warning', 'tic', 'toc', 'meshgrid', 'surf',
    'imagesc', 'colorbar', 'set', 'get', 'strcmp', 'isempty', 'isnan',
    'step', 'impulse', 'tf', 'num2str', 'ss', 'bode', 'nyquist', 'rlocus',
    'lsim', 'feedback', 'series', 'parallel', 'tfdata',
}

# OOXML 子元素必须按 schema 顺序排列，否则 Word 会静默忽略属性
RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps',
             'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint',
             'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
             'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect',
             'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang',
             'eastAsianLayout', 'specVanish', 'oMath']
PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr',
             'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd',
             'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN',
             'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind',
             'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl',
             'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange']
TBLPR_ORDER = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual',
               'tblStyleRowBandSize', 'tblStyleColBandSize', 'tblW', 'jc',
               'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout',
               'tblCellMar', 'tblLook', 'tblCaption', 'tblDescription']
TCPR_ORDER = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders',
              'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign',
              'hideMark']


def reorder(el, order):
    idx = {qn('w:' + n): i for i, n in enumerate(order)}
    kids = sorted(el, key=lambda k: idx.get(k.tag, len(order)))
    for k in kids:
        el.remove(k)
    for k in kids:
        el.append(k)


def w_el(tag, **attrs):
    e = OxmlElement('w:' + tag)
    for k, v in attrs.items():
        e.set(qn('w:' + k), str(v))
    return e


# ---------------------------------------------------------------- 文字
def style_run(run, font, size, bold=False, color=COLOR_BLACK):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rf = rPr.find(qn('w:rFonts'))
    if rf is None:
        rf = w_el('rFonts')
        rPr.insert(0, rf)
    rf.set(qn('w:ascii'), font)
    rf.set(qn('w:hAnsi'), font)
    rf.set(qn('w:cs'), font)
    rf.set(qn('w:eastAsia'), CJK_FONT)
    rPr.append(w_el('kern', val='0'))   # 关 kerning，中英交界才不会被拉开
    reorder(rPr, RPR_ORDER)


def code_para(p):
    pPr = p._p.get_or_add_pPr()
    for tag in ('autoSpaceDE', 'autoSpaceDN'):
        pPr.append(w_el(tag, val='0'))  # 关中西文自动间距
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if LINE_MODE == 'exact':
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(LINE_PT)
    else:
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
        pf.line_spacing = 1.0
    reorder(pPr, PPR_ORDER)


# ---------------------------------------------------------------- 语法着色
def split_words(text, keywords, builtins):
    segs = []
    for piece in re.split(r'(\w+)', text):
        if not piece:
            continue
        if piece in keywords or piece in builtins:
            segs.append((piece, COLOR_KEYWORD))
        else:
            segs.append((piece, COLOR_BLACK))
    return segs


def highlight_python(lines):
    out, in_doc = [], False
    for line in lines:
        quotes = line.count('"""')
        if in_doc or line.lstrip().startswith('"""'):
            out.append([(line, COLOR_STRING)] if line else [])
            if quotes % 2 == 1:
                in_doc = not in_doc
            continue
        segs, buf, i = [], '', 0
        while i < len(line):
            ch = line[i]
            if ch == '"':
                if buf:
                    segs.extend(split_words(buf, PY_KEYWORDS, PY_BUILTINS)); buf = ''
                j = i + 1
                while j < len(line) and line[j] != '"':
                    j += 1
                j = min(j + 1, len(line))
                segs.append((line[i:j], COLOR_STRING))
                i = j
            elif ch == '#':
                if buf:
                    segs.extend(split_words(buf, PY_KEYWORDS, PY_BUILTINS)); buf = ''
                segs.append((line[i:], COLOR_COMMENT))
                i = len(line)
            else:
                buf += ch; i += 1
        if buf:
            segs.extend(split_words(buf, PY_KEYWORDS, PY_BUILTINS))
        out.append(segs)
    return out


def _is_transpose(line, i):
    """单引号紧跟操作数（字母/数字/右括号/点）时是转置，不是字符串。"""
    j = i - 1
    while j >= 0 and line[j] in ' \t':
        j -= 1
    if j < 0:
        return False
    prev = line[j]
    return prev.isalnum() or prev in "_)]}'."


def highlight_matlab(lines):
    out, in_block = [], False
    for line in lines:
        stripped = line.strip()
        if in_block or stripped == '%{':
            out.append([(line, COLOR_COMMENT)] if line else [])
            if stripped == '%{':
                in_block = True
            elif stripped == '%}':
                in_block = False
            continue
        segs, buf, i = [], '', 0
        while i < len(line):
            ch = line[i]
            if ch == '%':
                if buf:
                    segs.extend(split_words(buf, M_KEYWORDS, M_BUILTINS)); buf = ''
                segs.append((line[i:], COLOR_COMMENT))
                i = len(line)
            elif ch == "'" and not _is_transpose(line, i):
                if buf:
                    segs.extend(split_words(buf, M_KEYWORDS, M_BUILTINS)); buf = ''
                j = i + 1
                while j < len(line):
                    if line[j] == "'":
                        if j + 1 < len(line) and line[j + 1] == "'":
                            j += 2
                            continue
                        j += 1
                        break
                    j += 1
                segs.append((line[i:j], COLOR_STRING))
                i = j
            else:
                buf += ch; i += 1
        if buf:
            segs.extend(split_words(buf, M_KEYWORDS, M_BUILTINS))
        out.append(segs)
    return out


# ---------------------------------------------------------------- 表格
def prep_table(table):
    tblPr = table._tbl.tblPr
    for tag in ('tblW', 'jc', 'tblLayout', 'tblInd', 'tblBorders', 'tblCellMar'):
        for old in tblPr.findall(qn('w:' + tag)):
            tblPr.remove(old)
    tblPr.append(w_el('tblW', w=int((NUM_COL_PT + CODE_COL_PT) * 20), type='dxa'))
    tblPr.append(w_el('jc', val='left'))
    tblPr.append(w_el('tblInd', w=int(TBL_IND_PT * 20), type='dxa'))
    borders = w_el('tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        borders.append(w_el(edge, val='nil'))
    tblPr.append(borders)
    tblPr.append(w_el('tblLayout', type='fixed'))
    mar = w_el('tblCellMar')
    for edge in ('top', 'left', 'bottom', 'right'):
        mar.append(w_el(edge, w='0', type='dxa'))
    tblPr.append(mar)
    reorder(tblPr, TBLPR_ORDER)

    grid = table._tbl.find(qn('w:tblGrid'))
    for gc in list(grid):
        grid.remove(gc)
    for w in (NUM_COL_PT, CODE_COL_PT):
        grid.append(w_el('gridCol', w=int(w * 20)))


def prep_cell(cell, width_pt, margins, bordered=False, v_align='bottom',
              borders=('top', 'left', 'bottom', 'right')):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ('tcW', 'tcBorders', 'tcMar', 'vAlign'):
        for old in tcPr.findall(qn('w:' + tag)):
            tcPr.remove(old)
    tcPr.append(w_el('tcW', w=int(width_pt * 20), type='dxa'))
    if bordered:
        b = w_el('tcBorders')
        for edge in ('top', 'left', 'bottom', 'right'):
            if edge in borders:
                b.append(w_el(edge, val='single', sz=BORDER_SZ, space='0',
                              color='000000'))
            else:
                b.append(w_el(edge, val='nil'))
        tcPr.append(b)
    mar = w_el('tcMar')
    for edge, val in zip(('top', 'left', 'bottom', 'right'), margins):
        mar.append(w_el(edge, w=int(val * 20), type='dxa'))
    tcPr.append(mar)
    tcPr.append(w_el('vAlign', val=v_align))
    reorder(tcPr, TCPR_ORDER)


# ---------------------------------------------------------------- 主流程
def _setup_doc(doc):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Pt(75.6)
    sec.top_margin = sec.bottom_margin = Pt(72)
    sec.footer_distance = Pt(38.6)

    normal = doc.styles['Normal']
    normal.font.size = Pt(CODE_SIZE)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)
    pPr = fp._p.get_or_add_pPr()
    mark = w_el('rPr')
    rf = w_el('rFonts', ascii='Times New Roman', hAnsi='Times New Roman',
             cs='Times New Roman', eastAsia=CJK_FONT)
    mark.append(rf)
    mark.append(w_el('sz', val='24'))
    mark.append(w_el('szCs', val='24'))
    pPr.append(mark)
    for item in ('begin', ' PAGE ', 'separate', '1', 'end'):
        r = fp.add_run()
        style_run(r, 'Times New Roman', 12)
        if item in ('begin', 'separate', 'end'):
            r._r.append(w_el('fldChar', fldCharType=item))
        elif item.startswith(' ') and item.endswith(' '):
            t = OxmlElement('w:instrText')
            t.set(qn('xml:space'), 'preserve')
            t.text = item
            r._r.append(t)
        else:
            t = OxmlElement('w:t')
            t.text = item
            r._r.append(t)


def add_title(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(14)
    style_run(p.add_run(title), HEAD_FONT, 12, bold=True)


def add_block(doc, heading, code_text, lang='python', gap=6.6):
    """追加一个「标题 + 带行号的代码框」。每行代码都是独立表格行，
    行号永远贴着自己那一行，单倍行距下中文行被撑高也不会错位。"""
    lines = code_text.replace('\t', '    ').rstrip('\n').split('\n')
    highlight = highlight_matlab if lang.lower() in ('matlab', 'm', 'octave') \
        else highlight_python

    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True     # 标题与代码框同页
    p.paragraph_format.space_before = Pt(gap)
    p.paragraph_format.space_after = Pt(1.9)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.line_spacing = 1.0
    if '：' in heading:
        name, tail = heading.split('：', 1)
        style_run(p.add_run(name), CODE_FONT, 12, bold=True)
        style_run(p.add_run('：' + tail), HEAD_FONT, 12, bold=True)
    else:
        style_run(p.add_run(heading), HEAD_FONT, 12, bold=True)

    n = len(lines)
    table = doc.add_table(rows=n, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    prep_table(table)

    segs_all = highlight(lines)
    for i in range(n):
        row = table.rows[i]
        first, last = i == 0, i == n - 1
        top = PAD_TOP if first else 0
        bottom = PAD_BOTTOM if last else 0
        num_cell, code_cell = row.cells
        prep_cell(num_cell, NUM_COL_PT, (top, 0, bottom, NUM_PAD_RIGHT))
        prep_cell(code_cell, CODE_COL_PT, (top, PAD_LEFT, bottom, PAD_RIGHT),
                  bordered=True,
                  borders=('top' if first else None, 'left',
                           'bottom' if last else None, 'right'))

        p = num_cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        code_para(p)
        style_run(p.add_run(str(i + 1)), 'Times New Roman', NUM_SIZE,
                  color=NUM_COLOR)

        p = code_cell.paragraphs[0]
        code_para(p)
        segs = segs_all[i]
        if not segs:
            style_run(p.add_run(''), CODE_FONT, CODE_SIZE)
        for text, color in segs:
            style_run(p.add_run(text), CODE_FONT, CODE_SIZE, color=color)

        row._tr.get_or_add_trPr().append(w_el('cantSplit'))


def build(code_text, heading, out='代码排版.docx', lang='python',
          title='附录 2：核心代码'):
    doc = Document()
    _setup_doc(doc)
    add_title(doc, title)
    add_block(doc, heading, code_text, lang)
    doc.save(out)
    return out


def build_many(blocks, out, title=None, base=None):
    """blocks = [(heading, code_text, lang), ...]；base 传已有 docx 时在其后追加。"""
    doc = Document(base) if base else Document()
    if not base:
        _setup_doc(doc)
        if title:
            add_title(doc, title)
    for heading, code_text, lang in blocks:
        add_block(doc, heading, code_text, lang)
    doc.save(out)
    return out


if __name__ == '__main__':
    args = [a for a in sys.argv[1:]]
    out = append = title = text_inline = None
    if '--text' in args:
        k = args.index('--text'); text_inline = args[k + 1]; del args[k:k + 2]
    if '--title' in args:
        k = args.index('--title'); title = args[k + 1]; del args[k:k + 2]
    if '--out' in args:
        k = args.index('--out'); out = args[k + 1]; del args[k:k + 2]
    if '--append' in args:
        k = args.index('--append'); append = args[k + 1]; del args[k:k + 2]
    if not args and text_inline is None:
        sys.exit('用法：python code2docx.py 代码文件 "文件名：说明" [python|matlab]'
                 ' [--out 结果.docx] [--append 已有.docx]')
    if text_inline is not None:          # 直接给代码文本
        src = 'code'
        text = text_inline
        head = args[0] if args else '代码片段'
        lang = args[1] if len(args) > 1 else 'python'
    else:
        src = args[0]
        text = open(src, encoding='utf-8').read()
        head = args[1] if len(args) > 1 else os.path.basename(src) + '：代码'
        lang = args[2] if len(args) > 2 else \
            ('matlab' if os.path.splitext(src)[1].lower() == '.m' else 'python')
    out = out or os.path.splitext(os.path.basename(src))[0] + '_排版.docx'
    if append:
        print(build_many([(head, text, lang)], out, base=append))
    else:
        print(build(text, head, out, lang=lang,
                    title=title or '附录 2：核心代码'))
```

## 自定义

- 换字体：改 `CODE_FONT`（原稿是 DejaVu Sans Mono，Windows 一般没有，用 Consolas）
- 换字号：改 `CODE_SIZE` / `NUM_SIZE`；行号列宽 `NUM_COL_PT` 至少留到"字号 × 2 × 0.6"才能容纳两位数
- 修改边框落点：`TBL_IND_PT = 75.6 − (NUM_COL_PT 与边距之差)`，当前值让左边框落在 87.5pt

