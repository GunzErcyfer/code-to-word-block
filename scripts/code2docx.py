# -*- coding: utf-8 -*-
"""
把源码文件或代码文本排成 LaTeX listings 风格的 Word 代码块：
行号在细边框外右侧对齐，中文宋体、西文等宽，可用 --theme 选择配色。

用法：
    python code2docx.py 代码.c "文件名：说明"             # 自动按文件后缀识别语言
    python code2docx.py 代码.m "文件名：说明" --out 结果.docx
    python code2docx.py 代码.m "文件名：说明" --append 已有.docx   # 接在文档末尾
用 --lang cpp 可将 .h 文件明确按 C++ 排版。
"""
import os
import re
import sys
from dataclasses import dataclass
from typing import Optional

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from pygments.lexers import get_lexer_by_name
from pygments.token import Comment, Keyword, Name, Operator, String

LANGUAGE_EXTENSIONS = {
    'python': ('.py', '.pyw'),
    'matlab': ('.m',),
    'c': ('.c', '.h'),
    'cpp': ('.cpp', '.cc', '.cxx', '.hpp', '.hh', '.hxx'),
    'javascript': ('.js', '.mjs', '.cjs'),
    'typescript': ('.ts', '.mts', '.cts'),
    'jsx': ('.jsx',),
    'tsx': ('.tsx',),
    'bash': ('.sh', '.bash'),
    'powershell': ('.ps1', '.psm1', '.psd1'),
    'batch': ('.bat', '.cmd'),
    'json': ('.json',),
    'yaml': ('.yaml', '.yml'),
    'toml': ('.toml',),
    'html': ('.html', '.htm'),
    'css': ('.css',),
    'xml': ('.xml',),
    'text': ('.txt',),
}
LANGUAGE_BY_EXTENSION = {
    extension: language
    for language, extensions in LANGUAGE_EXTENSIONS.items()
    for extension in extensions
}
LANGUAGE_ALIASES = {
    'octave': 'matlab',
    'c++': 'cpp',
    'shell': 'bash',
    'pwsh': 'powershell',
    'dosbatch': 'batch',
    'plain': 'text',
}

# ---------------------------------------------------------------- 版式常量
CODE_FONT = 'Consolas'   # 原稿是 DejaVu Sans Mono；Consolas 是 Office 自带等宽字体
CJK_FONT = '宋体'                  # 代码里的中文
HEAD_FONT = '黑体'                 # 标题
CODE_SIZE = 9.0                    # 代码字号 pt
NUM_SIZE = 8.0                     # 行号字号 pt
LINE_MODE = 'single'               # 'single' 真单倍行距；'exact' 固定 10.5pt（中文行不会被撑高）
LINE_PT = 10.5                     # exact 模式的行距
COLOR_BLACK = RGBColor(0x00, 0x00, 0x00)


@dataclass(frozen=True)
class CodePalette:
    text: RGBColor
    keyword: RGBColor
    comment: RGBColor
    string: RGBColor
    line_number: RGBColor
    background: Optional[str]
    border: str


def _palette(*, text, keyword, comment, string, line_number,
             background=None, border='000000'):
    return CodePalette(
        text=RGBColor.from_string(text),
        keyword=RGBColor.from_string(keyword),
        comment=RGBColor.from_string(comment),
        string=RGBColor.from_string(string),
        line_number=RGBColor.from_string(line_number),
        background=background,
        border=border,
    )


THEMES = {
    'default': _palette(text='000000', keyword='0000FF', comment='008000',
                        string='BF00BF', line_number='808080'),
    'vscode-dark': _palette(text='D4D4D4', keyword='569CD6', comment='6A9955',
                            string='CE9178', line_number='6A6A6A',
                            background='1E1E1E', border='595959'),
    'pycharm-light': _palette(text='202530', keyword='000080', comment='646E7B',
                              string='067D17', line_number='626C78',
                              background='F4F7FB', border='93A2B2'),
    'warm-paper': _palette(text='332B25', keyword='8A4540', comment='685A43',
                           string='1F5C51', line_number='746146',
                           background='FAF2E3', border='A99676'),
}
DEFAULT_PALETTE = THEMES['default']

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
def split_words(text, keywords, builtins, palette=DEFAULT_PALETTE):
    segs = []
    for piece in re.split(r'(\w+)', text):
        if not piece:
            continue
        if piece in keywords or piece in builtins:
            segs.append((piece, palette.keyword))
        else:
            segs.append((piece, palette.text))
    return segs


def highlight_python(lines, palette=DEFAULT_PALETTE):
    out, in_doc = [], False
    for line in lines:
        quotes = line.count('"""')
        if in_doc or line.lstrip().startswith('"""'):
            out.append([(line, palette.string)] if line else [])
            if quotes % 2 == 1:
                in_doc = not in_doc
            continue
        segs, buf, i = [], '', 0
        while i < len(line):
            ch = line[i]
            if ch == '"':
                if buf:
                    segs.extend(split_words(buf, PY_KEYWORDS, PY_BUILTINS, palette)); buf = ''
                j = i + 1
                while j < len(line) and line[j] != '"':
                    j += 1
                j = min(j + 1, len(line))
                segs.append((line[i:j], palette.string))
                i = j
            elif ch == '#':
                if buf:
                    segs.extend(split_words(buf, PY_KEYWORDS, PY_BUILTINS, palette)); buf = ''
                segs.append((line[i:], palette.comment))
                i = len(line)
            else:
                buf += ch; i += 1
        if buf:
            segs.extend(split_words(buf, PY_KEYWORDS, PY_BUILTINS, palette))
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


def highlight_matlab(lines, palette=DEFAULT_PALETTE):
    out, in_block = [], False
    for line in lines:
        stripped = line.strip()
        if in_block or stripped == '%{':
            out.append([(line, palette.comment)] if line else [])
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
                    segs.extend(split_words(buf, M_KEYWORDS, M_BUILTINS, palette)); buf = ''
                segs.append((line[i:], palette.comment))
                i = len(line)
            elif ch == "'" and not _is_transpose(line, i):
                if buf:
                    segs.extend(split_words(buf, M_KEYWORDS, M_BUILTINS, palette)); buf = ''
                j = i + 1
                while j < len(line):
                    if line[j] == "'":
                        if j + 1 < len(line) and line[j + 1] == "'":
                            j += 2
                            continue
                        j += 1
                        break
                    j += 1
                segs.append((line[i:j], palette.string))
                i = j
            else:
                buf += ch; i += 1
        if buf:
            segs.extend(split_words(buf, M_KEYWORDS, M_BUILTINS, palette))
        out.append(segs)
    return out


def resolve_language(language):
    name = language.strip().lower().lstrip('.')
    name = LANGUAGE_ALIASES.get(name, LANGUAGE_BY_EXTENSION.get('.' + name, name))
    if name not in LANGUAGE_EXTENSIONS:
        raise ValueError(f'不支持的语言 {language!r}。可用语言：{"、".join(LANGUAGE_EXTENSIONS)}')
    return name


def token_color(token, palette):
    if token in String or token in Comment.PreprocFile:
        return palette.string
    if token in Comment.Preproc or token in Keyword or token in Operator.Word:
        return palette.keyword
    if token in Name.Builtin or token in Name.Tag or token in Name.Attribute:
        return palette.keyword
    if token in Comment:
        return palette.comment
    return palette.text


def highlight_code(lines, language, palette):
    if language == 'python':
        return highlight_python(lines, palette)
    if language == 'matlab':
        return highlight_matlab(lines, palette)
    if language == 'text':
        return [[(line, palette.text)] if line else [] for line in lines]

    # Lex the whole block so multiline comments and strings keep their state.
    # The added newline lets line-oriented lexers classify the final line.
    source = '\n'.join(lines) + '\n'
    lexer = get_lexer_by_name(language)
    tokens = list(lexer.get_tokens_unprocessed(source))
    if ''.join(value for _, _, value in tokens) != source:
        return [[(line, palette.text)] if line else [] for line in lines]

    rows = [[]]
    for _, token, value in tokens:
        first, *rest = value.split('\n')
        color = token_color(token, palette)
        if first:
            rows[-1].append((first, color))
        for piece in rest:
            rows.append([(piece, color)] if piece else [])
    return rows[:-1]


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
              borders=('top', 'left', 'bottom', 'right'), palette=DEFAULT_PALETTE):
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
                              color=palette.border))
            else:
                b.append(w_el(edge, val='nil'))
        tcPr.append(b)
        if palette.background is not None:
            tcPr.append(w_el('shd', val='clear', color='auto', fill=palette.background))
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


def add_block(doc, heading, code_text, lang='python', gap=6.6, theme='default'):
    """追加一个「标题 + 带行号的代码框」。每行代码都是独立表格行，
    行号永远贴着自己那一行，单倍行距下中文行被撑高也不会错位。"""
    palette = THEMES[theme]
    normalized = code_text.replace('\r\n', '\n').replace('\r', '\n').replace('\t', '    ')
    lines = normalized.rstrip('\n').split('\n')
    segs_all = highlight_code(lines, resolve_language(lang), palette)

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
                           'bottom' if last else None, 'right'),
                  palette=palette)

        p = num_cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        code_para(p)
        style_run(p.add_run(str(i + 1)), 'Times New Roman', NUM_SIZE,
                  color=palette.line_number)

        p = code_cell.paragraphs[0]
        code_para(p)
        segs = segs_all[i]
        if not segs:
            style_run(p.add_run(''), CODE_FONT, CODE_SIZE)
        for text, color in segs:
            style_run(p.add_run(text), CODE_FONT, CODE_SIZE, color=color)

        row._tr.get_or_add_trPr().append(w_el('cantSplit'))


def build(code_text, heading, out='代码排版.docx', lang='python',
          title='附录 2：核心代码', theme='default'):
    doc = Document()
    _setup_doc(doc)
    add_title(doc, title)
    add_block(doc, heading, code_text, lang, theme=theme)
    doc.save(out)
    return out


def build_many(blocks, out, title=None, base=None, theme='default'):
    """blocks = [(heading, code_text, lang), ...]；base 传已有 docx 时在其后追加。"""
    doc = Document(base) if base else Document()
    if not base:
        _setup_doc(doc)
        if title:
            add_title(doc, title)
    for heading, code_text, lang in blocks:
        add_block(doc, heading, code_text, lang, theme=theme)
    doc.save(out)
    return out


def main(args):
    usage = (
        '用法：python scripts/code2docx.py 代码文件 "文件名：说明" [语言]\n'
        '      python scripts/code2docx.py --text "代码文本" "说明" [语言]\n'
        '选项：--lang 语言  --out 结果.docx  --append 已有.docx  --title 文档标题\n'
        f'语言：{" | ".join(LANGUAGE_EXTENSIONS)}\n'
        f'配色：--theme {" | ".join(THEMES)}（默认 default）'
    )
    if args in (['-h'], ['--help']):
        print(usage)
        return

    options = {}
    positional = []
    arguments = iter(args)
    for argument in arguments:
        flag, equals, value = argument.partition('=')
        if flag not in ('--text', '--title', '--out', '--append', '--theme', '--lang'):
            positional.append(argument)
            continue
        if not equals:
            value = next(arguments, None)
        if value is None:
            sys.exit(f'{flag} 需要一个值。')
        options[flag] = value

    theme = options.get('--theme', 'default')
    if theme not in THEMES:
        sys.exit(f'请为 --theme 指定以下配色之一：{"、".join(THEMES)}')
    text_inline = options.get('--text')
    if not positional and text_inline is None:
        sys.exit(usage)
    if text_inline is not None:
        src = 'code'
        text = text_inline
        head = positional[0] if positional else '代码片段'
        inferred = 'python'
        positional_language = positional[1] if len(positional) > 1 else None
    else:
        src = positional[0]
        with open(src, encoding='utf-8-sig') as source:
            text = source.read()
        head = positional[1] if len(positional) > 1 else os.path.basename(src) + '：代码'
        inferred = LANGUAGE_BY_EXTENSION.get(os.path.splitext(src)[1].lower(), 'python')
        positional_language = positional[2] if len(positional) > 2 else None
    try:
        lang = resolve_language(options.get('--lang', positional_language or inferred))
    except ValueError as error:
        sys.exit(str(error))

    out = options.get('--out') or os.path.splitext(os.path.basename(src))[0] + '_排版.docx'
    append = options.get('--append')
    if append:
        print(build_many([(head, text, lang)], out, base=append, theme=theme))
    else:
        print(build(text, head, out, lang=lang,
                    title=options.get('--title') or '附录 2：核心代码', theme=theme))


if __name__ == '__main__':
    main(sys.argv[1:])
