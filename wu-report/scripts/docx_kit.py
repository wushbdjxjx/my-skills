# -*- coding: utf-8 -*-
"""中文实验报告 DOCX 排版工具箱（python-docx 封装）。

核心约定
--------
1. **缩进必须双写**：Word/WPS 中 `w:ind/@w:firstLineChars`（字符单位）优先于
   `@w:firstLine`（twips）。学校模板的 Normal 样式常自带 `firstLineChars=200`，
   只写 `firstLine=0` 的标题照样会缩进两格。本模块的每个段落都同时写这两个属性。
2. **一切显式声明**：字体（中文/西文）、字号、行距、字色都写到 run 上，不依赖样式，
   避免改写模板样式把封面版式带跑。
3. **公式用真上标**：正文里用 `^{...}` 表示上标、`_{...}` 表示下标，渲染成
   `w:vertAlign`，不用 `s^2` 或 Unicode 上标字符（宋体缺字）。

用法见同目录 `inspect_materials.py`（素材盘点）与 `verify_report.py`（成稿校验）。
"""

import re

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

W_NS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

DEFAULTS = {
    'body_cn': '宋体',
    'body_en': 'Times New Roman',
    'head_cn': '黑体',
    'code_en': 'Consolas',
    'body_size': 12.0,      # 小四
    'code_size': 9.0,
}

SCRIPT_RE = re.compile(r'([\^_]\{[^}]*\})')
LATIN_RE = re.compile(r'([A-Za-z]+)')

# 构建期自检要拦的占位符；命中即视为"还没写完"
PLACEHOLDERS = ('TODO', 'XXX', '待补充', '待填', '未填')


class BuildError(Exception):
    """构建期自检失败（成稿还没保存就报错，避免渲染完再肉眼返工）。"""


def _as_lines(src):
    """str 视为文件路径按 UTF-8 读行；list/tuple 原样返回；None 返回 None。"""
    if src is None:
        return None
    if isinstance(src, str):
        with open(src, encoding='utf-8') as f:
            return [line.rstrip('\n').rstrip() for line in f]
    return [str(line).rstrip() for line in src]


def lint_docx(path, strict=False):
    """对已存在的 docx 跑同一套 lint（build_once.py 用），返回问题清单。"""
    doc = Document(path)
    rb = ReportBuilder.__new__(ReportBuilder)
    rb.doc = doc
    rb.f = dict(DEFAULTS)
    rb.fig_no = 0
    rb.tbl_no = 0
    return rb.lint(strict=strict)


# --------------------------------------------------------------------------- #
# 低层工具
# --------------------------------------------------------------------------- #
def style_run(run, cn='宋体', en='Times New Roman', size=12, bold=False,
              italic=False, superscript=False, subscript=False, color=None):
    """给 run 显式设置中西文字体（中文必须写 w:eastAsia，否则不生效）。"""
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if superscript:
        run.font.superscript = True
    if subscript:
        run.font.subscript = True
    if color is not None:
        run.font.color.rgb = color
    run.font.name = en
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), en)
    rFonts.set(qn('w:hAnsi'), en)
    rFonts.set(qn('w:eastAsia'), cn)
    rFonts.set(qn('w:cs'), en)
    return run


def set_ind(paragraph, first_line_pt=None, first_line_chars=None, left_cm=None,
            hanging_pt=None):
    """同时写入 firstLine / firstLineChars / left / leftChars，确定性最强。"""
    pf = paragraph.paragraph_format
    if left_cm is not None:
        pf.left_indent = Cm(left_cm)
    if first_line_pt is None and first_line_chars is None and hanging_pt is None:
        return paragraph
    if hanging_pt is not None:
        pf.first_line_indent = Pt(-hanging_pt)
    else:
        pf.first_line_indent = Pt(first_line_pt or 0)
    pPr = paragraph._p.pPr
    ind = pPr.find(qn('w:ind'))
    if ind is not None:
        chars = first_line_chars if first_line_chars is not None else 0
        ind.set(qn('w:firstLineChars'), str(int(chars)))
        if left_cm is not None:
            ind.set(qn('w:leftChars'), '0')
    return paragraph


def shade(paragraph, fill):
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    pPr.append(shd)


def border_bottom(paragraph, color='D9D9D9', size='4'):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), size)
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def table_borders(table, edge_size='4'):
    tblPr = table._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement('w:%s' % edge)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), edge_size)
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), '000000')
        borders.append(el)
    tblPr.append(borders)


def cell_margins(table, left=80, right=80, top=20, bottom=20):
    tblPr = table._tbl.tblPr
    mar = OxmlElement('w:tblCellMar')
    for tag, val in (('top', top), ('left', left), ('bottom', bottom), ('right', right)):
        el = OxmlElement('w:%s' % tag)
        el.set(qn('w:w'), str(val))
        el.set(qn('w:type'), 'dxa')
        mar.append(el)
    tblPr.append(mar)


def usable_width_cm(doc, section_index=-1):
    sec = doc.sections[section_index]
    return sec.page_width.cm - sec.left_margin.cm - sec.right_margin.cm


def code_capacity(usable_cm, size_pt, indent_cm=0.0, char_ratio=0.55):
    """等宽字体一行最多能放多少“西文字符宽度”（中文按 2 计）。"""
    per_char_cm = size_pt * char_ratio / 28.35
    return int((usable_cm - indent_cm) / per_char_cm)


def display_width(text):
    """按中文全角 2、西文 1 估算显示宽度。"""
    import unicodedata
    return sum(2 if unicodedata.east_asian_width(c) in 'WF' else 1 for c in text)


# --------------------------------------------------------------------------- #
# 报告构建器
# --------------------------------------------------------------------------- #
class ReportBuilder:
    """在给定模板（封面底稿）后追加正文。

    典型用法::

        rb = ReportBuilder(template='报告封面.docx')
        rb.fill_cover(title='自动控制原理实验报告',
                      fields={'学生姓名': '张三', '学号': '2023xxxx'})
        rb.h1('一、实验目的')
        rb.body('……')
        rb.code(['num = [1, 5];', 'G = tf(num, den)'])
        rb.output(['G =', '', '   s + 5', '  --------'])
        rb.figure('fig1.jpg', 12, '比例环节的单位阶跃响应')
        rb.save('报告.docx')
    """

    def __init__(self, template=None, fonts=None, body_size=None):
        self.doc = Document(template) if template else Document()
        self.f = dict(DEFAULTS)
        if fonts:
            self.f.update(fonts)
        if body_size:
            self.f['body_size'] = body_size
        self.fig_no = 0
        self.tbl_no = 0

    # ---------------- 段落 ----------------
    def para(self, space_before=0, space_after=0, line=1.5, align=None,
             first_line_pt=0, first_line_chars=0, left_cm=None, keep_next=False):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(space_before)
        pf.space_after = Pt(space_after)
        pf.line_spacing = line
        if align is not None:
            p.alignment = align
        pf.keep_with_next = keep_next
        pf.widow_control = True
        set_ind(p, first_line_pt=first_line_pt,
                first_line_chars=first_line_chars, left_cm=left_cm)
        return p

    def rich(self, paragraph, text, size=None, cn=None, en=None, bold=False,
             math=False):
        """写入文本，支持 ^{上标} / _{下标}；math=True 时单字母变量用斜体。"""
        size = size if size is not None else self.f['body_size']
        cn = cn or self.f['body_cn']
        en = en or self.f['body_en']
        for part in SCRIPT_RE.split(text):
            if not part:
                continue
            if len(part) > 3 and part[0] in '^_' and part[1] == '{' and part[-1] == '}':
                inner = part[2:-1]
                style_run(paragraph.add_run(inner), cn=cn, en=en, size=size,
                          bold=bold,
                          italic=(math and len(inner) == 1 and inner.isalpha()),
                          superscript=(part[0] == '^'), subscript=(part[0] == '_'))
                continue
            if math:
                for tok in LATIN_RE.split(part):
                    if not tok:
                        continue
                    style_run(paragraph.add_run(tok), cn=cn, en=en, size=size,
                              bold=bold, italic=(len(tok) == 1 and tok.isalpha()))
            else:
                style_run(paragraph.add_run(part), cn=cn, en=en, size=size, bold=bold)

    def body(self, text, indent_chars=200, space_before=0, space_after=0,
             justify=True):
        """正文段：默认首行缩进 2 字符。

        indent_chars 是“字符单位”（200 = 2 个汉字宽）；twips 值按当前正文字号换算，
        两者同时写入，避免模板样式里的 firstLineChars 生效。
        """
        p = self.para(space_before=space_before, space_after=space_after,
                      line=1.5,
                      first_line_pt=self.f['body_size'] * indent_chars / 100.0,
                      first_line_chars=indent_chars,
                      align=WD_ALIGN_PARAGRAPH.JUSTIFY if justify else None)
        self.rich(p, text)
        return p

    def label(self, label, text):
        """“【标签】正文”或“标签：正文”，标签加粗；缩进与正文一致（2 字符）。"""
        p = self.para(line=1.5,
                      first_line_pt=self.f['body_size'] * 2.0,
                      first_line_chars=200,
                      align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        style_run(p.add_run(label), cn=self.f['body_cn'], en=self.f['body_en'],
                  size=self.f['body_size'], bold=True)
        self.rich(p, text)
        return p

    def heading(self, text, size, space_before, space_after, cn=None):
        p = self.para(space_before=space_before, space_after=space_after,
                      line=1.5, align=WD_ALIGN_PARAGRAPH.LEFT, keep_next=True)
        cn = cn or self.f['head_cn']
        for part in SCRIPT_RE.split(text):
            if not part:
                continue
            if len(part) > 3 and part[0] in '^_' and part[1] == '{' and part[-1] == '}':
                style_run(p.add_run(part[2:-1]), cn=cn, en=cn, size=size,
                          superscript=(part[0] == '^'), subscript=(part[0] == '_'))
            else:
                style_run(p.add_run(part), cn=cn, en=cn, size=size)
        return p

    def h1(self, text):
        """一级标题：黑体四号，顶格。"""
        return self.heading(text, 14, 14, 8)

    def h2(self, text):
        """二级标题：黑体小四，顶格。"""
        return self.heading(text, 12, 8, 4)

    def formula(self, text, space_before=3, space_after=3):
        p = self.para(space_before=space_before, space_after=space_after, line=1.5,
                      align=WD_ALIGN_PARAGRAPH.CENTER)
        self.rich(p, text, math=True)
        return p

    # ---------------- 代码与输出 ----------------
    def code(self, lines, size=None, fill='F2F2F2', indent_cm=0.5):
        """逐行一个段落：可跨页，且底纹连成一块。"""
        size = size or self.f['code_size']
        p = None
        for raw in lines:
            line = raw.rstrip()
            p = self.para(line=1.0, left_cm=indent_cm,
                          align=WD_ALIGN_PARAGRAPH.LEFT)
            if fill:
                shade(p, fill)
            style_run(p.add_run(line if line else ' '), cn=self.f['body_cn'],
                      en=self.f['code_en'], size=size)
        if p is not None:
            p.paragraph_format.space_after = Pt(4)
        return p

    def output(self, lines, size=None, indent_cm=0.7):
        """MATLAB 命令窗口输出：等宽、无底纹、左缩进略大。"""
        size = size or self.f['code_size']
        p = None
        for raw in lines:
            line = raw.rstrip()
            p = self.para(line=1.0, left_cm=indent_cm,
                          align=WD_ALIGN_PARAGRAPH.LEFT)
            style_run(p.add_run(line if line else ' '), cn=self.f['body_cn'],
                      en=self.f['code_en'], size=size)
        if p is not None:
            p.paragraph_format.space_after = Pt(4)
        return p

    # ---------------- 图表 ----------------
    def figure(self, path, width_cm, caption, space_before=6):
        self.fig_no += 1
        p = self.para(space_before=space_before, space_after=2, line=1.0,
                      align=WD_ALIGN_PARAGRAPH.CENTER, keep_next=True)
        p.add_run().add_picture(path, width=Cm(width_cm))
        cap = self.para(space_after=8, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        style_run(cap.add_run('图 %d　%s' % (self.fig_no, caption)), size=10.5)
        return p

    def table_caption(self, text):
        p = self.para(space_before=6, space_after=2, line=1.0,
                      align=WD_ALIGN_PARAGRAPH.CENTER, keep_next=True)
        style_run(p.add_run(text), size=10.5)
        return p

    def table(self, header, rows, widths_cm, caption=None, size=10.5,
              left_cols=(), header_center=True):
        """全框线表格：行不跨页、表头跨页重复、宽度按 cm 固定。"""
        if caption:
            self.tbl_no += 1
            self.table_caption('表 %d　%s' % (self.tbl_no, caption))
        tbl = self.doc.add_table(rows=1 + len(rows), cols=len(header))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        layout = OxmlElement('w:tblLayout')
        layout.set(qn('w:type'), 'fixed')
        tblPr.append(layout)
        tblW = OxmlElement('w:tblW')
        tblW.set(qn('w:w'), str(int(sum(widths_cm) * 567)))
        tblW.set(qn('w:type'), 'dxa')
        tblPr.append(tblW)
        table_borders(tbl)
        cell_margins(tbl)
        for idx, w in enumerate(widths_cm):
            tbl.columns[idx].width = Cm(w)
            for row in tbl.rows:
                row.cells[idx].width = Cm(w)
        for r_idx, values in enumerate([header] + rows):
            row = tbl.rows[r_idx]
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement('w:cantSplit'))
            if r_idx == 0:
                trPr.append(OxmlElement('w:tblHeader'))
            for c_idx, value in enumerate(values):
                cell = row.cells[c_idx]
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                para = cell.paragraphs[0]
                para.paragraph_format.space_before = Pt(1)
                para.paragraph_format.space_after = Pt(1)
                para.paragraph_format.line_spacing = 1.0
                set_ind(para, first_line_pt=0, first_line_chars=0)
                if r_idx == 0 and header_center:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    para.alignment = (WD_ALIGN_PARAGRAPH.LEFT if c_idx in left_cols
                                      else WD_ALIGN_PARAGRAPH.CENTER)
                self.rich(para, value, size=size, bold=(r_idx == 0))
        return tbl

    def write_lines(self, count=3, height_pt=28):
        """手写留白：n 条等宽浅灰横线。"""
        for _ in range(count):
            p = self.para(line=Pt(height_pt), align=WD_ALIGN_PARAGRAPH.LEFT)
            style_run(p.add_run(' '), size=12)
            border_bottom(p)

    # ---------------- 封面 ----------------
    def cover_paragraph(self, needle, normalize=True):
        """按文本找封面段落；normalize=True 时忽略空白（“学    号”与“学号”视为相同）。"""
        if normalize:
            key = re.sub(r'\s+', '', needle)
            for p in self.doc.paragraphs:
                if key in re.sub(r'\s+', '', p.text):
                    return p
            return None
        for p in self.doc.paragraphs:
            if needle in p.text:
                return p
        return None

    def set_cover_title(self, title, paragraph=None, needle=None, cn='华文楷体',
                        size=36):
        """改写封面标题：清空原有 run（保留段格式），按原字号重写。"""
        p = paragraph or (self.cover_paragraph(needle) if needle else None)
        if p is None:
            raise ValueError('找不到封面标题段落，请传入 paragraph 或 needle')
        for run in list(p.runs):
            run._element.getparent().remove(run._element)
        style_run(p.add_run(title), cn=cn, en=cn, size=size)
        return p

    def clear_runs(self, paragraph):
        for run in list(paragraph.runs):
            run._element.getparent().remove(run._element)
        return paragraph

    def fill_cover_field(self, label, value, size=18):
        """把“标签：____”里的空白 run 换成实际值（保留字体/字号/加粗）。"""
        p = self.cover_paragraph(label)
        if p is None:
            raise ValueError('找不到封面字段：%s' % label)
        target = None
        for run in reversed(list(p.runs)):
            if not run.text.strip():
                target = run
                break
        if target is None:
            target = p.add_run('')
        target.text = value
        style_run(target, cn=self.f['body_cn'], en=self.f['body_en'],
                  size=size, bold=True)
        return p

    def compress_section_break_paragraphs(self):
        """把带 sectPr 的段尾空行压到 1pt，避免封面多出一张近乎空白的页。"""
        for para in self.doc.paragraphs:
            pPr = para._p.pPr
            if pPr is not None and pPr.find(qn('w:sectPr')) is not None:
                self.clear_runs(para)
                style_run(para.add_run(' '), size=1)
                para.paragraph_format.line_spacing = Pt(1)
                para.paragraph_format.space_before = Pt(0)
                para.paragraph_format.space_after = Pt(0)
                return para
        return None

    def drop_trailing_empty_heading(self, style_name='Heading 1'):
        last = self.doc.paragraphs[-1]
        if last.style is not None and last.style.name == style_name and not last.text.strip():
            last._element.getparent().remove(last._element)
            return True
        return False

    # ---------------- 任务块与构建期自检 ----------------
    def _code_auto(self, lines, indent_cm=0.5):
        """按可用宽度自动选 9pt / 8.5pt；两人都放不下就报错，绝不静默折行。"""
        lines = list(lines)
        widest = max((display_width(line) for line in lines), default=1)
        usable = usable_width_cm(self.doc)
        cap9 = code_capacity(usable, 9.0, indent_cm)
        cap85 = code_capacity(usable, 8.5, indent_cm)
        if widest <= cap9:
            size = 9.0
        elif widest <= cap85:
            size = 8.5
        else:
            bad = max(lines, key=display_width)
            raise BuildError('代码行过宽 %d > %d（8.5pt 容量），请拆行或缩注释：%r'
                             % (widest, cap85, bad[:60]))
        self.code(lines, size=size, indent_cm=indent_cm)

    def task(self, heading, requirement, code=None, output=None, analysis=None,
             figures=(), tables=(), notes=(), command_intro=None,
             result_intro=None):
        """任务四段式骨架：要求 → 命令 → 结果（输出/图/表）→ 分析。

        code / output 既可以传文件路径（按 UTF-8 读行），也可以直接传字符串列表；
        figures 为 (图片路径, 宽度cm, 图注) 三元组列表；
        tables 为 (表头, 行列表, 列宽cm列表, 表题) 四元组列表；
        analysis 传 str 或 [str, ...]；notes 是分析之后追加的补充段。
        """
        self.h2(heading)
        self.label('任务要求：', requirement)

        lines = _as_lines(code)
        if lines:
            self.label('实验命令：', command_intro or '按下列脚本运行，命令与实验现场一致。')
            self._code_auto(lines)

        out = _as_lines(output)
        if out is not None or figures or tables:
            self.label('运行结果：', result_intro or '')
            if out:
                self.output(out)

        for path, width, caption in figures:
            self.figure(path, width, caption)
        for header, rows, widths, caption in tables:
            self.table(header, rows, widths, caption=caption)

        if analysis:
            if isinstance(analysis, str):
                self.label('结果分析：', analysis)
            else:
                self.label('结果分析：', analysis[0])
                for extra in analysis[1:]:
                    self.body(extra)
        for note in notes:
            self.body(note)

    def lint(self, strict=True):
        """成稿前的确定性自检：返回问题清单；strict=True 时有问题就抛 BuildError。

        查的是这次返工三轮才抓全的那几类缺陷，全部可数值判定：
        未渲染的花括号上下标、ASCII 引号、占位符、代码折行、图注表题编号、越界引用。
        """
        problems = []
        usable = usable_width_cm(self.doc)
        fig_no, tbl_no, body = [], [], []

        for idx, p in enumerate(self.doc.paragraphs, 1):
            text = p.text
            font = p.runs[0].font.name if p.runs else None
            is_code = (font == self.f['code_en'])
            if not is_code:
                if text.strip():
                    body.append(text)
                    m = re.match(r'^图\s*(\d+)', text.strip())
                    if m:
                        fig_no.append(int(m.group(1)))
                    m = re.match(r'^表\s*(\d+)', text.strip())
                    if m:
                        tbl_no.append(int(m.group(1)))
                if re.search(r'[\^_]\{', text):
                    problems.append('第 %d 段残留未渲染的花括号上下标（公式里不能嵌套 {}）：%s'
                                    % (idx, text.strip()[:40]))
                if '"' in text:
                    problems.append('第 %d 段含 ASCII 双引号，中文正文请用“”：%s'
                                    % (idx, text.strip()[:40]))
                for hit in PLACEHOLDERS:
                    if hit in text:
                        problems.append('第 %d 段含占位符 %s：%s'
                                        % (idx, hit, text.strip()[:40]))
            elif text.strip():
                size = p.runs[0].font.size.pt if p.runs[0].font.size else self.f['code_size']
                cap = code_capacity(usable, size, 0.5)
                width = display_width(text)
                if width > cap:
                    problems.append('第 %d 段等宽文本会折行 %d > %d：%s'
                                    % (idx, width, cap, text.strip()[:40]))

        for tbl in self.doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    if '"' in cell.text:
                        problems.append('表格单元格含 ASCII 双引号：%s' % cell.text.strip()[:40])

        for name, nums in (('图注', fig_no), ('表题', tbl_no)):
            if nums != list(range(1, len(nums) + 1)):
                problems.append('%s 编号不连续：%s（应为 1..%d）' % (name, nums, len(nums)))

        joined = '\n'.join(body)
        for prefix, have in (('图', len(fig_no)), ('表', len(tbl_no))):
            over = sorted({int(n) for n in re.findall(prefix + r'\s*(\d+)', joined)
                           if int(n) > have})
            if over:
                problems.append('正文引用了不存在的%s号 %s（实际只有 %d 个）'
                                % (prefix, over, have))

        if problems and strict:
            raise BuildError('构建期自检发现 %d 处问题，先改构建脚本再重跑：\n  - %s'
                             % (len(problems), '\n  - '.join(problems)))
        return problems

    # ---------------- 输出 ----------------
    def save(self, path, fallback_dir=None, lint=True):
        """保存；目标被 Word/WPS 占用时改存到 fallback_dir 并返回实际路径。

        lint=True（默认）先跑自检：宁可在这里报错，也别渲染完再肉眼返工。
        """
        import os

        if lint:
            self.lint()
        os.makedirs(os.path.dirname(os.path.abspath(path)) or '.', exist_ok=True)
        try:
            self.doc.save(path)
            return path
        except PermissionError:
            if not fallback_dir:
                raise
            alt = os.path.join(fallback_dir, os.path.basename(path))
            self.doc.save(alt)
            return alt
