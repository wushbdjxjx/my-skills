# -*- coding: utf-8 -*-
"""成稿结构与版面校验（不渲染、不目视，全部可数值判定）。

检查项
------
  A. 标题缩进：黑体标题必须 firstLine=0 且 firstLineChars=0（模板常自带 2 字符缩进）
  B. 正文缩进：正文段应有首行缩进（firstLine>0）
  C. 代码行宽：Consolas 行按可用宽度换算字符容量，超宽即会折行
  D. 表格宽度：各列宽度之和 ≤ 可用宽度
  E. 图片宽度：≤ 可用宽度（留 0 余量即为顶格）
  F. 图表配对：图注数 = 内嵌图片数，表题数 = 表格数
  G. 手写留白：带下边框的空段成组统计（思考题/总结各几行）
  H. 占位符：TODO/XXX/待补充/未填 等
  I. 图片一致性：嵌入图片 md5 是否与素材文件吻合（防止串图）
  J. PDF 分页：页数、疑似空白页、封面是否独占首页

用法
----
  python verify_report.py report.docx
  python verify_report.py report.docx --pdf report.pdf --expect-figures 7 --expect-tables 4
  python verify_report.py report.docx --source-images 比例.png 惯性.png --source-dir 实验结果
退出码 0 表示全部通过，1 表示有违规项。
"""

import argparse
import hashlib
import os
import re
import sys
import zipfile

sys.dont_write_bytecode = True      # 不在 skill 目录里生成 __pycache__

from docx import Document
from docx.oxml.ns import qn

import docx_kit as kit

W = kit.W_NS
PROBLEMS = []


def problem(msg):
    PROBLEMS.append(msg)
    print('  ✗ ' + msg)


def ind_of(paragraph):
    pPr = paragraph._p.pPr
    if pPr is None:
        return {}
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        return {}
    return {k.replace(W, ''): v for k, v in ind.attrib.items()}


def para_font(paragraph):
    if not paragraph.runs:
        return None, None
    r = paragraph.runs[0]
    return r.font.name, (r.font.size.pt if r.font.size else None)


def main():
    ap = argparse.ArgumentParser(description='实验报告 DOCX 校验')
    ap.add_argument('docx')
    ap.add_argument('--pdf', help='同时校验导出的 PDF')
    ap.add_argument('--expect-figures', type=int)
    ap.add_argument('--expect-tables', type=int)
    ap.add_argument('--source-images', nargs='*', default=[],
                    help='参与比对的素材图片路径')
    ap.add_argument('--text-lint', action='store_true',
                    help='追加文本级断言：花括号上下标残留、字面转义、ASCII 引号、占位符、图表编号')
    ap.add_argument('--expect-pages', nargs=2, type=int, metavar=('MIN', 'MAX'),
                    help='期望页数区间（需同时给 --pdf）')
    args = ap.parse_args()

    doc = Document(args.docx)
    usable = kit.usable_width_cm(doc)
    print('# 校验: %s' % args.docx)
    print('  可用宽度 %.2f cm，段落 %d，表格 %d，内联图片 %d\n'
          % (usable, len(doc.paragraphs), len(doc.tables), len(doc.inline_shapes)))

    # A/B 缩进
    print('A/B. 缩进审计')
    heads = bad = bodies = 0
    for p in doc.paragraphs:
        if not p.text.strip():
            continue
        name, size = para_font(p)
        ind = ind_of(p)
        is_head = name == kit.DEFAULTS['head_cn'] and size in (12, 14, 15, 16)
        if is_head:
            heads += 1
            if ind.get('firstLine') not in ('0', None) or \
               ind.get('firstLineChars') not in ('0', None):
                bad += 1
                print('  标题缩进异常: %-28s %s' % (p.text[:28], ind))
        elif size and size >= 11 and ind.get('firstLine', '0') != '0':
            bodies += 1
    print('  标题 %d 个，缩进异常 %d 个；有首行缩进的正文段 %d 个' % (heads, bad, bodies))
    if bad:
        problem('%d 个标题仍带缩进（模板 Normal 的 firstLineChars 未清零）' % bad)

    # C 代码行宽
    print('\nC. 代码行宽')
    over = []
    for p in doc.paragraphs:
        name, size = para_font(p)
        if name != kit.DEFAULTS['code_en'] or not p.text.strip():
            continue
        size = size or 9
        cap = kit.code_capacity(usable, size, indent_cm=0.5)
        if kit.display_width(p.text) > cap:
            over.append((kit.display_width(p.text), cap, p.text[:60]))
    print('  超宽行 %d 条（容量按 0.55 em 估算）' % len(over))
    for w, cap, t in over[:5]:
        print('    %d > %d: %s' % (w, cap, t))
    if over:
        problem('%d 行代码/输出会折行' % len(over))

    # D 表格宽度
    print('\nD. 表格宽度')
    for i, t in enumerate(doc.tables, 1):
        total = sum(c.width.cm for c in t.columns if c.width)
        flag = '' if total <= usable + 0.01 else '  <-- 超宽'
        print('  表%d: %.2f cm（%d 列, %d 行）%s' % (i, total, len(t.columns), len(t.rows), flag))
        if total > usable + 0.01:
            problem('表%d 宽度 %.2f > 可用 %.2f cm' % (i, total, usable))

    # E/F 图片与图注
    print('\nE/F. 图片与图表配对')
    for i, s in enumerate(doc.inline_shapes, 1):
        print('  图%d: %.2f × %.2f cm' % (i, s.width.cm, s.height.cm))
        if s.width.cm > usable + 0.01:
            problem('图%d 宽度 %.2f > 可用 %.2f cm' % (i, s.width.cm, usable))
    fig_caps = sum(1 for p in doc.paragraphs if re.match(r'^图\s*\d', p.text.strip()))
    tbl_caps = sum(1 for p in doc.paragraphs if re.match(r'^表\s*\d', p.text.strip()))
    print('  图注 %d 个 / 内联图片 %d 张；表题 %d 个 / 表格 %d 个'
          % (fig_caps, len(doc.inline_shapes), tbl_caps, len(doc.tables)))
    if fig_caps != len(doc.inline_shapes):
        problem('图注数与图片数不一致')
    if tbl_caps != len(doc.tables):
        problem('表题数与表格数不一致')

    # G 手写留白
    print('\nG. 手写留白（带下边框的空段）')
    groups, cur, anchor, last_text = [], 0, '', ''
    for p in doc.paragraphs:
        bordered = p._p.pPr is not None and p._p.pPr.find(qn('w:pBdr')) is not None
        if bordered and not p.text.strip():
            cur += 1
            if cur == 1:
                anchor = last_text
        else:
            if cur:
                groups.append((anchor or '(文首)', cur))
            cur = 0
            if p.text.strip():
                last_text = p.text.strip()[:24]
    if cur:
        groups.append((anchor or '(文首)', cur))
    for anchor, n in groups:
        print('  %-26s 之后 %d 行' % (anchor, n))

    # H 占位符
    print('\nH. 占位符扫描')
    full = '\n'.join(p.text for p in doc.paragraphs)
    hits = [k for k in ('TODO', 'XXX', '待补充', '待填', '未填', '????') if k in full]
    print('  命中: %s' % (hits or '无'))
    if hits:
        problem('残留占位符 %s' % hits)

    # K 文本 lint（--text-lint）：这几类缺陷靠"肉眼读全文"抓太慢，改成断言
    if args.text_lint:
        print('\nK. 文本 lint')
        code_font = kit.DEFAULTS['code_en']
        body = []
        for p in doc.paragraphs:
            name = p.runs[0].font.name if p.runs else None
            if name != code_font:
                body.append(p.text)
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    body.append(cell.text)
        joined = '\n'.join(body)

        stray = re.findall(r'[\^_]\{', joined)
        print('  未渲染的花括号上下标: %d 处' % len(stray))
        if stray:
            problem('正文残留 %d 处 ^{ / _{（公式里不能嵌套花括号）' % len(stray))

        esc = re.findall(r'\\n', joined)
        print('  字面转义 \\\\n        : %d 处' % len(esc))
        if esc:
            problem('正文残留 %d 处字面 \\n' % len(esc))

        dq = joined.count('"')
        print('  ASCII 双引号         : %d 个' % dq)
        if dq:
            problem('正文含 %d 个 ASCII 双引号，中文文档请用“”' % dq)

        hits = [k for k in ('TODO', 'XXX', '待补充', '待填', '未填') if k in joined]
        nan_n = joined.count('NaN')
        print('  占位符               : %s；NaN 出现 %d 次' % (hits or '无', nan_n))
        if hits:
            problem('残留占位符 %s' % hits)

        for prefix, limit_name in (('图', 'figures'), ('表', 'tables')):
            nums = [int(m.group(1)) for m in
                    (re.match(r'^%s\s*(\d+)' % prefix, line.strip()) for line in body) if m]
            ok = nums == list(range(1, len(nums) + 1))
            print('  %s编号               : %s  %s'
                  % (prefix, nums, 'OK' if ok else '不连续'))
            if not ok:
                problem('%s编号不连续：%s' % (prefix, nums))
            over = sorted({'%s %s' % (prefix, m) for m in
                           re.findall(prefix + r'\s*(\d+)', joined) if int(m) > len(nums)})
            if over:
                problem('正文引用了不存在的图表号：%s' % ', '.join(over))

    if args.expect_pages:
        lo, hi = args.expect_pages
        print('\n  预期页数区间: %d–%d（需 --pdf 才校验）' % (lo, hi))

    # I 图片一致性
    if args.source_images:
        print('\nI. 图片一致性（md5）')
        want = {}
        for p in args.source_images:
            if os.path.isfile(p):
                want[hashlib.md5(open(p, 'rb').read()).hexdigest()] = os.path.basename(p)
        with zipfile.ZipFile(args.docx) as z:
            embedded = [n for n in z.namelist()
                        if n.startswith('word/media/') and not n.endswith('/')]
            hit = 0
            for n in embedded:
                h = hashlib.md5(z.read(n)).hexdigest()
                if h in want:
                    hit += 1
                    print('  %-18s -> %s' % (n.replace('word/media/', ''), want[h]))
        print('  命中素材 %d / %d 张嵌入图' % (hit, len(embedded)))
        if hit < len([p for p in args.source_images if os.path.isfile(p)]):
            problem('部分素材图片未进入文档或被替换')

    # J PDF
    if args.pdf:
        print('\nJ. PDF 分页')
        import zlib
        data = open(args.pdf, 'rb').read()
        if not data.startswith(b'%PDF'):
            problem('PDF 文件头异常')
        objs = {int(m.group(1)): m.group(2)
                for m in re.finditer(rb'(\d+)\s+0\s+obj(.*?)endobj', data, re.S)}
        pages = [(n, b) for n, b in objs.items() if re.search(rb'/Type\s*/Page[^s]', b)]
        blank = []
        for idx, (n, body) in enumerate(pages, 1):
            m = re.search(rb'/Contents\s+(\d+)\s+0\s+R', body)
            raw = objs.get(int(m.group(1)), b'') if m else body
            ms = re.search(rb'stream\r?\n(.*?)\r?\nendstream', raw, re.S)
            try:
                cont = zlib.decompress(ms.group(1)) if ms else b''
            except Exception:
                cont = ms.group(1) if ms else b''
            texts = len(re.findall(rb'Tj', cont)) + len(re.findall(rb'TJ', cont))
            imgs = len(re.findall(rb'/Im\d+\s+Do', cont))
            if texts <= 6 and imgs == 0:
                blank.append(idx)
        print('  页数 %d；疑似空白页 %s' % (len(pages), blank or '无'))
        if args.expect_pages:
            lo, hi = args.expect_pages
            ok = lo <= len(pages) <= hi
            print('  页数区间 %d–%d: %s' % (lo, hi, 'OK' if ok else '越界'))
            if not ok:
                problem('页数 %d 不在 %d–%d 之间' % (len(pages), lo, hi))
        if blank:
            problem('存在疑似空白页: %s' % blank)
        if len(pages) < 2:
            problem('页数异常')

    if args.expect_figures is not None and args.expect_figures != len(doc.inline_shapes):
        problem('图片数 %d ≠ 预期 %d' % (len(doc.inline_shapes), args.expect_figures))
    if args.expect_tables is not None and args.expect_tables != len(doc.tables):
        problem('表格数 %d ≠ 预期 %d' % (len(doc.tables), args.expect_tables))

    print('\n%s' % ('=' * 60))
    if PROBLEMS:
        print('结论: 未通过，共 %d 项问题' % len(PROBLEMS))
        for p in PROBLEMS:
            print('  - %s' % p)
        return 1
    print('结论: 结构与版面检查通过（视觉外观仍需人工确认）')
    return 0


if __name__ == '__main__':
    sys.exit(main())
