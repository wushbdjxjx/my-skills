# -*- coding: utf-8 -*-
"""实验素材盘点 / 反查工具（只读，不改动任何实验文件）。

子命令
------
  materials <实验目录>          盘点目录结构，按类型分组并给出建议
  doc <file.doc>               旧版 .doc 一步读文本：soffice / Word COM / 兜底抽取（三选一，会明说）
  docx <file.docx>             导出段落、表格文本与内嵌图片清单（指导书/模板都用它）
  matlab <实验目录|文件...>      列出 .m 文件内容与每行显示宽度（预判排版是否折行）
  slx <file.slx|目录>          解析 Simulink 模型：模块、传递函数参数、StopTime、示波器量程
  images <图片...>              像素统计：判断是曲线图还是示波器截图、曲线走向、终值像素位置
  pdf <file.pdf>               逐页统计文本量与图片绘制次数（查空白页、封面是否独占首屏）

用法示例
--------
  python inspect_materials.py materials "D:/实验一"
  python inspect_materials.py doc "D:/实验一/实验指导书/实验一 xxx.doc"
  python inspect_materials.py matlab "D:/实验一" --max-width 80
  python inspect_materials.py slx "D:/实验一/R6_A.slx"
  python inspect_materials.py images "D:/实验一/实验结果"/*.jpg
  python inspect_materials.py pdf report.pdf
"""

import argparse
import glob
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile

DOC_EXT = {'.doc', '.docx', '.pdf'}
CODE_EXT = {'.m', '.mlx', '.slx', '.mdl', '.py', '.c', '.cpp'}
IMG_EXT = {'.jpg', '.jpeg', '.png', '.bmp', '.gif', '.webp'}
DATA_EXT = {'.xlsx', '.xls', '.csv', '.mat', '.txt', '.dat'}


def dwidth(text):
    return sum(2 if unicodedata.east_asian_width(c) in 'WF' else 1 for c in text)


# --------------------------------------------------------------------------- #
# materials
# --------------------------------------------------------------------------- #
def cmd_materials(args):
    root = args.target
    if not os.path.isdir(root):
        sys.exit('不是目录: %s' % root)
    groups = {'文档/指导书': [], '源代码/模型': [], '图片/结果': [], '数据': [], '其他': []}
    total = 0
    for dirpath, dirnames, filenames in os.walk(root):
        for name in sorted(filenames):
            if name.startswith('~$'):
                continue
            path = os.path.join(dirpath, name)
            rel = os.path.relpath(path, root)
            ext = os.path.splitext(name)[1].lower()
            size = os.path.getsize(path)
            total += size
            item = (rel, size, ext)
            if ext in DOC_EXT:
                groups['文档/指导书'].append(item)
            elif ext in CODE_EXT:
                groups['源代码/模型'].append(item)
            elif ext in IMG_EXT:
                groups['图片/结果'].append(item)
            elif ext in DATA_EXT:
                groups['数据'].append(item)
            else:
                groups['其他'].append(item)

    print('# 素材盘点: %s' % root)
    print('共 %d 个文件, %.1f KB\n' % (sum(len(v) for v in groups.values()), total / 1024))
    for title, items in groups.items():
        if not items:
            continue
        print('## %s' % title)
        for rel, size, ext in items:
            print('  %-52s %8s  %s' % (rel, '%d B' % size, ext))
        print()

    print('## 建议动作')
    docx_docs = [i for i in groups['文档/指导书'] if i[2] == '.doc']
    if docx_docs:
        print('  · .doc 旧格式 python-docx 读不了：先用 office_convert(format="docx") 转成 docx，')
        print('    把转出的文件复制进工作目录后再用 `docx` 子命令导出正文。')
    if groups['源代码/模型']:
        print('  · 先读 .m 把“代码”映射到“任务”，用 `matlab` 子命令看行宽；')
        print('    .slx 用 `slx` 子命令取传递函数/极点/仿真时间，别靠猜。')
    if groups['图片/结果']:
        print('  · 图片内容无法目视时，用 `images` 子命令做像素反推（曲线走向 / 终值 / 图例数量）。')
    print('  · 工作目录建在当前 workspace 的独立子目录里，不要往实验目录写中间文件。')


# --------------------------------------------------------------------------- #
# docx
# --------------------------------------------------------------------------- #
def cmd_docx(args):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    path = args.target
    doc = Document(path)

    print('# %s' % path)
    for i, s in enumerate(doc.sections):
        print('第%d节: %.2f×%.2f cm, 边距 左%.2f 右%.2f 上%.2f 下%.2f, 可用宽 %.2f cm' % (
            i + 1, s.page_width.cm, s.page_height.cm, s.left_margin.cm,
            s.right_margin.cm, s.top_margin.cm, s.bottom_margin.cm,
            s.page_width.cm - s.left_margin.cm - s.right_margin.cm))

    with zipfile.ZipFile(path) as z:
        media = [(n, z.getinfo(n).file_size) for n in z.namelist()
                 if n.startswith('word/media/') and not n.endswith('/')]
    if media:
        print('\n内嵌图片:')
        for n, size in media:
            print('  %-28s %8d B' % (n.replace('word/media/', ''), size))
        print('  （图片常是公式截图：正文里看不到公式时，来这里找）')

    print('\n正文（段落/表格按出现顺序）:')
    body = doc.element.body
    idx = 0
    for child in body.iterchildren():
        if child.tag == qn('w:p'):
            p = Paragraph(child, doc)
            text = p.text
            has_img = child.find('.//' + qn('w:drawing')) is not None
            has_obj = child.find('.//' + qn('w:object')) is not None
            style = p.style.name if p.style is not None else ''
            marker = ''
            if has_img:
                marker += '[图]'
            if has_obj:
                marker += '[嵌入对象]'
            if text.strip() or marker:
                print('[P%-3d][%s]%s %s' % (idx, style, marker, text))
        elif child.tag == qn('w:tbl'):
            t = Table(child, doc)
            print('[TABLE%d] %d行×%d列' % (idx, len(t.rows), len(t.columns)))
            for row in t.rows:
                print('   | ' + ' || '.join(c.text.replace('\n', ' / ') for c in row.cells))
        idx += 1


# --------------------------------------------------------------------------- #
# matlab
# --------------------------------------------------------------------------- #
def cmd_matlab(args):
    targets = args.target
    files = []
    for t in targets:
        if os.path.isdir(t):
            files += sorted(glob.glob(os.path.join(t, '*.m')))
        else:
            files.append(t)
    if not files:
        sys.exit('没有找到 .m 文件')
    threshold = args.max_width
    for path in files:
        text = io.open(path, encoding='utf-8-sig', errors='replace').read()
        lines = text.splitlines()
        widths = [dwidth(l) for l in lines]
        over = [(i + 1, widths[i], lines[i]) for i in range(len(lines))
                if widths[i] > threshold]
        print('=' * 70)
        print('%s  (%d 行, 最宽 %d 显示单位)' % (path, len(lines), max(widths) if widths else 0))
        if over:
            print('  ! 超宽行 %d 条（>%d，报告里会折行）：' % (len(over), threshold))
            for ln, w, text_line in over[:10]:
                print('    行%-3d w=%-3d %s' % (ln, w, text_line[:90]))
        print('-' * 70)
        for i, line in enumerate(lines, 1):
            print('%3d | %s' % (i, line))


# --------------------------------------------------------------------------- #
# slx
# --------------------------------------------------------------------------- #
KEY_PARAMS = ('Numerator', 'Denominator', 'Zeros', 'Poles', 'Gain', 'Time',
              'Before', 'After', 'InitialValue', 'FinalValue', 'SampleTime',
              'Amplitude')


def cmd_slx(args):
    files = []
    for t in args.target if isinstance(args.target, list) else [args.target]:
        if os.path.isdir(t):
            files += sorted(glob.glob(os.path.join(t, '*.slx')))
        else:
            files.append(t)
    for path in files:
        print('=' * 70)
        print(path)
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            root = [n for n in names if n.endswith('system_root.xml')]
            for member in root:
                xml = z.read(member).decode('utf-8', 'replace')
                blocks = re.findall(r'<Block BlockType="([^"]+)" Name="([^"]+)"', xml)
                print('  模块: %s' % ', '.join('%s(%s)' % (b[1], b[0]) for b in blocks))
                for m in re.finditer(r'<Block BlockType="([^"]+)".*?</Block>', xml, re.S):
                    chunk = m.group(0)
                    name = re.search(r'Name="([^"]+)"', chunk).group(1)
                    params = [(k, v) for k, v in re.findall(
                        r'<P Name="([^"]+)">([^<]*)</P>', chunk) if k in KEY_PARAMS]
                    if params:
                        print('    %-14s %s' % (name, ', '.join('%s=%s' % p for p in params)))
                    for key in ('MinYLimReal', 'MaxYLimReal'):
                        v = re.search(r'&apos;%s&apos;,&apos;([-0-9.eE+]+)&apos;' % key, chunk)
                        if v:
                            print('    %-14s %s = %s' % (name, key, v.group(1)))
            cfg = [n for n in names if re.match(r'simulink/configSet\d+\.xml', n)]
            for member in cfg[:1]:
                xml = z.read(member).decode('utf-8', 'replace')
                for key in ('StartTime', 'StopTime', 'Solver', 'MaxStep'):
                    m = re.search(r'<P Name="%s">([^<]*)</P>' % key, xml)
                    if m:
                        print('  %s = %s' % (key, m.group(1)))
            thumb = [n for n in names if n.startswith('metadata/thumbnail')]
            if thumb:
                print('  （metadata/thumbnail.png 一般是 Simulink 默认图标，不能当模型图用；')
                print('   模型图用 matlab -batch "load_system(\'X\'); '
                      'print(\'-sX\',\'-dpng\',\'-r300\',\'out.png\')" 生成）')


# --------------------------------------------------------------------------- #
# images
# --------------------------------------------------------------------------- #
def _img_stats(path):
    from PIL import Image
    import numpy as np
    im = Image.open(path).convert('RGB')
    a = np.asarray(im).astype(int)
    b = a.mean(axis=2)
    mx, mn = a.max(axis=2), a.min(axis=2)
    return {
        'size': im.size,
        'white': float((b > 240).mean()),
        'black': float((b < 45).mean()),
        'colored': float(((mx - mn) > 55).mean()),
        'array': a,
    }


def cmd_images(args):
    import numpy as np
    for path in args.target:
        st = _img_stats(path)
        w, h = st['size']
        print('=' * 70)
        print('%s  %d×%d' % (os.path.basename(path), w, h))
        print('  近白 %.1f%%  近黑 %.1f%%  彩色像素 %.2f%%' % (
            st['white'] * 100, st['black'] * 100, st['colored'] * 100))
        if st['white'] > 0.7:
            print('  判定: 白底图窗截图（MATLAB figure / 文档截图）')
        elif st['black'] > 0.5:
            print('  判定: 深色示波器或暗色主题截图（Scope/Figure 黑底）')
        else:
            print('  判定: 普通截图/照片')
        a = st['array']
        mx, mn = a.max(axis=2), a.min(axis=2)
        mask = ((mx - mn) > 45) & (a.mean(axis=2) > 80)
        if st['black'] > 0.5:      # 只保留坐标区，去掉工具栏
            mask[:int(h * 0.12), :] = False
            mask[int(h * 0.96):, :] = False
        cols = []
        for x in range(w):
            ys = np.nonzero(mask[:, x])[0]
            if len(ys):
                cols.append((x, float(ys.mean())))
        if len(cols) < 20:
            print('  （未识别到连续曲线，可能是纯文字截图）')
            continue
        xs = np.array([c[0] for c in cols])
        ys = np.array([c[1] for c in cols])
        print('  曲线横向范围 x∈[%d, %d]；起始行 %.0f → 结束行 %.0f（行号越小越高）'
              % (xs.min(), xs.max(), ys[:5].mean(), ys[-5:].mean()))
        # 每列的“曲线段数”：1 段=单条曲线，≥2 段=多条曲线同图
        runs = []
        for x in range(w):
            col = mask[:, x].astype(np.int8)
            if not col.any():
                continue
            d = np.diff(np.concatenate(([0], col, [0])))
            runs.append(int((d == 1).sum()))
        n_curves = int(np.median(runs)) if runs else 1
        k = max(3, len(ys) // 20)
        sm = np.convolve(ys, np.ones(k) / k, mode='same')
        lo, hi = int(len(sm) * 0.05), int(len(sm) * 0.95)
        peak = int(np.argmin(sm[lo:hi]) + lo)
        start = ys[:max(3, len(ys) // 20)].mean()
        end = float(np.median(ys[-max(3, len(ys) // 10):]))
        travel = abs(end - start)
        if n_curves >= 2:
            print('  同图曲线数（按列统计）≈ %d：按列均值判定形态不可靠，' % n_curves)
            print('          需要结论时请按 Y 位置把每列分段后再逐条追踪。')
        elif travel < 0.05 * h:
            print('  形态: 近似水平线（比例环节 / 常值输出），垂直行程仅 %.0f 行' % travel)
        else:
            over = (end - sm[peak]) / travel
            print('  形态: 垂直行程 %.0f 行，最高点（x≈%d）相对终值 %.0f%% → %s'
                  % (travel, xs[peak], over * 100,
                     '有超调/振荡' if over > 0.08 else '单调上升，无超调'))
        print('  提示: 深色示波器截图可用 slx 里的 MinYLimReal/MaxYLimReal 与曲线行号换算终值，')
        print('        例如 v = ymax - (row - top)/(bottom - top) * (ymax - ymin)。')


# --------------------------------------------------------------------------- #
# doc（旧版 .doc 一步读到文本）
# --------------------------------------------------------------------------- #
SOFFICE_CANDIDATES = (
    r'C:/Program Files/LibreOffice/program/soffice.exe',
    r'C:/Program Files (x86)/LibreOffice/program/soffice.exe',
)

# 兜底抽取时要丢掉的 OLE 流名与样式名——它们是包结构字符串，不是正文
DOC_NOISE = {
    'Root Entry', 'WordDocument', 'Data', '1Table', 'SummaryInformation',
    'DocumentSummaryInformation', 'CompObj', 'ObjectPool', 'Times New Roman',
    'Symbol', 'Arial', 'MS Mincho', 'Table Normal', 'Default Paragraph Font',
    'Microsoft Word', 'Unknown', 'Calibri', 'Cambria',
}


def _find_soffice():
    exe = shutil.which('soffice') or shutil.which('soffice.exe')
    if exe:
        return exe
    for cand in SOFFICE_CANDIDATES:
        if os.path.isfile(cand):
            return cand
    return None


def _doc_via_soffice(path, workdir):
    soffice = _find_soffice()
    if not soffice:
        return None
    try:
        subprocess.run([soffice, '--headless', '--convert-to', 'docx',
                        '--outdir', workdir, path],
                       capture_output=True, timeout=180)
    except Exception as exc:
        print('  LibreOffice 转换失败: %s' % exc)
        return None
    stem = os.path.splitext(os.path.basename(path))[0]
    out = os.path.join(workdir, stem + '.docx')
    return out if os.path.isfile(out) else None


def _doc_via_com(path, workdir):
    try:
        import win32com.client as win32
    except Exception:
        return None
    stem = os.path.splitext(os.path.basename(path))[0]
    out = os.path.join(workdir, stem + '.docx')
    try:
        word = win32.Dispatch('Word.Application')
        word.Visible = False
        doc = word.Documents.Open(os.path.abspath(path), ReadOnly=True)
        doc.SaveAs2(os.path.abspath(out), FileFormat=16)
        doc.Close(False)
        word.Quit()
    except Exception as exc:
        print('  Word COM 转换失败: %s' % exc)
        return None
    return out if os.path.isfile(out) else None


def _doc_heuristic(path, limit):
    """没有 soffice / Word COM 时的兜底：UTF-16LE 抽取 + 噪声过滤 + 去重。"""
    data = open(path, 'rb').read()
    text = data.decode('utf-16-le', errors='ignore')
    runs = re.findall(r'[\u4e00-\u9fffA-Za-z0-9 '
                      r'\u3000-\u303f\uff00-\uffef'
                      r'\u2018\u2019\u201c\u201d,.:;!?/()\-+_=%]{4,}', text)
    noise = {n.lower() for n in DOC_NOISE}
    clean, seen = [], set()
    for run in runs:
        s = run.strip()
        if len(s) < 4 or s in seen:
            continue
        if s.lower() in noise:
            continue
        has_cjk = any('\u4e00' <= c <= '\u9fff' for c in s)
        if not has_cjk and not re.search(r'[A-Za-z]{4}', s):
            continue
        seen.add(s)
        clean.append(s)
    return clean[:limit]


def cmd_doc(args):
    path = args.target
    if not os.path.isfile(path):
        sys.exit('找不到文件: %s' % path)
    workdir = tempfile.mkdtemp(prefix='wudoc_')
    print('# 旧版 .doc: %s' % os.path.basename(path))

    converted = None
    if _find_soffice():
        print('[路径 1] LibreOffice headless 转换')
        converted = _doc_via_soffice(path, workdir)
    if not converted:
        print('[路径 2] Word COM 转换')
        converted = _doc_via_com(path, workdir)
    if converted:
        print('[完成] 已转出 %s，下面按 docx 解析\n' % converted)
        args.target = converted
        cmd_docx(args)
        return

    print('[路径 3] 本机既无 LibreOffice 也无 Word COM，转不了 docx。')
    print('  正式路径：office_convert(input=%r, format="docx")，' % path)
    print('           再把产物交给本脚本的 docx 子命令。')
    print('  下面是兜底抽取，可能有噪声，只用来快速定位章节，别据此下结论：\n')
    for i, run in enumerate(_doc_heuristic(path, args.limit)):
        print('%3d | %s' % (i, run))


# --------------------------------------------------------------------------- #
# pdf
# --------------------------------------------------------------------------- #
def cmd_pdf(args):
    import zlib
    path = args.target
    data = open(path, 'rb').read()
    if not data.startswith(b'%PDF'):
        sys.exit('不是 PDF 文件')
    objs = {int(m.group(1)): m.group(2)
            for m in re.finditer(rb'(\d+)\s+0\s+obj(.*?)endobj', data, re.S)}
    pages = [(n, b) for n, b in objs.items() if re.search(rb'/Type\s*/Page[^s]', b)]
    print('页数: %d  （对象 %d 个）' % (len(pages), len(objs)))
    for idx, (n, body) in enumerate(pages):
        m = re.search(rb'/Contents\s+(\d+)\s+0\s+R', body)
        raw = objs.get(int(m.group(1)), b'') if m else body
        ms = re.search(rb'stream\r?\n(.*?)\r?\nendstream', raw, re.S)
        try:
            cont = zlib.decompress(ms.group(1)) if ms else b''
        except Exception:
            cont = ms.group(1) if ms else b''
        texts = len(re.findall(rb'Tj', cont)) + len(re.findall(rb'TJ', cont))
        imgs = len(re.findall(rb'/Im\d+\s+Do', cont))
        flag = ''
        if texts <= 6 and imgs == 0:
            flag = '  <-- 疑似空白页'
        print('  p%-3d 文本块 %-4d 图片 %-2d%s' % (idx + 1, texts, imgs, flag))
    print('\n判读: 第 1 页文本块很少且有 2 张图 → 封面独占首页；')
    print('      正文从 p2 开始、末页不该是“疑似空白页”。')


def main():
    ap = argparse.ArgumentParser(description='实验素材盘点/反查工具')
    sub = ap.add_subparsers(dest='cmd', required=True)

    p = sub.add_parser('materials', help='盘点实验目录')
    p.add_argument('target')
    p.set_defaults(func=cmd_materials)

    p = sub.add_parser('doc', help='旧版 .doc 一步读文本（soffice/COM/兜底）')
    p.add_argument('target')
    p.add_argument('--limit', type=int, default=400,
                   help='兜底抽取最多输出多少段（默认 400）')
    p.set_defaults(func=cmd_doc)

    p = sub.add_parser('docx', help='导出 docx 段落/表格/图片')
    p.add_argument('target')
    p.set_defaults(func=cmd_docx)

    p = sub.add_parser('matlab', help='导出 .m 内容与行宽')
    p.add_argument('target', nargs='+')
    p.add_argument('--max-width', type=int, default=80,
                   help='超过多少显示单位算超宽（默认 80）')
    p.set_defaults(func=cmd_matlab)

    p = sub.add_parser('slx', help='解析 Simulink 模型参数')
    p.add_argument('target', nargs='+')
    p.set_defaults(func=cmd_slx)

    p = sub.add_parser('images', help='图片像素统计与曲线反推')
    p.add_argument('target', nargs='+')
    p.set_defaults(func=cmd_images)

    p = sub.add_parser('pdf', help='PDF 逐页统计')
    p.add_argument('target')
    p.set_defaults(func=cmd_pdf)

    args = ap.parse_args()
    args.func(args)


if __name__ == '__main__':
    main()
