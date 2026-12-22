# -*- coding: utf-8 -*-
"""一条命令串起"构建 → lint → 文本校验 →（可选）PDF 校验"。

以前是手动串四步：跑 build、转 PDF、跑 verify、再自己读全文找问题；
任何一步的报错都要靠人眼兜住。现在失败即停，并直接告诉你下一步改哪里。

用法
----
  python build_once.py --build exp_work/build_report.py
  python build_once.py --build exp_work/build_report.py --pdf exp_work/tmp/report.pdf
  python build_once.py --build example_build.py --doc tmp/demo.docx --expect-figures 0
"""

import argparse
import os
import subprocess
import sys

sys.dont_write_bytecode = True

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import docx_kit as kit

SAVED_KEYS = ('已保存', 'saved:', 'saved')


def _run(argv, cwd=None):
    proc = subprocess.run(argv, capture_output=True, cwd=cwd)
    out = ''
    for enc in ('utf-8', 'gbk'):
        try:
            out = (proc.stdout or b'').decode(enc) + (proc.stderr or b'').decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        out = (proc.stdout or b'').decode('utf-8', 'replace')
    return proc.returncode, out


def _docx_from_output(text):
    for line in text.splitlines():
        low = line.lower()
        if any(k in line or k in low for k in SAVED_KEYS):
            for sep in ('：', ':'):
                if sep in line:
                    cand = line.split(sep, 1)[1].strip()
                    if cand.lower().endswith('.docx') and os.path.isfile(cand):
                        return cand
    return None


def main():
    ap = argparse.ArgumentParser(description='一条命令跑完成稿构建与校验')
    ap.add_argument('--build', required=True, help='构建脚本，如 exp_work/build_report.py')
    ap.add_argument('--doc', help='产物 docx（默认从构建脚本输出里解析）')
    ap.add_argument('--pdf', help='已导出的 PDF（给了才做分页校验）')
    ap.add_argument('--expect-figures', type=int)
    ap.add_argument('--expect-tables', type=int)
    ap.add_argument('--expect-pages', nargs=2, type=int, metavar=('MIN', 'MAX'))
    ap.add_argument('--source-images', nargs='*', default=[])
    ap.add_argument('--build-arg', action='append', default=[], help='透传给构建脚本的参数')
    ap.add_argument('--skip-lint', action='store_true')
    args = ap.parse_args()

    py = sys.executable

    print('[1/4] 构建: %s' % args.build)
    rc, out = _run([py, '-X', 'utf8', args.build] + args.build_arg)
    print(out.rstrip())
    if rc != 0:
        print('\n结论: 构建失败（退出码 %d）。先修构建脚本，再重跑本命令。' % rc)
        return 1

    doc = args.doc or _docx_from_output(out)
    if not doc or not os.path.isfile(doc):
        print('\n结论: 没找到产物 docx。用 --doc 显式指定。')
        return 1
    print('\n  产物: %s (%d B)' % (doc, os.path.getsize(doc)))

    print('[2/4] lint: %s' % ('跳过' if args.skip_lint else '构建期确定性自检'))
    if not args.skip_lint:
        problems = kit.lint_docx(doc, strict=False)
        if problems:
            for p in problems:
                print('  - ' + p)
            print('\n结论: lint 报 %d 处问题。改构建脚本后重跑本命令（不要在成品 docx 上手改）。'
                  % len(problems))
            return 1
        print('  0 处问题')

    print('[3/4] 文本与版面校验')
    argv = [py, '-X', 'utf8', os.path.join(HERE, 'verify_report.py'), doc, '--text-lint']
    if args.pdf:
        argv += ['--pdf', args.pdf]
    if args.expect_figures is not None:
        argv += ['--expect-figures', str(args.expect_figures)]
    if args.expect_tables is not None:
        argv += ['--expect-tables', str(args.expect_tables)]
    if args.expect_pages:
        argv += ['--expect-pages', str(args.expect_pages[0]), str(args.expect_pages[1])]
    if args.source_images:
        argv += ['--source-images'] + args.source_images
    rc, out = _run(argv)
    print(out.rstrip())
    if rc != 0:
        print('\n结论: 校验未通过。按上面每条 ✗ 回去改构建脚本。')
        return 1

    print('\n[4/4] 完成')
    if not args.pdf:
        print('  还没校验分页：用 office_convert(input=docx, format="pdf") 导出后，')
        print('  重跑本命令并加 --pdf <该 pdf> --expect-pages MIN MAX。')
    return 0


if __name__ == '__main__':
    sys.exit(main())
