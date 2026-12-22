# -*- coding: utf-8 -*-
"""执行 P0-EXEC.yml 的每条 run：核对退出码与 expect 片段，回写 result 与 summary。

两条硬规矩（都是踩过坑才写下的）：
  1. 不用 shell —— Windows 上 `shell=True` 走的是 cmd.exe，`grep`/`ls`/MSYS 风格的
     `/c/...` python 路径全部失效；这里用 shlex 切分后直接 CreateProcess。
  2. 命令里的路径一律写 `C:/...`（不是 `/c/...`），中文路径不加引号也不会有空格问题。

无 PyYAML 依赖，按固定格式解析：`  - id: Cx` 起头，随后 `    key: value`。
默认保留已有 measured（人工整理过的实测记录），只回写 result 与 summary；
只有加了 --overwrite-measured 才用命令输出重写。

用法
----
  python p0_runner.py --yml exp_work/P0-EXEC.yml
  python p0_runner.py --yml exp_work/P0-EXEC.yml --write --cwd <workspace>
"""

import argparse
import os
import re
import shlex
import subprocess
import sys

sys.dont_write_bytecode = True

ORDER = ('id', 'assert', 'run', 'expect', 'measured', 'result', 'source')


def unquote(val):
    if len(val) >= 2 and val[0] == val[-1] and val[0] in ("'", '"'):
        inner = val[1:-1]
        if val[0] == "'":
            inner = inner.replace("''", "'")
        return inner
    return val


def parse(text):
    checks, cur = [], None
    for line in text.splitlines():
        if not line.strip() or line.strip().startswith('#'):
            continue
        if re.match(r'^(version|summary|checks):', line.strip()):
            continue
        m = re.match(r'^\s*-\s+id:\s*(.+)$', line)
        if m:
            cur = {'id': unquote(m.group(1).strip())}
            checks.append(cur)
            continue
        m = re.match(r'^\s+([a-z_]+):\s*(.*)$', line)
        if m and cur is not None:
            cur[m.group(1)] = unquote(m.group(2))
    return checks


def dump(checks, passed, header):
    total = len(checks)
    out = ['version: 1',
           'summary: { total: %d, passed: %d, failed: %d }' % (total, passed, total - passed),
           'checks:']
    for c in checks:
        out.append('  - id: %s' % c['id'])
        for key in ORDER[1:]:
            if key not in c:
                continue
            out.append("    %s: '%s'" % (key, c[key].replace("'", "''")))
    return '\n'.join(out) + '\n'


def main():
    ap = argparse.ArgumentParser(description='跑 P0-EXEC.yml 并把结果回写')
    ap.add_argument('--yml', required=True)
    ap.add_argument('--cwd', help='执行工作目录（默认 yml 所在目录的上一级）')
    ap.add_argument('--write', action='store_true', help='把 result/summary 写回 yml')
    ap.add_argument('--overwrite-measured', action='store_true',
                    help='用命令输出的末行覆盖 measured（默认保留人工整理的实测）')
    args = ap.parse_args()

    path = os.path.abspath(args.yml)
    cwd = os.path.abspath(args.cwd or os.path.dirname(os.path.dirname(path)))
    checks = parse(open(path, encoding='utf-8').read())
    print('# 执行 P0 共 %d 条  yml=%s  cwd=%s\n' % (len(checks), path, cwd))

    passed = 0
    for c in checks:
        try:
            argv = shlex.split(c['run'])
        except ValueError as exc:
            c['result'] = 'fail'
            print('FAIL  %-4s 命令无法切分: %s' % (c['id'], exc))
            continue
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

        token = c.get('expect', '').strip()
        hit = (token in out) if token and token != 'exit0' else True
        ok = proc.returncode == 0 and hit
        c['result'] = 'pass' if ok else 'fail'
        if ok:
            passed += 1
        first = next((l.strip() for l in out.splitlines() if l.strip()), '')
        print('%s  %-4s exit=%d  expect=%s  %s'
              % ('PASS' if ok else 'FAIL', c['id'], proc.returncode, hit, first[:70]))
        if not hit:
            print('        期望片段缺失: %r' % token)
            print('        输出末尾: %s' % out.strip()[-300:])
        if args.overwrite_measured:
            tail = next((l.strip() for l in reversed(out.splitlines()) if l.strip()), '')
            c['measured'] = ('exit=%d；%s' % (proc.returncode, tail))[:200]

    print('\n%s' % ('=' * 66))
    print('汇总: total=%d passed=%d failed=%d' % (len(checks), passed, len(checks) - passed))
    if args.write:
        open(path, 'w', encoding='utf-8', newline='\n').write(
            dump(checks, passed, os.path.basename(path)))
        print('已回写 %s' % path)
    return 0 if passed == len(checks) else 1


if __name__ == '__main__':
    sys.exit(main())
