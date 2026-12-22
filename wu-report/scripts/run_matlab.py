# -*- coding: utf-8 -*-
"""一次 MATLAB 启动跑完全部实验脚本 + 可选补充计算，输出按 UTF-8 落盘。

为什么要绕这一圈：学生脚本常用 `clear; clc;` 开头。若在同一个 workspace 里循环
`evalc`，`clear` 会把循环变量一起清掉，后面的脚本全部失败（2026-12 实际踩过）。
解法是把每个脚本放进独立的函数栈（local_capture），`clear` 只清那一帧。

用法
----
  python run_matlab.py --dir "D:/实验二" --out exp_work/out --all
  python run_matlab.py --dir "D:/实验二" --out out --scripts N1,N2_R1,N4
  python run_matlab.py --dir "D:/实验二" --out out --all --extra exp_work/supp.m
"""

import argparse
import glob
import os
import shutil
import subprocess
import sys
import tempfile
import time

sys.dont_write_bytecode = True

MATLAB_CANDIDATES = (
    r'D:/MATLAB/matlab/bin/matlab.exe',
    r'C:/Program Files/MATLAB/R2024b/bin/matlab.exe',
    r'C:/Program Files/MATLAB/R2023b/bin/matlab.exe',
)

DRIVER = '''function run_all_driver(outdir, names, extra)
% 由 run_matlab.py 生成；每个脚本在独立函数栈里跑，避免 clear 清掉循环变量。
names = names(:)';
ok = 0;
for k = 1:numel(names)
    s = local_capture(names{k});
    fid = fopen(fullfile(outdir, [names{k} '.txt']), 'w', 'n', 'UTF-8');
    if fid < 0
        fprintf('WU_FAIL %s\\n', names{k});
        continue;
    end
    fwrite(fid, s);
    fclose(fid);
    ok = ok + 1;
    close all;
end
if ~isempty(extra)
    local_capture(extra);
end
fprintf('WU_DONE %d/%d\\n', ok, numel(names));
end

function s = local_capture(name)
% run 接受变量名；用变量传递可以彻底避开引号转义
s = evalc('run(name)');
end
'''


def find_matlab(explicit=None):
    if explicit:
        return explicit if os.path.isfile(explicit) else None
    exe = shutil.which('matlab') or shutil.which('matlab.exe')
    if exe:
        return exe
    for cand in MATLAB_CANDIDATES:
        if os.path.isfile(cand):
            return cand
    return None


def _decode(raw):
    for enc in ('gbk', 'utf-8'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode('gbk', errors='replace')


def _posix(path):
    return os.path.abspath(path).replace('\\', '/')


def main():
    ap = argparse.ArgumentParser(description='一次 MATLAB 启动跑完全部 .m 脚本')
    ap.add_argument('--dir', required=True, help='实验目录（脚本所在处）')
    ap.add_argument('--out', required=True, help='输出目录，每个脚本一个 <名字>.txt')
    group = ap.add_mutually_exclusive_group(required=True)
    group.add_argument('--all', action='store_true', help='跑目录下全部 .m')
    group.add_argument('--scripts', help='逗号分隔的脚本名（不含 .m）')
    ap.add_argument('--extra', help='补充计算脚本（如 supp.m），跑完脚本后再跑一次')
    ap.add_argument('--matlab', help='matlab 可执行文件路径（默认自动探测）')
    args = ap.parse_args()

    expdir = os.path.abspath(args.dir)
    outdir = os.path.abspath(args.out)
    if not os.path.isdir(expdir):
        sys.exit('实验目录不存在: %s' % expdir)
    os.makedirs(outdir, exist_ok=True)

    exe = find_matlab(args.matlab)
    if not exe:
        sys.exit('找不到 matlab 可执行文件，请用 --matlab 指定')

    if args.all:
        names = sorted(os.path.splitext(os.path.basename(p))[0]
                       for p in glob.glob(os.path.join(expdir, '*.m'))
                       if not os.path.basename(p).startswith('~$'))
    else:
        names = [n.strip() for n in args.scripts.split(',') if n.strip()]
    if not names:
        sys.exit('没有可运行的脚本')

    tmpdir = tempfile.mkdtemp(prefix='wumatlab_')
    with open(os.path.join(tmpdir, 'run_all_driver.m'), 'w', encoding='utf-8') as f:
        f.write(DRIVER)

    extra = _posix(args.extra) if args.extra else ''
    cell = ','.join("'%s'" % n for n in names)
    code = ("cd('%s'); addpath('%s'); run_all_driver('%s', {%s}, '%s');"
            % (_posix(expdir), _posix(tmpdir), _posix(outdir), cell, extra))

    print('# run_matlab: %s" %s' % (exe, args.dir))
    print('  脚本 %d 个: %s' % (len(names), ', '.join(names)))
    t0 = time.time()
    proc = subprocess.run([exe, '-batch', code], capture_output=True)
    elapsed = time.time() - t0
    out = _decode(proc.stdout or b'') + _decode(proc.stderr or b'')
    for line in out.splitlines():
        if line.strip():
            print('  | ' + line.strip()[:120])

    done = 'WU_DONE' in out
    missing = [n for n in names if not os.path.isfile(os.path.join(outdir, n + '.txt'))]
    print('\n  耗时 %.1f s；WU_DONE=%s；缺失 %d 个' % (elapsed, done, len(missing)))
    for n in names:
        p = os.path.join(outdir, n + '.txt')
        if os.path.isfile(p):
            print('  %-12s %6d B' % (n, os.path.getsize(p)))
    if missing:
        print('  缺失: %s' % ', '.join(missing))
    if proc.returncode != 0 or missing or not done:
        print('  结论: 失败（MATLAB 退出码 %d）' % proc.returncode)
        return 1
    print('  结论: 全部脚本跑完（一次启动，%.1f s）' % elapsed)
    return 0


if __name__ == '__main__':
    sys.exit(main())
