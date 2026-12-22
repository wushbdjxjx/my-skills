# -*- coding: utf-8 -*-
"""docx_kit 的最小可运行示例：封面改写 + 两页正文 + 校验。

跑法（把路径换成自己的素材）：
    python example_build.py --template 报告封面.docx --out demo.docx
    python verify_report.py demo.docx

真实项目里这个文件会被写成 build_report.py，内容按任务逐段追加；
关键是：正文一律走 ReportBuilder 的方法，不要手工 add_paragraph 后忘了设缩进。
"""

import argparse
import os
import sys

sys.dont_write_bytecode = True      # 不在 skill 目录里生成 __pycache__

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from docx.enum.text import WD_ALIGN_PARAGRAPH

from docx_kit import ReportBuilder


def build(template, out):
    rb = ReportBuilder(template=template)

    # ---------- 封面：只换文字，不动版式 ----------
    if template:
        rb.set_cover_title('自动控制原理实验报告', needle='传感器原理与应用实验')
        # 第二行标题（如“预习报告”）置空但保留行高
        p = rb.cover_paragraph('预习报告')
        if p is not None:
            rb.clear_runs(p)
        rb.fill_cover_field('学生姓名', '张三')
        rb.fill_cover_field('学号', '2023000000')
        rb.fill_cover_field('学院名称', '某某学院')
        rb.fill_cover_field('专业班级', '某某专业2301班')
        rb.drop_trailing_empty_heading()
        rb.compress_section_break_paragraphs()

    # ---------- 正文 ----------
    p = rb.para(space_after=14, align=WD_ALIGN_PARAGRAPH.CENTER)
    rb.rich(p, '实验一　MATLAB 中控制系统模型的建立与仿真', size=16,
            cn='黑体', en='黑体')

    rb.h1('一、实验目的')
    rb.body('（1）熟悉 tf( )、tfdata( )、zpk( )、tf2zp( ) 等函数，掌握由传递函数建立系统模型的方法。')
    rb.body('（2）能够使用 Simulink 建立模型并仿真，正确设置仿真时间、观测输出波形。')

    rb.h1('三、实验原理')
    rb.h2('3.1　传递函数模型')
    rb.body('线性定常系统的传递函数定义为零初始条件下输出量与输入量的拉普拉斯变换之比：')
    rb.formula('G(s) = C(s)/R(s) = (b_{1}s^{m} + … + b_{m+1}) / (a_{1}s^{n} + … + a_{n+1})')
    rb.body('MATLAB 用分子、分母系数向量 num、den 表示，系数按 s 降幂排列，缺项补 0。')

    rb.h2('任务一　用两种方式建立传递函数')
    rb.label('任务要求：', '将 G(s) = (s + 5)/(s^{4} + 2s^{3} + 3s + 4) 分别用系数向量与算子方式输入。')
    rb.code([
        '% 方式一：系数向量，s^2 项系数为 0 必须补零',
        'num = [1, 5];  den = [1, 2, 0, 3, 4];',
        'G1 = tf(num, den)',
        '',
        '% 方式二：s = tf(\'s\') 算子',
        's = tf(\'s\');',
        'G2 = (s + 5) / (s^4 + 2*s^3 + 3*s + 4)',
    ])
    rb.body('运行结果：')
    rb.output([
        'G1 =',
        '',
        '             s + 5',
        '  ----------------------------',
        '  s^4 + 2 s^3 + 3 s + 4',
    ])
    rb.label('结果分析：', '两种输入方式得到同一模型；补零是保证幂次对齐的关键。')

    rb.h1('五、实验思考题')
    rb.body('积分环节和惯性环节的主要差别是什么？')
    rb.write_lines(5)

    rb.h1('七、实验总结')
    rb.write_lines(3)

    return rb.save(out, fallback_dir=os.path.dirname(os.path.abspath(__file__)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--template', help='封面底稿 docx（可空）')
    ap.add_argument('--out', default='demo.docx')
    args = ap.parse_args()
    print('saved:', build(args.template, args.out))


if __name__ == '__main__':
    main()
