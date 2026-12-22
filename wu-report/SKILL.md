---
name: wu-report
description: 从实验素材（实验指导书 .doc/.docx、MATLAB .m/.slx、结果截图、封面底稿 docx）整理出可直接提交的中文课程实验报告 DOCX：素材盘点 → 指导书与代码解析 → 仿真数据复核 → 封面改写 + 正文排版 → 结构与版面校验。用户说"根据实验指导书完成实验报告""把实验代码和结果写成报告""实验报告做成 docx"，或要修订已生成的报告（标题缩进、手写留白行数、增删附录、改封面信息）时加载。
metadata:
  version: "1.1"
  scope: local
  verified: "2026-12-22"
---

# 中文课程实验报告（DOCX）

把"实验目录里的一堆 .m / .slx / 截图 / 指导书 / 封面"变成一份排版规整、数据可复算、
封面照模板的 Word 实验报告。核心不是写字，而是**先盘点、再复核、最后排版并校验**。

## 何时用

- "在这个目录下找到实验代码和实验结果以及实验指导书，完成实验报告"
- "把实验一/二的代码和结果整理成报告，docx 格式"
- "封面我已经给了，改标题和姓名学号"
- "思考题和总结留出位置让我手写"
- 已有报告要改：标题不要缩进、留白改成 N 行、结尾别要程序清单

## 五条铁律

1. **不许臆造数据**。命令、输出、超调量、终值必须来自 `.m`/`.slx`/截图，或用素材参数
   在 numpy 里复算出来的值；复算结果要与理论公式对照一遍再说"与理论一致"。
2. **封面对照模板改，不重画**。只替换文字 run，保留图片、分节符、页眉页脚、行高。
3. **缩进双写**。`w:ind` 的 `firstLine`(twips) 与 `firstLineChars`(字符单位) 必须同时给；
   学校模板的 Normal 样式常自带 `firstLineChars=200`，只写 `firstLine=0` 的标题照样缩进两格。
4. **可用宽度先算**。`页宽 − 左右边距`，表格列宽之和、图片宽度都必须 ≤ 它，代码行按
   `0.55×字号` 估容量。超了就是折行/出血，交付后再改很被动。
5. **不覆盖正在编辑的文件**。实验目录里出现 `~$xxx.docx` 或写入报 `PermissionError`，
   说明 Word/WPS 正开着，先存到 workspace，再回头复制（或直接问用户要哪种）。

## 流程

先跑 `load_workspace_dependencies` 拿自带 python（含 python-docx / Pillow / numpy），
下文用 `$PY` 代指它，`$SK` 指本 skill 目录。

### 0. 起工作目录

```bash
mkdir -p "<workspace>/exp_work"   # 脚本、中间图、成稿副本都放这里，别污染实验目录
```

### 1. 盘点素材

```bash
$PY $SK/scripts/inspect_materials.py materials "D:/实验一"
```

看清四类东西：指导书（.doc 要转）、源码/模型（.m/.slx）、结果图（.jpg/.png）、封面 docx。
目录里若有 `~$` 开头的文件，说明正被 Office 打开——后面写文件要留退路。

### 2. 读指导书

`.doc` 旧格式 python-docx 读不了，一步到位：

```bash
$PY $SK/scripts/inspect_materials.py doc "D:/实验一/实验指导书/xxx.doc"
```

它会自动挑路径并**明说走的哪条**：有 LibreOffice → 直接转 docx 再解析；有 `win32com`
→ 走 Word；两者都没有 → 打印一句"请用 `office_convert(input=..., format="docx")`"，
再给一份兜底抽取。**兜底抽取只用来快速定位章节，不要当正式结果**（噪声多）。

转出 docx 之后（或本来就是 docx）：

```bash
$PY $SK/scripts/inspect_materials.py docx "exp_work/guide.docx"
```

注意两点：

- 正文里的**公式常常是图片**（`[图]` 标记），文字里看不到。先在输出的"内嵌图片"清单里
  找，实在读不出就用 `.m` 里的系数反推（学生代码里通常有同样的传递函数）。
- 把指导书的"任务一…任务六""实验报告内容"抄成清单，后面每个任务写满"要求 / 命令 /
  结果 / 分析"四段，缺一段读起来就像没做。

### 3. 代码映射到任务 + 模型参数落地

```bash
$PY $SK/scripts/inspect_materials.py matlab "D:/实验一" --max-width 80
$PY $SK/scripts/inspect_materials.py slx    "D:/实验一"
```

- `L1.m`/`R1.m` 这类命名通常对应"任务一"，逐个打开确认，别按文件名猜数量。
- `.slx` 直接给出 `Numerator/Denominator/Zeros/Poles/Gain` 与 `StopTime`，还给出示波器
  `MinYLimReal/MaxYLimReal`——后面反推截图终值全靠它。
- 需要"仿真模型图"时，用 MATLAB 现场打印（本机 R2024b 已验证可无界面出图）：

```bash
matlab -batch "cd('D:/实验一'); load_system('R6_A'); print('-sR6_A','-dpng','-r300','model_A.png')"
```

  `metadata/thumbnail.png` 是 Simulink 默认图标，**不能**当模型图。

### 4. 图片无法目视时怎么反推

模型不支持图像输入时（很常见），用像素统计而不是"看着像"：

```bash
$PY $SK/scripts/inspect_materials.py images "D:/实验一/实验结果"/*.jpg
```

- 白底/黑底 → 判断是 MATLAB figure 还是 Scope 截图；
- 同图曲线数（按列分段统计）→ ≥2 就不要用列均值下结论；
- 单条曲线时给出"水平线 / 单调上升 / 有超调"以及最高点位置；
- 结合 `.slx` 的 Y 轴量程与图片上下沿，换算终值：
  `v = ymax − (row − top)/(bottom − top) × (ymax − ymin)`。
  两条示波器截图对应哪个模型，就用这个换算 + 各自模型的 Y 量程配对，并在交付时
  请用户目视确认一次。

### 5. 数据复核

用 numpy 把每个任务的数值算一遍（`np.roots`、`np.poly`、`np.convolve`、`tf2zp`、`zp2tf`
等价实现），并与理论值对照：直流增益、ζ/ωn、标准二阶超调 4.3%、63% 上升时间等。
报告里写的每个数都要能指回"素材"或"这一步复算"。

**一次启动跑完全部脚本**（别一个脚本起一次 MATLAB，冷启动约 8 s/次）：

```bash
$PY $SK/scripts/run_matlab.py --dir "D:/实验一" --out exp_work/out --all
$PY $SK/scripts/run_matlab.py --dir "D:/实验一" --out exp_work/out --all --extra exp_work/supp.m
```

每个脚本一个 `<名字>.txt`（UTF-8）。它把脚本放进独立函数栈里跑——因为学生脚本常用
`clear; clc;` 开头，同一 workspace 里循环 `evalc` 会被 `clear` 清掉循环变量，
后面的脚本全部失败（这个坑真踩过，别改回去）。

### 6. 排版生成

用 `scripts/docx_kit.py`，不要手搓 `add_paragraph` 后再补缩进：

```python
import sys; sys.path.insert(0, r'<skill>/scripts')
from docx_kit import ReportBuilder

rb = ReportBuilder(template='exp_work/cover.docx')
rb.set_cover_title('自动控制原理实验报告', needle='传感器原理与应用实验')
rb.clear_runs(rb.cover_paragraph('预习报告'))          # 第二行标题留空但保行高
rb.fill_cover_field('学生姓名', '吴彦斌')
rb.fill_cover_field('学号', '5013124055')              # 忽略空白匹配“学    号：”
rb.drop_trailing_empty_heading()
rb.compress_section_break_paragraphs()                 # 防封面多出空白页

rb.h1('一、实验目的'); rb.body('（1）…')
rb.h2('任务一　…'); rb.label('任务要求：', '…')
rb.code(['num = [1, 5];', 'G = tf(num, den)']); rb.output(['G =', '', '   s + 5'])
rb.formula('G(s) = (s + 5)/(s^{4} + 2s^{3} + 3s + 4)')
rb.figure('fig1.jpg', 12, '比例环节的单位阶跃响应（K = 1、5、10）')
rb.table(['模块', '参数设置'], [['Step', '…'], ['Scope', '…']], [3.0, 12.3], caption='（A）模块参数')
rb.write_lines(5)                                     # 手写留白 5 行
print(rb.save('D:/实验一/自动控制原理实验报告.docx', fallback_dir='exp_work'))
```

正文骨架与字号、行距、公式写法见 `references/report-outline.md`；
可运行的最小例子见 `scripts/example_build.py`。

**任务四段式用 `rb.task( )`，别每次手写 20 行**：

```python
rb.task('任务二　阻尼比 ζ 对二阶系统动态性能的影响',
        requirement='ωn = 2 固定，ζ 取 0、0.25、0.5、1.0、2.0，绘制阶跃响应并分析影响。',
        code='D:/实验一/N2_R1.m',              # 也可以直接传字符串列表
        output='exp_work/out/N2_R1.txt',       # 同上
        figures=[('实验结果/内容2任务1.jpg', 12.0, '不同阻尼比 ζ 下的单位阶跃响应')],
        tables=[(['ζ', '分母 den'], [['0', '[1 0 4]']], [2.6, 7.6], 'ζ 与分母系数')],
        analysis='ζ 增大使超调单调下降……')
```

它会按 `要求 → 命令 → 结果（输出/图/表）→ 分析` 依次输出，代码块宽度自动选 9pt/8.5pt，
放不下就直接报错而不是让你交付后才发现折行。

**`save( )` 会先跑 lint**：公式里嵌套花括号（`e^{−πζ/√(1−ζ²)}` 会渲染成 `e^{2)}`）、
正文混进 ASCII 引号、占位符没删、代码超宽、图注/表题编号断号、正文引了不存在的图表号——
只要有一项不过就抛 `BuildError` 并给出段号，成稿根本不会落盘。确实要绕过时
`save(path, lint=False)`，但别养成习惯。

写作取舍：

- 命令贴真跑过的（行宽已核过），不要重写成"更漂亮"的代码；
- 运行结果用等宽文本块，不截图；
- 每个任务末尾给"结果分析"，解释为什么是这个数，并指出两种模型形式的等价性；
- 思考题、总结按用户要求留 N 行（默认 5 / 3），只留空行 + 下框线，不加提示语；
- 用户不要"程序清单"时，别加附录，同时删掉正文里"完整程序见附录"这类引用。

### 7. 校验（必做）

一条命令串完"构建 → lint → 文本与版面校验"：

```bash
$PY $SK/scripts/build_once.py --build exp_work/build_report.py \
    --expect-figures 7 --expect-tables 4 \
    --source-images "D:/实验一/实验结果"/*.jpg
```

导完 PDF 后再补分页校验（本机没有 LibreOffice 时，PDF 只能用 `office_convert` 出）：

```bash
$PY $SK/scripts/build_once.py --build exp_work/build_report.py \
    --pdf exp_work/report.pdf --expect-pages 10 16
```

单独跑校验也行，`--text-lint` 会追加文本级断言（花括号上下标残留、字面 `\n`、
ASCII 引号、占位符、图表编号与越界引用）：

```bash
$PY $SK/scripts/verify_report.py "D:/实验一/报告.docx" --pdf "exp_work/报告.pdf" \
    --expect-figures 7 --expect-tables 4 --text-lint --expect-pages 10 16 \
    --source-images "D:/实验一/实验结果"/*.jpg
```

检查项：标题缩进是否清零、代码行宽、表宽/图宽 ≤ 可用宽、图注数与图片数、手写留白分组行数、
占位符残留、嵌入图片 md5 与素材是否一致、PDF 页数与疑似空白页。退出码非 0 就回去改。

PDF 由 `office_convert(input=docx, format="pdf")` 生成；页数、封面独占首页、末页留白都看它。

## 常见陷阱（都踩过）

| 现象 | 根因 | 处理 |
|---|---|---|
| 一级标题缩进两格 | 模板 Normal 样式 `w:ind/@firstLineChars="200"` 被继承 | 标题显式写 `firstLine=0` **且** `firstLineChars=0` |
| 封面后多一页近乎空白 | 带 `sectPr` 的段尾空行溢出 | 该空段压到 1pt、行距 1pt（`compress_section_break_paragraphs`） |
| 保存报 `PermissionError` | Word/WPS 打开着，目录里有 `~$xxx.docx` | 先存 workspace/fallback，再复制；或问用户 |
| `.doc` 读不出来 | python-docx 不支持旧格式 | `office_convert(format="docx")` 后读副本 |
| 公式显示成 `s^{2}` / `sm` | 只处理了 `^` 没处理 `_`，或没用 run 上标 | 用 `rb.formula()`/`^{}`+`_{}`，渲染成 `w:vertAlign` |
| 表格样式报 KeyError | 模板没有 `Table Grid` 样式 | 自己写 `tblBorders`（`docx_kit.table_borders`） |
| 代码块右侧折行 | 行宽 > `(可用宽 − 缩进)/(0.55×字号)` | 缩注释、降字号（附录 8.5pt）或拆行 |
| 图注跑到下一页、表行被拆开 | 缺 keep/cantSplit | 图段 `keep_with_next`、行加 `w:cantSplit`、表头 `w:tblHeader` |
| 图注编号与图片数量不一致 | 手写"图 1"没跟着增删 | 由 `figure()` 自动编号，校验脚本核对 |
| 公式渲染成 `e^{2)}` | 上标里又套了花括号：`e^{−πζ/√(1−ζ²)}` | 改成 `exp(−πζ/√(1 − ζ^{2}))`，**一处只能有一层 `{ }`**；`lint` 会拦 |
| 正文混进 ASCII 引号 | 直接打 `"..."`，与全角“”混排 | 中文正文统一“”；`lint` 会拦（代码块豁免） |
| 结尾"程序清单"删了但正文还提它 | 引用没同步 | 全局搜"附录/程序清单"再改 |

## 修订既有报告

先 `inspect_materials.py docx` 或直接 `verify_report.py` 定位问题（哪个标题带缩进、哪个
表格超宽），改 `build_report.py` 里对应的一处再重跑；**不要**在生成的 docx 上手工改几处
再交付，否则下一轮又对不齐。用户只提"标题别缩进"时，顺手把同类问题（居中段落右偏、
代码首行缩进、表格单元格缩进）一起修掉，并说明"同一根因一起修了"。

## 禁止事项

- 不编造实验数据、报错信息、"遇到的问题"；问题要从素材痕迹里找（乱码、报错注释、行宽）。
- 不把结果图当运行结果贴（除示波器波形本身），不把示意图伪装成 Simulink 截图。
- 不覆盖用户没确认要改的原始素材文件；只在实验目录新增报告文件。
- 不在实验目录留中间文件、脚本、临时 pdf。
- 不声称"已目视检查通过"——模型不能读图时只报"结构与版面检查通过，视觉需人工确认"。
