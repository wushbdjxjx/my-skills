# wu-report — 中文课程实验报告（DOCX）生成技能

把实验目录里的 `.m` / `.slx` 仿真代码与结果、实验截图、实验指导书、封面底稿，整理成一份
排版规整、数据可复算的中文实验报告 Word 文档。

核心流程：**先盘点素材 → 再复核数据 → 最后排版并校验**。

## 目录结构

```
report-skill/                  ← 本仓库（技能真身，唯一一份）
├── README.md
├── .gitignore
└── wu-report/                 ← 技能包（目录名必须等于 SKILL.md 的 name）
    ├── SKILL.md               # 触发条件、五条铁律、7 步流程、陷阱表、禁止事项
    ├── references/
    │   └── report-outline.md  # 报告骨架 + 中文排版规范 + 交付自检
    └── scripts/
        ├── docx_kit.py        # ReportBuilder：封面改写/标题/正文/公式/代码/图表/手写留白
        ├── inspect_materials.py  # 素材盘点：materials/docx/matlab/slx/images/pdf 六个子命令
        ├── verify_report.py   # 成稿校验：缩进/行宽/表宽/图注/留白/占位符/md5/PDF 分页
        └── example_build.py   # 最小可运行示例
```

## 安装（让 DSH 能发现它）

DSH 的技能发现只扫描固定根目录，`<name>/SKILL.md` 形式，嵌套不发现。
本机采用**用户级根目录 + 目录联接**（真身在本仓库，全局会话可用，无需改 profile 配置）：

```bat
mklink /J "%USERPROFILE%\.dsh\skills\wu-report" "%USERPROFILE%\Desktop\report-skill\wu-report"
```

- 用户级根 `%USERPROFILE%\.dsh\skills` 会被所有会话、所有项目扫描 → 换工作目录也能用。
- 联接是同一份文件，改完直接在本仓库 `git commit`，不必复制。
- 若换机器/换路径，重建上面的联接即可；也可改为在
  `%USERPROFILE%\.dsh\profiles\<profile>\cordis.patch.yml` 里给
  `skill-filesystem` 配置 `customSkillDirs: [<本仓库路径>]`（需重启 DSH）。

验证：新开一个会话，说"用 wu-report 技能写实验报告"，或直接问
"列出可用技能"，应能看到 `wu-report`。

## 使用

加载技能后按 SKILL.md 的 7 步走；三个脚本的命令（`$PY` = 带 python-docx 的解释器）：

```bash
$PY wu-report/scripts/inspect_materials.py materials "D:/实验一"
$PY wu-report/scripts/inspect_materials.py slx       "D:/实验一"
$PY wu-report/scripts/inspect_materials.py images    "D:/实验一/实验结果"/*.jpg
$PY wu-report/scripts/example_build.py --template 封面.docx --out 报告.docx
$PY wu-report/scripts/verify_report.py 报告.docx --pdf 报告.pdf \
    --expect-figures 7 --expect-tables 4 --source-images "D:/实验一/实验结果"/*.jpg
```

`verify_report.py` 退出码非 0 即不合格；它检查标题缩进、代码行宽、表/图宽度、
图注与图片数、手写留白行数、占位符残留、嵌入图片 md5、PDF 页数与空白页。

## 开发状态

- [x] 仓库与目录初始化
- [x] `SKILL.md` 编写（含五条铁律、陷阱表）
- [x] `references/` 与 `scripts/` 迁入
- [x] 全流程实测（自动控制原理实验一：14 页、7 图、4 表、思考题 5 行留白）
- [x] 自检：目录有效性 18 项、清洁性、缩进回归 12 项、跨目录可用、P0 10/10

## 约定

- 脚本运行时不写字节码（`sys.dont_write_bytecode` / `python -B`），仓库里不会出现 `__pycache__`。
- 技能只读实验素材，不覆盖用户文件；报告写到实验目录，中间产物留在调用方的工作目录。
- 模型不能读图时只报"结构与版面检查通过"，不声称"已目视检查"。
