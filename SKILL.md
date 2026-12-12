---
name: ppt-edit
description: 读取一份已有的学术 deck（或从论文材料建一份），按指令改页（改写标题、压缩要点、改备注、增删页、换图、控制页数），并保留逐页证据定位、逐页 diff、版本与回退，导出可复核的可编辑 PPTX。Use when a task asks to generate or edit an academic presentation, adapt slides to an audience or time limit, insert figures, or iterate a deck while keeping page-level evidence and version history.
---

# 学术 PPT 生成与编辑

一份学术 deck 不是段落的容器，而是**页级的判断**：每页一个主张，主张背后挂着材料里的
某张图、某张表或某句结论，改一页时母版、页脚、字体和别的页都不能跟着坏。

这个 skill 做两件事，共用一套代码：

- **改现成的稿**（有起始 deck）：按指令改文字/结构，保留原件的一切，产出逐页 diff 与版本。
- **从材料建稿**（没有 deck）：走建页流水线，一页一个主张，附页级证据。

它不负责：论文精读结论、科研绘图算法、文案润色、PPT 软件本身。

## 第一条命令（照这个跑，不要先读完全文）

```bash
python3 /skills/weekly-skill/main.py /input /app/output /app/work
```

只要求有 Python，不要求 bash（执行镜像通常只有 `sh`）。等价入口：

```bash
sh /skills/weekly-skill/run.sh /input /app/output /app/work   # 只要 sh
```

三个位置参数可省略，缺省就是 `/input`、`/app/output`、`/app/work`。
退出码 0 表示 `/app/output/result.json` 已写出；只要写出就有交付物，哪怕编辑层失败
（那时是**起始 deck 原样交付**，`status=partial`，原因写在 `LIMITS.md`）。

## 输入

执行契约给 `/input/case.json` 与 `/input/task.md`，其余材料按题目提供：

| 输入 | 期望内容 | 缺了会怎样 |
|---|---|---|
| `*.pptx` | **起始 deck / 模板稿**（任意子目录，排除输出目录） | 没有 deck 就改建页模式（`mode=build`） |
| `case.json` | `case_id`、`output_contract`，可选 `max_slides`/`audience`/`minutes` | 契约回落到内置字段 |
| `edit.json` / `edits.json` | 机器指令：`{"slides":[{"slide":4,"compress":3}]}` | 没有就只做约束性调整 |
| `instructions.md` / `request.md` | 自然语言编辑要求 | 同上 |
| 论文材料 | `paper.md` / `.pdf` / `.docx` / `.csv` / 图片：用来**核对页面文字与数字** | 没有材料时证据只能记 `unmatched` |
| `task.md` | 任务书；也会被当材料读 | 只用其它材料 |

**先读文件，不要靠标签猜内容。** 页面上每个数字都必须能在材料里逐字找到；
材料里没有的数字不许出现。

## 输出（`/app/output`）

| 文件 | 内容 | 用途 |
|---|---|---|
| `deck.pptx` | 交付的可编辑稿（改完的，或新建的） | 主结果 |
| `result.json` | `case_id`、`status`、`artifacts`、`evidence`、`versions`、`limits` | 契约字段 |
| `EVIDENCE_MAP.json/.md` | **每页每行**的材料定位（`L12-14` / `p.3` / `¶7`），逐字命中/改写/未匹配三态 | 页级金标准 |
| `SLIDE_PLAN.json` | 页序、角色、标题、备注、图表、证据覆盖率 | 供人复核页结构 |
| `DIFF.md` | 改动前后逐页对照：标题、字数、数字增删、备注 | 逐页 diff |
| `VERSIONS.json` + `versions/vN/` | 每一版一份文件 + sha256 + 原因 | 版本 |
| `CHANGES.md` | 每轮改了什么、为什么、何时 | 改动记录 |
| `REPORT.md` | 本次做了什么、改了多少、导出情况、限制 | 一页读懂 |
| `SPEAKER_NOTES.md` | 每页讲稿 | 讲解 |
| `deck.pdf` / `preview_slideNN.png` | 有渲染器时的导出件 | 复核版式 |
| `CHECKS.json` | 重开 deck 的自检结果 | 自证 |

## 编辑命令（这是给 Agent 用的接口）

批量路径只做 case 里写明的机械操作；**措辞是你的活**：读完材料，决定某页该说什么，
再用下面的命令把文字放进去。skill 负责包结构、证据、diff 和版本，不替你编内容。

```bash
R=/skills/weekly-skill/resources
# 改标题 / 要点（要点用 | 分隔）/ 备注
python3 $R/edit_cli.py --set-title "3:P2RY12 loss raises spine elimination 2.4 fold"
python3 $R/edit_cli.py --set-bullets "3:18.6% fewer spines at day 7|2.4 fold vs littermates"
python3 $R/edit_cli.py --set-notes "3:这一页只讲一个数字，别提前讲机制。"
# 结构
python3 $R/edit_cli.py --delete 6
python3 $R/edit_cli.py --move 4:5
python3 $R/edit_cli.py --duplicate 2
# 压缩到 N 条（只删不改：保留带数字的句子，截断处加 …）
python3 $R/edit_cli.py --compress 4:3 --reason "评审版只要三条"
# 换图（保持原图框与关系 id，只换字节；新图会做等比适配）
python3 $R/edit_cli.py --replace-image "5:/input/fig3.png"
# 版本
python3 $R/edit_cli.py --list-versions
python3 $R/edit_cli.py --restore v1        # 回到某一版，历史不删
# 单独导出
python3 $R/export.py --out /app/output
```

每调用一次，`DIFF.md`、`EVIDENCE_MAP.*`、`VERSIONS.json`、`REPORT.md`、`result.json`
都会按当前磁盘上的 deck 重算——任何一步之后，交付目录都是自洽的。

## 决策规则（改稿时照这几条，别临场发挥）

1. **数字只搬运，不重算。** `2.4 fold` 就写 `2.4 fold`；不做 `≈2`、不做 `约 2.4 倍`。
   材料里找不到的数字，编辑层会在 `CHECKS.json` 里报 `numbers_traceable` 失败。
2. **压缩是删，不是改写。** `--compress` 留下的都是原句（必要时截断加 `…`）。
   要重写就自己写，然后用 `--set-bullets` 放进去——这样 diff 里能看到"改写"而不是"压缩"。
3. **页数上限优先删"数字最少的结果页"，不删主线页。** 标题/问题/方法/限制/结论是主线，
   `trim_to_limit` 明确保护；删到只剩主线就停手并写进 `LIMITS.md`。
4. **母版、主题、页脚不动。** 编辑只重写目标形状的 `<p:txBody>`，其余 part 原样复制；
   页码在保存时按新顺序重算（`1 / 6`）。
5. **图是引用还是重绘，要说明。** 原图能取到就 `--replace-image` 换字节并保留图框；
   只有数据表才重绘，并在备注里写"重绘自 Table N"。不要把示意图当实验数据。
6. **改不了就说改不了。** 翻译、换受众这类要新写文字的操作，`edit_compile` 会记为
   `unsupported` 写进 `LIMITS.md`；你也可以自己写好后用 `--set-bullets` 落盘。

## 异常处理

| 情况 | 处理 |
|---|---|
| 输入没有 `.pptx` | 走建页模式（`mode=build`），`LIMITS.md` 写明 |
| deck 打不开 / 加密 | 基线仍会原样复制并给出 `status=partial`；`CHECKS.json` 里 `deck_opens=false` |
| 页面超出 `max_slides` | 按规则 3 删页，逐条记进 `CHANGES.md` |
| 字体缺失 | 只做结构与文字编辑，不新增字体；导出时渲染器会替换字体并在 `LIMITS.md` 提示 |
| 图片是位图、取不到数 | 保留引用，不假装有数据；需要重绘就从 CSV 走 |
| 没有渲染器 | `export.py` 返回 `unavailable`，`LIMITS.md` 说明，**不做几何示意冒充导出** |
| 指令无法执行 | 记 `unsupported`，`status=partial`，绝不静默丢弃 |

## 文件地图

```
main.py                    入口（无 shell 依赖）：基线 → 编辑/建页 → 导出
run.sh                     同一件事的 POSIX sh 版
resources/floor_edit.py    基线：起始 deck 原样交付 + 诚实的 result.json
resources/edit_compile.py  编辑态主编译器（无 deck 时回落建页）
resources/edit_cli.py      单步编辑命令（Agent 的接口）
resources/pptx_read.py     读包：页序、形状、占位符、备注、模板事实
resources/pptx_edit.py     写包：改文字/增删页/换图/重算页码，其余 part 不动
resources/diff.py          逐页 diff（数字带边界，排除页码与页脚）
resources/version.py       版本库 + 回退 + CHANGES
resources/evidence.py      页级证据：逐字 / 改写 / 未匹配三态
resources/instructions.py  把 case 里的指令（JSON/自然语言）解析成操作
resources/export.py        单独导出 PDF/PNG
resources/scan.py          材料读取与分块（PDF/MD/DOCX/CSV/图片）
resources/claims.py        句级角色与标题（建页模式用）
resources/plan.py          页序与分栏（建页模式用）
resources/build.py         出 deck、找渲染器、写 result（建页模式用）
resources/validate.py      建页模式 17 项自检
resources/docs.py          建页模式的文档
resources/compile.py       建页流水线
resources/pptlib/          纯标准库 OOXML / 度量 / PNG / PDF
resources/selftest.py      合成案例 + 断言
```

## 维护

- 模板常量在 `pptlib/tmpl.py`（画布/字号阶/版心/四 layout），建页与校验共用同一份。
- 换语言：`instructions.py` 的 brief 解析与 `claims.py` 的线索词都含中英。
- 回归：`python3 resources/selftest.py`；真实案例数字见 `TEST_RESULTS.md`。
