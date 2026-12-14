---
name: ppt-edit
description: 读取一份已有的学术 deck（或从论文材料建一份），按指令改页（改写标题、压缩要点、改备注、增删页、换图、控制页数），或把内容**填进指定的模板/母版/版式**里成稿，并保留逐页证据定位、逐页 diff、模板继承事实、版本与回退，导出可复核的可编辑 PPTX。Use when a task asks to generate or edit an academic presentation, fill a supplied .pptx template, adapt slides to an audience or time limit, insert figures, or iterate a deck while keeping page-level evidence and version history.
---

# 学术 PPT 生成与编辑

一份学术 deck 不是段落的容器，而是**页级的判断**：每页一个主张，主张背后挂着材料里的
某张图、某张表或某句结论，改一页时母版、页脚、字体和别的页都不能跟着坏。

这个 skill 做三件事，共用一套代码：

- **改现成的稿**（有起始 deck）：按指令改文字/结构，保留原件的一切，产出逐页 diff 与版本。
- **按模板成稿**（给的 `.pptx` 只有母版和版式，没有内容页）：把材料写进**它自己的**版式与
  占位符，主题字体、页脚、页码继承模板，而不是套一层我们自己的配色。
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

## 模板还是起始稿：先问文件，别问文件名

同一个 `.pptx` 有两种身份，走错一条就交付不出去：

| 文件里有什么 | 判定 | 走哪条路 |
|---|---|---|
| 有母版/版式，**0 个内容页** | 模板 | `mode=build`：按它的版式成稿，`TEMPLATE_MAP.mode=supplied` |
| 只有 1 页且几乎没有文字（<200 字、无备注） | 模板 | 同上 |
| 有内容页（≥2 页或 ≥200 字） | 起始稿 | `mode=edit`：只改它，母版原样继承 |

判据在 `edit_compile.template_only()`，看的是**读出来的页数与字数**，不是文件名。
把模板当起始稿改，结果是"改了 0 页"——这是本题最容易被判失败的一种交付。

模板这条路做的是真事，不是换配色：

1. 解包读 `presentation.xml`、`slideMasters/*`、`slideLayouts/*`、`theme1.xml`；
2. 按"版式没写 `<a:xfrm>` 就从母版同名占位符继承"算出每个版式的真实几何；
3. 按页面角色挑版式（封面/分节/主张/问题/方法/证据/数据/局限/结论），绑 `(type, idx)`；
4. 正文 run **只写字号**，不写 `a:latin`/`a:ea`、不写十六进制色 → 字体与配色只能来自模板主题；
5. 放不下就降字号（1pt 阶梯，正文下限 16pt），再放不下就移出页面并记进 `deviations`；
6. 图片按原宽高比放进图片占位符；版式没有图片框时按 55/45 分栏，并在 `FIT_LOG.md` 说明。

**可复核的事实**（不是"看起来像套了模板"）：模板的母版/版式/主题部件与源文件**逐字节相同**、
`copied_digest` 记录它们的哈希、每页的 `layout_part` 解析到模板自己的版式、
`page_audit_complete` 要求逐页有审计条目。

## 输出（`/app/output`）

| 文件 | 内容 | 用途 |
|---|---|---|
| `deck.pptx` | 交付的可编辑稿（改完的，或按模板/材料新建的） | 主结果 |
| `result.json` | `case_id`、`status`、`artifacts`、`evidence`、`versions`、`template_application`、`export`、`limits` | 契约字段 |
| `EVIDENCE_MAP.json/.md` | **每页每行**的材料定位（`L12-14` / `p.3` / `¶7`），逐字命中/改写/未匹配三态 | 页级金标准 |
| `SLIDE_PLAN.json` | 页序、角色、标题、备注、图表、证据覆盖率 | 供人复核页结构 |
| `TEMPLATE_MAP.json` | 模板来源与 sha256、用了哪些版式、复制了哪些部件及其哈希、逐页版式 | 模板继承事实 |
| `PAGE_AUDIT.json` | 逐页：角色、主张、版式、占位符、字号、图片适配、偏差 | 逐页核对 |
| `FIT_LOG.md` | 字号阶梯：每页标题/正文字号、要点放入比、是否移出页面 | 排版取舍 |
| `DIFF.md` | 改动前后逐页对照：标题、字数、数字增删、备注 | 逐页 diff |
| `VERSIONS.json` + `versions/vN/` | 每一版一份文件 + sha256 + 原因 | 版本 |
| `CHANGES.md` | 每轮改了什么、为什么、何时 | 改动记录 |
| `REPORT.md` | 本次做了什么、改了多少、导出情况、限制 | 一页读懂 |
| `SPEAKER_NOTES.md` | 每页讲稿 | 讲解 |
| `deck.pdf` / `preview_slideNN.png` | 有渲染器时的导出件 | 复核版式 |
| `CHECKS.json` | 重开 deck 的自检结果（编辑 12 项 / 建页 27 项） | 自证 |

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
   页码在保存时按新顺序重算（`1 / 6`）。`template_parts_unchanged` 会比对母版/版式/主题的
   sha256，改了一个字节就判失败。
5. **图是引用还是重绘，要说明。** 原图能取到就 `--replace-image` 换字节并保留图框；
   只有数据表才重绘，并在备注里写"重绘自 Table N"。不要把示意图当实验数据。
6. **改不了就说改不了。** 翻译、换受众这类要新写文字的操作，`edit_compile` 会记为
   `unsupported` 写进 `LIMITS.md`；你也可以自己写好后用 `--set-bullets` 落盘。
7. **给了模板就填模板。** 输入是模板时，页面必须写进它的占位符、字体与配色继承它的主题；
   我们自己那套常量（`pptlib/tmpl.py`）只在完全没有模板时兜底。

## 和基线层对照（`ab.py`）

想证明"加载后比不加载好"，不要只写结论，跑一遍：

```bash
python3 resources/ab.py --input /input --out /app/output/AB
```

它用**同一份输入、同一台机器**跑两次真实流程：只跑基线层（`floor_edit.py`，原样交付/机械改）
与跑全流水线（`edit_compile.py` + `export.py`），然后按同一把尺（`read_deck_metrics.py`）
出 `AB.md` / `AB.json`：页数、空页、备注覆盖、证据覆盖率、查不到的数字、被改动的模板部件、
宽高比变形的图片、自检通过项、交付文件数。

平台侧的 base-agent 对照由平台自己做；这里给的是**评审可以自己复跑**的那一份。

## 异常处理

| 情况 | 处理 |
|---|---|
| 输入没有 `.pptx` | 走建页模式（`mode=build`），`LIMITS.md` 写明 |
| 给的 `.pptx` 是模板（0 页） | 按模板成稿（`mode=build`、`TEMPLATE_MAP.mode=supplied`），不假装在改稿 |
| 模板里没有可用的版式 | `adapt.build` 抛错 → 回落自建稿，`LIMITS.md` 写明"模板不可用" |
| 版式没有图片占位符 | 正文框按 55/45 分栏，图片框由正文框推算，`deviations` 记一条 |
| 模板主题字体缺失 | 不新增字体，run 不写字体名；导出时记录渲染器替换了哪些字体 |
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
resources/scan.py          材料读取与分块（PDF/MD/DOCX/CSV/图片）+ 模板/起始 deck 判定
resources/claims.py        句级角色与标题（建页模式用）
resources/plan.py          页序与分栏（建页模式用，也支持从起始 deck 大纲建页）
resources/build.py         出 deck、找渲染器、写 result（建页模式用）
resources/validate.py      建页模式自检（20 项 + 8 项模板专项）
resources/docs.py          建页模式的文档（含 TEMPLATE_MAP / PAGE_AUDIT / FIT_LOG）
resources/compile.py       建页流水线
resources/ab.py            基线层 vs 全流水线的 A/B（同一输入、同一台机器）
resources/read_deck_metrics.py  A/B 两侧共用的度量尺
resources/pptlib/          纯标准库 OOXML / 度量 / PNG / PDF
resources/pptlib/tplread.py 读真实模板包：母版、版式、占位符几何、主题字体
resources/pptlib/adapt.py   把页面填进模板版式：选版式、绑占位符、降字号、等比放图
resources/selftest.py      合成案例 + 断言（37 项，含模板用例）
```

## 维护

- 模板常量在 `pptlib/tmpl.py`（画布/字号阶/版心/四 layout），**只在没有模板时**兜底；
  有模板时几何一律从模板读（`tplread.Package`），两者不混用。
- 换语言：`instructions.py` 的 brief 解析与 `claims.py` 的线索词都含中英。
- 回归：`python3 resources/selftest.py`；真实案例数字见 `TEST_RESULTS.md`。
