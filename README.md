# ppt-edit — 学术 PPT 生成与编辑

把一份论文材料做成可讲的 deck，把**别人已经做好的 deck** 按指令改掉，或者把内容
**填进指定的模板**（母版、版式、主题都是模板的）；无论哪条路，都留下同样四样东西：
每页的证据定位、逐页 diff、模板继承事实、可回退的版本。

```bash
python3 main.py                                  # /input → /app/output（执行契约默认值）
python3 main.py ./case ./out ./work              # 本地指定目录
sh run.sh                                        # 同一件事的 POSIX sh 版
python3 resources/selftest.py                    # 离线自查：合成案例 + 37 项断言
python3 resources/ab.py --input ./case --out ./AB  # 基线层 vs 全流水线的 A/B
```

入口退出码 0 表示 `/app/output/result.json` 已写出。执行镜像通常只有 `sh` 没有 `bash`，
所以 shell 版写成 POSIX，另外提供纯 Python 版兜底。

- 示例输入与调用方式：`examples/minimal_example.md`
- 回归结果（5 个编辑/建页案例 + 2 个模板案例 + 自检 37 项 + 坏输入 + A/B）：`TEST_RESULTS.md`
- 运行时依赖与预算：`environment/resources.yaml`
- 题目要求的作品说明：`SUBMISSION.md`

## 它解决的问题

改别人的 deck 有两种坏法，都很常见：

1. **改坏别处**——只改一页，母版、主题、页脚、页码全跟着变；改到第三轮已经回不去第一版。
2. **改丢了证据**——页面文字被改写后，再也说不清这句话原来在论文哪一页。

这个 skill 对第一件事的做法是**只重写目标形状的 `<p:txBody>`**，其余 part 逐字节复制，
页码在保存时按新顺序重算。对第二件事的做法是**每行文字都回查材料**：逐字命中、
改写后仍可追溯、未匹配，三态写清楚，绝不编一个定位。

还有第三种坏法，只在"按模板出稿"的题里出现：**把模板当成了起始稿**。给来的 `.pptx`
只有母版和版式、没有一个内容页，如果按"改稿"处理，产出的就是 0 页——看起来什么也没坏，
实际什么也没交。这里的判据是读出来的页数与字数（`template_only()`），不是文件名；
模板走另一条路，把它**自己的**版式填满。

## 它怎么跑

```
main.py / run.sh
 ├─ floor_edit.py     → output/deck.pptx（起始稿原样）+ 诚实 result.json（status=partial）
 ├─ edit_compile.py   → 读指令 → 改 → 逐页 diff / 证据 / 版本 → 重开校验
 │                        没有起始 deck 时回落建页流水线（compile.py）
 │                        给的是 0 页模板时走"按模板成稿"（tplread + adapt）
 └─ export.py         → 有 LibreOffice 就出 PDF/PNG，没有就明说没有
```

| 阶段 | 关键动作 | 失败时 |
|---|---|---|
| `pptx_read.py` | 页序、形状、占位符、备注、模板事实（字体/配色/画布） | 读不开就交给基线，不猜 |
| `instructions.py` | `edit.json` / `instructions.md` / `case.json` / `task.md` → 操作列表 | 匹配不上的指令记 `unsupported` |
| `pptx_edit.py` | 改文字、增删页、换图、重算页码；其余 part 不动 | 单条失败只跳过该条 |
| `diff.py` | 逐页：标题、字数、数字增删、备注；数字带边界（`P2ry12` 不算数字） | — |
| `evidence.py` | 每行 → 材料定位；逐字/改写/未匹配 | 找不到就 `unmatched` |
| `version.py` | `versions/vN/deck.pptx` + sha256 + 原因 + 回退 | — |
| `edit_compile.check_deck` | 重开 deck 做 12 项结构校验（数字逐字回溯、模板部件逐字节未变、图片宽高比） | 记进 `CHECKS.json` |
| `pptlib/tplread.py` | 读真实模板包：母版、版式、占位符几何（按母版继承）、主题字体 | 不是可读包就退回避用常量 |
| `pptlib/adapt.py` | 把页面写进模板版式：选版式、绑 `(type, idx)`、只写字号、等比放图 | 版式太少时记 `deviations` |

**整套退回**是一条硬规则：编辑层崩了，交付的是起始稿原样 + 明确的 `partial`，
而不是一份半改的稿子。

## 与"直接让 Agent 改"的差别

Agent 会写句子，但不会保证三件事：改完还能打开、每句话还能找到出处、改坏了能退回。
这个 skill 把这三件事做成机械动作——`--set-bullets` 落文字的同时，`DIFF.md`、
`EVIDENCE_MAP.md`、`VERSIONS.json` 一起重算。措辞归 Agent，可核验归 skill。

## 模板这件事，可复核在哪

"套了模板"最容易造假的地方是：配色抄得像，母版其实还是自己的。这里给的是可逐条查的事实：

| 事实 | 怎么查 |
|---|---|
| 模板部件没被改写 | `TEMPLATE_MAP.json` 的 `copied_digest`；自检 `tpl_parts_byte_identical`（22 个部件 0 改写） |
| 每页用的是模板的版式 | `PAGE_AUDIT.json` 每页的 `layout` / `layout_part`，解析到 `ppt/slideLayouts/*` |
| 字体来自模板主题 | run 里不写 `a:latin`/`a:ea`；自检 `tpl_runs_do_not_pin_fonts`（45 个 run，0 个写死） |
| 字号取舍有记录 | `FIT_LOG.md`：每页标题/正文字号、要点放入比、哪些被移出页面 |
| 图片没被拉伸 | `FIT_LOG.md` 的宽高比 + 自检 `picture_aspect_preserved`（±2%） |
