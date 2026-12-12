# 回归与自检结果

全部在本机（Windows 11 / Python 3.13）跑出，命令与数字可直接复现。
正式测试案例由平台提供，不在本地；下面是**等价自建案例**。

## 一、编辑态（有起始 deck）

起始稿统一用建页模式生成的一份 7 页学术 deck（`pptlib` 产出的真实 OOXML，含母版/布局/备注）。

| 案例 | 输入 | 指令来源 | 页数 | 状态 | 结构校验 | 证据覆盖率 | 版本 |
|---|---|---|---|---|---|---|---|
| `pe1` | deck + paper.md | `edit.json`（改标题/压缩/改备注）+ `max_slides=6` | 7→6 | success | 10/10 | 1.0 | v2 |
| `pe2` | 接 `pe1` | `edit_cli` 单步：改标题 + 压缩 | 6 | success | 10/10 | 1.0 | v3 |
| `pe3` | 同 `pe1` | 三层入口 `main.py` 全流程 | 7→6 | success | 10/10 | 1.0 | v2 |
| `pe5` | deck + paper.md | `instructions.md`（中文自然语言）+ `max_slides=6` | 7→6 | success | 10/10 | 1.0 | v2 |
| `pe6` | deck + paper.md | 无指令、无页数上限 | 7 | success | 10/10 | 1.0 | v2 |
| `pe7` | **损坏的 pptx**（伪造 zip） | — | 0 | failed | — | — | — |

`pe7` 的行为是刻意的：基线把起始文件原样放到 `output/deck.pptx`，`result.json` 记
`status=failed`，`LIMITS.md` 写明"交付的是基线 + 编辑层异常"，不假装改成功。

## 二、建页态（没有 deck，回落建页）

| 案例 | 材料 | 页数 | 状态 | 自检 |
|---|---|---|---|---|
| `t1` | md（摘要/方法/结果/图注） | 7 | success | 17/17，errors=0 |
| `t4` | md + `release.csv`（四列表） | 8 | success | 17/17，errors=0 |
| `pe4` | md + 3 张 PNG | 7 | success | 17/17，errors=0 |

建页态另附版本记录（`v1`），保证两条路径的 `result.json` 字段一致。

## 三、自检 `resources/selftest.py`

**23/23 PASS**。断言覆盖（节选）：

| 断言 | 为什么要有它 |
|---|---|
| `untouched_parts_byte_identical` | 只改文字时，母版/主题/布局/`docProps` 必须逐字节不变——这是"改一页不毁全稿"的直接证据 |
| `restore_returns_original_hash` | 回退后的文件哈希必须等于那一版记录的哈希 |
| `versions_distinct_hashes` | 每一版都必须真的不同，不能是同一文件记了两次 |
| `slide_limit_respected` | `max_slides=5` 时页数不超过 5 |
| `main_line_kept` | 裁剪后标题页与限制页仍在（角色按页身份保护） |
| `diff_shows_change` | `DIFF.md` 不能写"改动 0 页"却交付了改过的稿 |
| `cli_single_step_applied` + `cli_adds_version` | 单步命令确实改到页面，并新增一版 |
| `xml_all_parses` | 包里每个 XML/rels 都可解析 |
| `pkg_checks_clean` | 重开 deck 的结构校验 `errors=0` |
| `figure_keeps_aspect` | 换图后宽高比保持（300×120 的图放进 16:9 图框后仍是 2.5） |
| `figure_within_old_box` | 换图后不越出原图框 |

## 四、跑过的坑（都是真实修掉的，不是设想）

| 现象 | 原因 | 修法 |
|---|---|---|
| 复制页带的是**改动前**的内容 | 每次操作都 `read_deck(self.path)` 重读磁盘，内存里的改动没进视图 | `Editor.deck()` 从内存 parts 出视图（`read_deck_parts`） |
| 页码停在 `2 / 7` | 删页/复制后没有重算 | `save()` 前 `renumber()`，按新顺序写 `N / total` |
| 复制页丢了备注 | 只复制了 slide part，没复制 notesSlide | `_copy_notes()`：复制备注 part + rels + 内容类型 |
| 单步编辑的 diff 恒为"改动 0 页" | 编辑前把 `output/deck.pptx` 覆盖了，diff 拿它跟自己比 | 编辑前先 `stage/previous.pptx` 快照，diff 用它做基线 |
| 改标题后该页被当成可删页删掉 | 角色由标题重新推断，改写后 method 页变成 content | 角色与保护集按**起始稿的 part 身份**锁定 |
| `P2ry12` 被算成数字 2、12 | 数字正则没有边界 | 加前后向断言：字母/数字相邻的不算数字 |
| 一句话里两条指令只执行第一条 | 匹配到第一条就 `continue` | 同一行允许多个操作；只有一条都没匹配才记 `unsupported` |
| 未执行的指令在 `LIMITS.md` 里重复出现两遍 | `parse_brief` 的兜底分支不区分"已命中" | 加 `fired` 标记，未命中才记 |
| 证据表把"组会汇报 · 材料：…"当成页面主张 | 那是版式家具，不是 claim | 过滤 `subTitle`/`meta`/`subtitle` 形状 |
| 压缩截出 "after 7 d of i…" | 按字符数硬截 | 截断退到词边界，去掉悬空虚词 |
| 编辑层异常时 `result.json` 丢了契约字段 | 异常分支直接覆盖了基线结果 | 合并基线结果，补 `slide_count`/`limits`/`uncertainty` |
| 伪造的 pptx 让整条流程抛栈 | `zipfile` 直接报错 | 基线先兜底，编辑层异常记 `failed` + 限制说明 |

## 五、未覆盖（如实说明）

- **没有真实 LibreOffice**：本机无渲染器，所有案例的导出为 `unavailable`，
  版式靠结构校验（`xml_well_formed`、`no_text_overflow` 建页态、`deck_opens`）。
  容器里若有 `office-renderer`，`export.py` 会走真实 `soffice --convert-to pdf`。
- **没有与商用插件做同条件对照**：无法在同一容器复现，`SUBMISSION.md` 只主张可核验性改善。
- **正式 3 个案例不可见**：本地用等价案例覆盖论文类/表格类/图片类/中文/坏输入五种形态。
