# 回归与自检结果

全部在本机（Windows 11 / Python 3.13）跑出，命令与数字可直接复现。
正式测试案例由平台提供，不在本地；下面是**等价自建案例**（输入是自建的论文/模板，
不是平台那三个案例的答案）。

## 一、编辑态（输入里有内容页的起始 deck）

| 案例 | 输入 | 指令来源 | 页数 | 状态 | 结构校验 | 证据覆盖率 | 模板部件 |
|---|---|---|---|---|---|---|---|
| `pe1` | `start_deck.pptx`(7 页) + `paper.md` | `edit.json` + `max_slides=6` | 7→6 | success | 12/12，errors=0 | 1.0 | 13 个，0 改动 |
| `pe5` | 同上 | `instructions.md`（中文自然语言） | 7→6 | success | 12/12，errors=0 | 1.0 | 13 个，0 改动 |
| `pe6` | 同上 | 无指令、无页数上限 | 7 | success | 12/12，errors=0 | 1.0 | 13 个，0 改动 |
| `editcase` | 合成稿 + `edit.json` | 改标题/压缩/改备注 + `max_slides=5` | 6→5 | success | 12/12，errors=0 | 1.0 | 13 个，0 改动 |
| `pe7` | **损坏的 pptx**（伪造 zip） | — | 0 | failed | — | — | — |

`pe7` 的行为是刻意的：基线把起始文件原样放到 `output/deck.pptx`，`result.json` 记
`status=failed`，`LIMITS.md` 写明"交付的是基线 + 编辑层异常"，不假装改成功。

## 二、建页态（没有 deck，从材料生成）

| 案例 | 材料 | 页数 | 状态 | 自检 |
|---|---|---|---|---|
| `ppt_t1` | `paper.md`（摘要/方法/结果/图注） | 7 | success | 20/20，errors=0 |
| `ppt_t4` | `paper.md` + `release.csv`（四列表） | 8 | success | 20/20，errors=0 |

## 三、模板态（给的 `.pptx` 只有母版与版式）

| 案例 | 输入 | 判定 | 页数 | 状态 | 自检 | 模板 |
|---|---|---|---|---|---|---|
| `tpl_in` | 模板（0 页）+ `paper.md` | 模板 → `mode=build` | 7 | success | **27/27** | `mode=supplied`，3 个版式，11 个部件 |
| `tpaper` | 模板（0 页）+ `paper.md` + 图 | 模板 → `mode=build` | 7 | success | **27/27** | `mode=supplied`，3 个版式，图落图片占位符 |

这两例里 `template_application.deviations` 都是空：没有哪一页需要"版式没有图片框、
只好分栏"这种降级。模板的母版/版式/主题在交付包里与源模板**逐字节相同**。

改动前同一份 `tpl_in` 跑出来是 **0 页**（被当成起始稿，而它没有页可改）——
这是这一版修掉的主要缺陷。

还有一种输入：**起始稿和场馆模板同时出现**（`mixed`）。这时按"有内容页的那个"当起始稿，
母版原样保留（不擅自改风格），另外把画布与主题字体是否与场馆模板一致记进
`TEMPLATE_MAP.json` 的 `venue_template`，并加一条 `venue_template_match` 警告项
（该例：画布一致、字体不一致 → 12/13，`errors=0`，提示而不是失败）。

## 四、A/B：基线层 vs 全流水线

`python3 resources/ab.py --input <case> --out <ab>` 用同一份输入跑两次真实流程。

`tpaper`（模板 + 论文 + 图）：

| 指标 | 基线层 | 本 skill |
|---|---|---|
| 页数 | 0 | 7 |
| 备注覆盖 | 0 | 1 |
| 页级证据覆盖率 | 0 | 1 |
| 自检通过项 | 0 | 27 |
| 交付文件数 | 3 | 23 |

`editcase`（编辑型）：

| 指标 | 基线层 | 本 skill |
|---|---|---|
| 页数 | 6 | 5（`max_slides=5`） |
| 页级证据覆盖率 | 0 | 1 |
| 自检通过项 | 0 | 12 |
| 交付文件数 | 3 | 14 |
| 母版/版式/主题改动 | — | 0 |

基线层是"原样交付 + 机械改"，所以它的页数也许一样多，但证据、自检、版本都是 0；
这正是加载之后真正多出来的部分。

## 五、自检 `resources/selftest.py`

**37/37 PASS**（编辑 23 + 模板 12 + 模板感知 2）。关键断言：

| 断言 | 为什么要有它 |
|---|---|
| `untouched_parts_byte_identical` | 只改文字时，母版/主题/布局/`docProps` 必须逐字节不变——"改一页不毁全稿"的直接证据 |
| `edit_template_parts_unchanged` | 编辑态也给出 `template_application`：13 个模板部件、0 个改动 |
| `edit_template_map_written` | 编辑态也写 `TEMPLATE_MAP.json`（`mode=inherited_from_starting_deck`） |
| `restore_returns_original_hash` | 回退后的文件哈希必须等于那一版记录的哈希 |
| `versions_distinct_hashes` | 每一版都必须真的不同，不能是同一文件记了两次 |
| `tpl_parts_byte_identical` | 22 个模板部件，0 个被改写（模板态） |
| `tpl_theme_inherited` | 交付包的 `theme1.xml` 里仍是模板的 Georgia / Source Han Serif |
| `tpl_runs_do_not_pin_fonts` | 45 个 run，0 个写死字体名（字体只能来自主题） |
| `tpl_page_audit_covers_all` | `PAGE_AUDIT.json` 的页数 = deck 页数（6 = 6） |
| `tpl_no_blocking_checks` | 模板态 27/27，0 阻断 |
| `tpl_routed_to_build` | 0 页模板走 `mode=build`，而不是"改了 0 页" |

## 六、跑过的坑（都是真实修掉的，不是设想）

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
| **0 页模板被当成起始稿**，交付 0 页 | `find_deck` 只按扩展名找文件，没人问它有没有内容页 | `template_only()` 按页数与字数判定，路由到"按模板成稿" |
| 模板态图片宽高比误报 | 起始稿本来就拉伸过图片，检查却算到本次编辑头上 | 只在"比起始稿更差"时判失败，并在 detail 里写出起始偏差 |
| `tpaper` 第二轮跑出 7 页但 status=partial | 上一轮把 `deck.pptx` 写进了输入目录的子目录，被 `find_deck` 当成起始稿 | 测试目录隔离；`find_deck` 排除输出目录 |

## 七、未覆盖（如实说明）

- **没有真实 LibreOffice**：本机无渲染器，所有案例的导出为 `unavailable`，
  版式靠结构校验（`xml_well_formed`、`deck_opens`、模板态 27 项）。
  `preview_pages_match` / `export_fonts_recorded` 只在真渲染时追加，本机没有执行过。
  容器里若有 `office-renderer`，`export.py` 会走真实 `soffice --convert-to pdf`。
- **没有与商用插件做同条件对照**：无法在同一容器复现，`SUBMISSION.md` 只主张可核验性改善；
  第四节的 A/B 是本机可复跑的内部对照，不是平台那份 base-agent 对照。
- **正式 3 个案例不可见**：本地用等价案例覆盖论文类/表格类/图片类/中文/坏输入/模板六种形态。
- `python-pptx` 未安装（`pip` 下载超时），未做"第二实现重开校验"，只用本包读取器 + XML 可解析性断言。
