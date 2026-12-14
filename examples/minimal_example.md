# 最小调用示例

> 这是一组**示例输入**与它在本机跑出的**示意输出**，用来说明接口和完整流程。
> 它不是正式案例结果，正式 3 个案例由平台提供并在评测时喂入。

## 1. 输入目录

```
case/
├── deck.pptx          # 起始稿（7 页学术 deck，含母版/布局/备注）
├── paper.md           # 论文材料，用来逐字核对页面文字与数字
├── case.json          # 契约 + 页数上限
└── edit.json          # 机器可读的编辑指令
```

`case.json`：

```json
{"case_id": "example-edit", "max_slides": 6,
 "output_contract": {"deck": "file", "evidence_map": "file", "diff": "file", "versions": "file"}}
```

`edit.json`：

```json
{"slides": [{"slide": 4, "set_title": "P2RY12 deletion raised spine elimination 2.4 fold"},
            {"slide": 3, "compress": 3}]}
```

也可以用自然语言，写在 `instructions.md` 里：

```
第 4 页的标题改成「P2RY12 loss raises spine elimination 2.4 fold」。
把第 3 页精简到三条看点。
第 6 页删掉，评审不想听太多限制。
```

## 2. 调用

```bash
python3 main.py case out work
```

## 3. 示意输出（本机真实结果，标为示例）

入口打印：

```
[1/3] 基线：起始 deck 原样交付
   {"baseline": "copy", "slides": 7, "slide_size": [13.33, 7.5]}
[2/3] 编辑/建页：按指令改并重算证据
   {"status": "success", "slides": 6, "mode": "edit", "case_id": "example-edit"}
[3/3] 导出：有渲染器就出 PDF
   {"mode": "unavailable", ...}
```

`DIFF.md` 开头（逐页对照见完整文件）：

```
# 逐页 diff

起始稿 7 页 → 交付稿 6 页；改动 2 页，未改 4 页。

删除页：第 5 页「Microglia lacking P2RY12 showed elevated」
```

`EVIDENCE_MAP.md` 开头：

```
# 页级证据映射

总体覆盖率 100%，其中逐字命中 12 行、改写后仍可追溯 3 行、未匹配 0 行。
```

`result.json` 关键字段：

```json
{"case_id": "example-edit", "status": "success", "mode": "edit", "slide_count": 6,
 "artifacts": {"deck": "deck.pptx", "evidence_map": "EVIDENCE_MAP.json",
               "diff": "DIFF.md", "versions": "VERSIONS.json"},
 "evidence": {"coverage": 1.0, "exact_lines": 12, "rewritten_lines": 3, "unmatched_lines": 0},
 "versions": "v2"}
```

## 4. 单步编辑（Agent 的接口）

```bash
python3 resources/edit_cli.py --input case --out out --work work \
  --set-title "3:Conditional P2ry12 knockout in adult microglia" \
  --compress 4:2 --reason "方法页压成两条"
# -> {"status": "success", "slides": 6, "version": "v3", "applied": [...]}
```

```bash
python3 resources/edit_cli.py --input case --out out --work work --list-versions
python3 resources/edit_cli.py --input case --out out --work work --restore v1
```

每次调用后，`DIFF.md` / `EVIDENCE_MAP.*` / `VERSIONS.json` / `CHANGES.md` / `REPORT.md`
都会按磁盘上的 deck 重算——任何一步停下，交付目录都是自洽的。

## 5. 输入是模板时（`venue-template.pptx` 只有母版，没有内容页）

输入目录里把 `deck.pptx` 换成 0 页的模板即可，其余不变：

```
case-template/
├── venue-template.pptx   # 只有母版/版式/主题，0 个内容页
├── paper.md
├── figure1.png
└── case.json
```

```bash
python3 main.py case-template out work
```

入口打印（本机真实结果）：

```
[1/3] 基线：起始 deck 原样交付
   {"baseline": "copy", "slides": 0, "slide_size": [13.33, 7.5]}
[2/3] 编辑/建页：按指令改并重算证据
   {"status": "success", "slides": 7, "mode": "build", "case_id": "tpl-02"}
[3/3] 导出：有渲染器就出 PDF
   {"mode": "unavailable", ...}
```

`TEMPLATE_MAP.json` 关键字段：

```json
{"mode": "supplied",
 "template_sha256": "…", "masters": 1, "layouts": 3,
 "layouts_used": [{"slide": 1, "layout": "Title Slide"},
                  {"slide": 2, "layout": "Title and Content"}],
 "copied_parts": 11, "copied_digest": "…",
 "deviations": []}
```

`PAGE_AUDIT.json` 里每一页都有 `layout` / `placeholders` / `size_pt` / `figure`：

```json
{"slide": 3, "role": "approach", "layout": "Title and Content",
 "placeholders": [{"type": "title", "idx": 0, "size_pt": 28},
                  {"type": "body", "idx": 1, "size_pt": 18}],
 "figure": {"aspect_ratio": 1.0, "pixels": [400, 200]}}
```

想直接看"加载与不加载差多少"，跑：

```bash
python3 resources/ab.py --input case-template --out ab
cat ab/AB.md
```
