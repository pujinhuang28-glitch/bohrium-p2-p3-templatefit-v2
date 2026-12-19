# 验证记录：自检、四例、字体与基线对照

本文件只记录**本机实际运行**的结果，不是官方分数。全部命令使用 `PYTHONDONTWRITEBYTECODE=1`，不产生 `__pycache__`。

## 1. 环境

- Windows 11；Python 3.11.16；python-pptx 1.0.2；Pillow 12.3.0；PyMuPDF 1.28.2；fontTools 已安装；LibreOffice 26.x（`soffice`）；`fc-list` 可用。
- 本机 `fc-list` 来自 MiKTeX；Linux 评测容器未实测。

## 2. 一条命令与分步复跑

```bash
# 默认路径：build = prepare + adapt + finalize
python /skills/weekly-skill/scripts/templatefit.py build --input /input --work /app/work --out /app/output

# 分步复跑（与 build 等价）
python /skills/weekly-skill/scripts/templatefit.py prepare --input /input --work /app/work --out /app/output
python /skills/weekly-skill/scripts/templatefit.py adapt --work /app/work --out /app/output
python /skills/weekly-skill/scripts/templatefit.py finalize --work /app/work --out /app/output

# 单模块复跑
python /skills/weekly-skill/scripts/templatefit_extract.py --work /app/work --out /app/output
python /skills/weekly-skill/scripts/templatefit_batch.py --work /app/work --out /app/output --font-policy auto
python /skills/weekly-skill/scripts/templatefit_audit.py --work /app/work --out /app/output

# 无 Skill 基线对照（验证用，非默认路径）
python /skills/weekly-skill/scripts/templatefit_baseline.py --input /input --work /app/work_base --out /app/output_base
python /skills/weekly-skill/scripts/templatefit_baseline.py --input /input --work /app/work_base --out /app/output_base \
  --skill-out /app/output
```

## 3. 脚本 `--self-test`（全部退出码 0）

| 脚本 | 结果 |
|---|---|
| `templatefit.py` | 3 passed, 0 failed（含 `build` 端到端，渲染跳过） |
| `templatefit_extract.py` | 4 passed, 0 failed |
| `templatefit_batch.py` | 3 passed, 0 failed |
| `templatefit_audit.py` | 3 passed, 0 failed |
| `make_cases.py` | 4 passed, 0 failed |
| `skill_common.py` | 5 passed, 0 failed |
| `paper_ingest.py` | 5 passed, 0 failed |
| `deck_build.py` | 3 passed, 0 failed |
| `deck_edit.py` | 5 passed, 0 failed |
| `chart_util.py` | 5 passed, 0 failed |
| `render_check.py` | 5 passed, 0 failed |
| `templatefit_baseline.py` | 1 passed, 0 failed |

合计 46 项，0 failed，全部 exit 0。

## 4. 四组合成数据走 `build`（`selftest_data/`）

数据由 `make_cases.py --out selftest_data --variant all` 生成（regular / boundary / missing / deckless，合成数据，不是官方案例）。产物在 `work/P3/runs_v2/<variant>/{work,out}`。

| 案例 | status / layout | errors+warnings | 页数 | 模板部件 | 模板版式 | 溢出页 | 图片拉伸 | 空占位符/提示语/图注/图文重叠 | PDF 页 | 耗时 |
|---|---|---:|---:|---|---|---:|---:|---|---:|---:|
| regular | complete / pass | 0 + 0 | 6 | 13/13 | 6/6 | 0 | 0 | 0/0/0/0 | 6 | 4.14 s |
| boundary | partial / pass_with_warnings | 0 + 2 | 5 | 13/13 | 5/5 | 0 | 0 | 0/0/0/0 | 5 | 4.36 s |
| missing | partial / pass_with_warnings | 0 + 10 | 4 | 14/14 | 4/4 | 0 | 0 | 0/0/0/0 | 4 | 3.80 s |
| deckless | partial / pass_with_warnings | 0 + 4 | 5 | 13/13 | 5/5 | 0 | 0 | 0/0/0/0 | 5 | 3.73 s |

- `regular`：6 页，标题字号 43/41/35 pt；图注 9.5 pt、来源条 8.5 pt；`contract_unresolved=[]`。
- `boundary`：标题由 Pillow 实测后缩短（从超长原标题到 30 pt 版本）并把完整标题写入讲稿；8 条要点按 4+4 分到双栏，正文 21/23 pt（未低于 12 pt）；同页两图合成为 2445×630 等比面板（显示比例 3.8807 vs 源 3.881）；表格 4 列按内容比例 [2.152, 3.326, 1.957, 1.565] in；来源条全册 8.5 pt / 高 0.24 in；结尾页使用 Title Slide 封面版式。
- `missing`：无模板 → 用起始稿自身母版/版式（14/14 部件未改）；重复 `Figure 1` 改为 `Figure 2`；`crop` 全 0；空占位符 0。
- `deckless`：无起始稿 → 论文骨架 5 页（按约束舍弃 Limitations 并记录）；结尾页封面版式；无图注压图问题。

**人眼检查**：已查看四例的 `preview/contact-sheet.png` 以及 regular slide-06、boundary slide-02/03/04、missing/deckless 全册缩略图。可见：封面与结尾页同为模板封面版式；正文无溢出/截断；图注在图下方不压图；表格顶对齐、列宽随内容；无“单击此处添加文本”等提示语、无空占位符、无豆腐块。这里只用于确认渲染观感，不代替机器审计。

## 5. 字体与模板专项（v2 复跑）

| 用例 | 构造 | 结果（实际读数） |
|---|---|---|
| 缺主题字体 `fontcase` | regular 模板 minor 字体改为不存在的 `MissingFontXYZ` | `status=complete`，`layout=pass`，0 error / 0 warning；`font_plan.fallbacks.minor_latin = MissingFontXYZ → Arial`，15 个 run 写显式回退，PDF 字体 `planned_fallback`，未计划替换 0；13/13 模板部件未改 |
| CJK 缺字形 `tofucase` | 把 boundary 模板 theme 的 `ea` 字体改为已安装但无 CJK 字形的 `Arial` | `layout=pass_with_warnings`，0 error；`glyph_fallbacks` 记录 `major_ea`/`minor_ea: Arial → Noto Sans SC`（缺 100+ CJK 字形），28 个 run 写 `a:ea` 回退；`result.json.limitations` 记录字形回退；渲染页无豆腐块；13/13 部件未改 |
| `.potx` 模板 `potxcase` | 把 regular 模板改为真正 template content type | `status=complete`，`layout=pass`，0/0；自动生成 `work/template_compat.pptx`（只改主部件 content type），13/13 模板部件一致，6/6 页用模板版式，`sources` 记录原 `.potx` 哈希 |

## 6. 与无 Skill 基线对照（同输入、同模板、同页数）

**基线定义**（`scripts/templatefit_baseline.py`）：不使用任何适配逻辑。打开模板、清空示例页，把起始稿标题/正文/图片按模板默认标题/标题+内容版式以继承字号直接贴入；不精简、不降字号、不修图片比例（图片填满内容矩形）、表格等宽、不补图注/来源条/页码/字体计划、不删空占位符。随后用同一套回读函数测量缺陷。

`regular`（6 页，同论文同模板）：

| 指标 | 基线（无 Skill） | 本 Skill（build） |
|---|---:|---:|
| 页数 / PDF 页数 | 6 / 6 | 6 / 6 |
| 溢出页数 | 3 | 0 |
| 图片拉伸 | 1 | 0 |
| 图片裁剪 | 0 | 0 |
| 空占位符残留 | 2 | 0 |
| 模板提示语残留 | 0 | 0 |
| 字体未计划替换 | 0 | 0 |
| 字体计划回退 run | 0 | 0 |
| 耗时 | 3.38 s | 4.14 s |

其余案例（同表口径）：

| 案例 | 页数 | 溢出页（基线→build） | 图片拉伸（基线→build） | 空占位符（基线→build） | 未计划字体替换（基线→build） | 计划回退 run（基线→build） | 耗时（基线→build） |
|---|---:|---|---|---|---|---|---|
| boundary | 5 | 3 → 0 | 2 → 0 | 2 → 0 | 1 → 0 | 0 → 0 | 3.39 s → 4.36 s |
| missing | 4 | 0 → 0 | 3 → 0 | 2 → 0 | 0 → 0 | 0 → 0 | 3.19 s → 3.80 s |
| fontcase | 6 | 3 → 0 | 1 → 0 | 2 → 0 | 1 → 0 | 0 → 15 | 3.82 s → 4.54 s |
| tofu | 5 | 1 → 0 | 2 → 0 | 2 → 0 | 1 → 0 | 0 → 28 | 3.70 s → 5.21 s |

- 基线没有加图注/来源条，所以“图注压图=0”不是基线的优势；本 Skill 是在多做了图注、来源条、页码与字体计划的前提下仍保持 0 溢出/0 拉伸/0 空占位符。
- 基线耗时只包含“贴入 + 渲染 + 同一套测量”；本 Skill 耗时是 `build_report.elapsed_seconds`（prepare+adapt+finalize 全部，含模板/论文解析、实测排版、字体 plan、双重审计与回读）。本机 wall-clock 随机器负载有波动，表中的值来自同一次最终运行。
- 基线脚本还会写 `baseline.pptx`、`baseline_metrics.json`、`baseline_manifest.json`、`baseline_render_report.json`、`comparison.md/.json`；不属于提交包。

## 7. 提交包自检

- `kit/selfcheck.py work/P3/submission` → **0 ERROR / 0 WARN**（13 项检查全过；22 个文本文件，最大 117 KB，总计 0.86 MB）。
- `GITHUB_URL.txt` 沿用 v1 已有文件（未新建、未修改）；所有文件为文本类扩展名；无 `__pycache__`、无 `.pyc`、无软链接、无 `.git`。

## 8. 未验证 / 不声称

- 未在官方 3 个固定案例上运行；没有官方分数、排名或与平台基线的对照。
- 未在 Linux 评测容器实测；未在 Microsoft PowerPoint 桌面版逐页放映验证（以 LibreOffice 渲染回读为准）。
- 字体回退只保证“已安装字体与 PDF 实际字体一致并记录”，不保证回退前后字形宽度完全相同。
- 复杂动画、SmartArt、嵌入对象、扫描版 PDF、SVG/EMF 图片不在已验证范围。
