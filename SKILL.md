---
name: templatefit
description: "把已有学术演示稿（.pptx）整册套入真实 PowerPoint 模板（.pptx/.potx）：真实母版/版式/占位符继承、Pillow 实测行数适配（精简→降字号≥12pt→换版式）、图片等比不裁、图注在图下、表格列宽按内容、首页/结尾用模板封面版式、全册页码/来源条一致、缺字形字体回退；交付可编辑 .pptx、PDF/PNG、layout_report.md/.json 与 result.json。触发：给出初稿/待修改 .pptx 与模板 template.pptx/.potx，要求按模板重排、整册一致、修溢出/图号、导出 PDF 检查字体与图片；也适用于 case.json 含 template 与 starting_deck、或 task.md 要求论文套模板并逐页留证据。不适用于从零写综述、纯 HTML、科研绘图美化。"
---

# templatefit：学术 PPT 模板与格式适配

把已有初稿整册迁入真实模板：**版式来自模板、事实来自初稿、每处改动可回查**。全程离线。

## 默认路径（一条命令）

```bash
python /skills/weekly-skill/scripts/templatefit.py build --input /input --work /app/work --out /app/output
```

`build` = `prepare` + `adapt` + `finalize`，并写 `build_report.json`（各阶段耗时/摘要）。

**跑完先看：**

1. `/app/output/result.json`：`status`、`limitations`、`contract_unresolved`。
2. `/app/output/layout_report.md`（或 `.json` 的 `summary`）：`errors`、`warnings`、`text_overflow_slides`、`image_distortions`、`empty_placeholders`、`prompt_text_residue`、`caption_placement_issues`、`planned_font_fallbacks`。
3. `/app/output/preview/contact-sheet.png` 与 `slide-*.png`：成品实际页面。

分步复跑（等价，排查用）：

```bash
python /skills/weekly-skill/scripts/templatefit.py prepare --input /input --work /app/work --out /app/output
python /skills/weekly-skill/scripts/templatefit.py adapt --work /app/work --out /app/output
python /skills/weekly-skill/scripts/templatefit.py finalize --work /app/work --out /app/output
```

## 输入契约

| 位置 | 内容 | 说明 |
|---|---|---|
| `/input/case.json` | `case_id`、`materials`、`constraints`、`output_contract` | 无则用目录名；contract 字段尽量映射进 `result.json` |
| `/input/task.md` | 页数、听众、时长、语言、特殊要求 | “固定 N 页 / exactly N slides / 最多 N 页”等解析为约束 |
| 起始稿 `.pptx` | 内容与证据来源 | `materials.starting_deck` / 文件名含 start、draft、初稿、待修改，或除模板外的演示文件 |
| 目标模板 `.pptx/.potx` | 母版/版式/占位符/主题 | `materials.template` / 文件名含 template、模板、master、母版、`.potx`，或零页/页数更少 |
| 论文 `.pdf/.md/.txt/.docx` | 证据定位来源 | 可选；缺论文时来源退化为“起始稿页 N”并写入 `limitations` |

自动发现不对时：`prepare` / `build` 加 `--template <路径> --starting-deck <路径>`。

## 输出（`/app/output`）

- `deck.pptx`（母版/版式/主题逐字节同模板）、`preview.pdf`、`preview/slide-*.png`、`contact-sheet.png`。
- `layout_report.md/.json`、`result.json`、`qa_report.json`、`page_specs.json/.md`、`evidence_map.csv/.md/.json`、`speaker_notes.md`。
- `adapt_report.json`、`batch_report.json`、`font_plan.json`、`template_profile.json`、`build_manifest.json`、`chart_manifest.json`、`render_report.json`、`build_report.json`、`change_log.md`、`sources/`。

## 版式质量规则（细节见 `references/ADAPTATION_RULES.md`）

1. **真模板继承**：`Presentation(模板)` 打开、清示例页、`add_slide(模板版式)`；不重建母版/版式/主题。审计逐字节比对 `slideMasters/*`、`slideLayouts/*`、`theme/*` 并核对每页占位符 `idx/type`。
2. **版式选择**：封面 → 标题版式；**结尾页（结论/总结/致谢）→ 模板真实封面版式**；密集文本 → 双栏内容版式；宽图（≥1.75）→ 标题+内容版式；其余 → 标题+内容版式；缺版式逐级回退并记录。
3. **按真实盒子量字**：标题/要点用 **Pillow + 实际字体度量**在占位符可用宽高内估算行数。放不下依次：**精简文字**（去括号统计细节 `n=`/`p<`/`±`/`CI`、去重复措辞）→ **降字号**（正文/副标题 ≥12 pt，标题 ≥24 pt）→ **换版式** → 最后整条移入讲稿备注；原文保留在备注。
4. **图片**：逐张落盘、裁剪拍平、同页多图等比合成面板；放入模板按容器等比 contain，不拉伸、不裁切，`crop_*` 归零。
5. **图注/表注**：统一在对应图片/表格/图表**下方**、不压图、不压页脚；字号 9.5→8.0 pt，框高随文本调整。
6. **表格**：列宽按内容比例（带最小列宽），字号取能容纳的最大值（14→9 pt），顶对齐于标题下方。
7. **全册一致**：页码（封面跳过，`a:fld type="slidenum"`）、来源条（底部左、宽度 = 页宽 −1.9 in、字号全册统一 8.5/8.0/7.5 pt）、图注框与标题几何全册统一。
8. **模板提示语/空占位符**：清除“单击此处添加文本 / Click to add text / Click to edit Master …”，删除空占位符；渲染后审计空占位符、提示语残留、图注压图、图文重叠、文字 bbox 溢出、图片裁剪/拉伸。
9. **图号与引用**：来源锚点 > 论文图注索引 > 可见图注 > 出现顺序；可判定时纠正并同步引用；重复图号且图片不同自动重编号。
10. **字体与导出**：主题字体优先；缺主题字体 → run 级已安装回退并记 `font_plan.json`；有字体但缺字形（如 CJK）→ 覆盖字体回退并记 `glyph_fallbacks` 与 `limitations`，绝不出现豆腐块。导出后回读 PDF 页数/PNG、请求 vs 实际字体、图片数量/比例、缺失文本/溢出。
11. **缺料与异常**：无模板 → 用初稿自身母版/版式；无起始稿 → 从论文拼最小骨架；无论文 → 来源写“起始稿页 N（未找到论文页锚点）”；页数超限优先合并纯文本页进备注；不足不编造并标 `partial`。

## 常用选项（均在 `--help` 中）

```bash
# 显式模板/起始稿；保留主题字体；跳过渲染；更高 DPI
python /skills/weekly-skill/scripts/templatefit.py build --input /input --work /app/work --out /app/output \
  --template /input/template.pptx --starting-deck /input/starting_deck.pptx --font-policy theme --no-render --dpi 200

# 输入盘点（只读）
python /skills/weekly-skill/scripts/templatefit.py inspect --work /app/work
```

单模块复跑与无 Skill 基线对照命令见 `references/VERIFICATION.md`。

- `--font-policy` 取 `auto` 或 `theme`：`prepare` 记录，`adapt` 执行（未传沿用记录否则 `auto`），`finalize` 只记录。
- `build` / `finalize` 支持 `--dpi <int>`（默认 150）与 `--no-render`。
- 所有脚本支持 `--self-test`，主入口与模块支持 `--version`。

## 结果状态与处理（异常码详见 `references/RESULTS_AND_TROUBLESHOOTING.md`）

| 现象 | 含义 | 处理 |
|---|---|---|
| `status=complete` | 成稿、渲染、专项审计通过 | 直接交付 |
| `status=partial` | 缺料/文本论文/渲染不可用/页数不足等 | 读 `result.json.limitations` 与问题清单 |
| `text_overflow` / `rendered_text_missing` | 渲染后仍溢出/被裁 | 看 `overflow_detail`，改 `work/adapt_plan.json` 后重跑 `adapt` + `finalize` |
| `prompt_text_residue` / `empty_placeholder_residue` / `caption_*` | 提示语/空占位符/图注压图 | 重跑 `adapt`；检查模板版式与图片容器 |
| `font_substitution` / `layout_export_font_substitution` | 缺字体且无计划回退 | 用 `--font-policy auto` 重跑；看 `font_plan.json` |
| `image_distorted` / `layout_image_cropped` | 图片拉伸/裁剪 | 重跑 `adapt`；检查 `work/figures/` |
| `render_unavailable` / `slide_count_*` / `template_parts_modified` | 渲染/页数/模板异常 | 不伪造；装 LibreOffice 重跑或如实保留 `partial` |

## 依赖、自检与边界

- **必需**：Python 3.10+、`python-pptx`、`lxml`。**推荐**：LibreOffice、PyMuPDF/pypdf、pdftoppm、Pillow、fontTools、fc-list；缺失时逐项降级并写 `limitations`，不伪造结果。
- 自检（全部应退出码 0）：

```bash
python /skills/weekly-skill/scripts/templatefit.py --self-test
python /skills/weekly-skill/scripts/templatefit_extract.py --self-test
python /skills/weekly-skill/scripts/templatefit_batch.py --self-test
python /skills/weekly-skill/scripts/templatefit_audit.py --self-test
python /skills/weekly-skill/scripts/make_cases.py --self-test
python /skills/weekly-skill/scripts/skill_common.py --self-test
python /skills/weekly-skill/scripts/paper_ingest.py --self-test
python /skills/weekly-skill/scripts/deck_build.py --self-test
python /skills/weekly-skill/scripts/deck_edit.py --self-test
python /skills/weekly-skill/scripts/chart_util.py --self-test
python /skills/weekly-skill/scripts/render_check.py --self-test
python /skills/weekly-skill/scripts/templatefit_baseline.py --self-test
```

- 只做 `.pptx/.potx` 静态版式；不处理动画、SmartArt、宏、嵌入对象、视频、加密文档；不做 OCR；SVG/EMF/WMF 不直接嵌入（记 `skipped_images`）；多图并排为等比合成面板；不保证 PowerPoint 桌面版逐像素一致。
- `make_cases.py` 生成 4 组**合成**小案例（regular / boundary / missing / deckless，不是官方案例）；本机基线与四例验证见 `references/VERIFICATION.md` 与 `SUBMISSION.md`。
- 未在官方 3 个固定案例上运行，未产生官方分数；基线对照是本机同输入脚本实测。
