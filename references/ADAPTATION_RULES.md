# templatefit 适配规则与实现细节

本文件是 `SKILL.md` 的细节展开。所有规则都由脚本执行并写入报告，不需要人工改 `deck.pptx`。

## 1. 模板继承

- 用 `Presentation(模板)` 打开目标模板，删除模板自带示例页，再 `add_slide(模板版式)` 生成每一页；不重建母版、版式、主题。
- 审计逐字节比对 `ppt/slideMasters/*`、`ppt/slideLayouts/*`、`ppt/theme/*`，记录 `parts_checked` / `parts_unchanged` / `modified_parts`。
- 逐页核对占位符 `idx/type` 是否存在于所用版式；同版式标题框几何须一致。
- `.potx` / `.ppsx` 只改 `[Content_Types].xml` 中主部件 content type，生成 `work/template_compat.pptx` 工作副本；母版/版式/主题逐字节不变，`template_profile.json` 记录原路径/哈希与工作副本路径。

## 2. 版式选择（`templatefit_extract.choose_layouts`）

| 页类型 | 版式 |
|---|---|
| 封面（`kind=title`） | 模板标题版式（CENTER_TITLE + SUBTITLE） |
| 结尾页（`kind=closing`，或最后一页为 conclusion/summary/thanks/结论/总结/致谢且无图） | 模板真实封面版式（与首页同版式） |
| 章节页 | 章节版式（名称含 section/章节） |
| 密集文本（无图、≥5 条要点或按 14 pt 估算超单栏；图表+要点也用） | 模板双栏内容版式（两个 BODY/OBJECT 占位符） |
| 宽图且无要点（宽高比 ≥1.75） | 标题+内容版式（避免 Picture with Caption 的大片空白） |
| 其余 | 标题+内容版式 |
| 模板有语义版式（conclusion/agenda/references） | 非结尾页的结论/目录/参考文献优先语义版式 |

版式缺失时按内容类型逐级回退，并写 `adapt_report.layout_actions` 与 `layout_report`。每页 `layout` 都必须是模板中真实存在的版式名。

## 3. 按占位符真实盒量字（Pillow + 实际字体）

实现位于 `templatefit_extract.py`：

- `template_text_metrics(prs)` 从 master `p:txStyles` 读标题/正文/其他默认字号、正文各级 `marL` 缩进、`spcBef` 段前距；`layout_placeholder_points(prs)` 读各版式占位符的 `a:lvl1pPr/a:defRPr/@sz` 覆盖值（如 Two Content 正文 28 pt，而 Title and Content 继承 32 pt）。
- `pick_font_for_text()` 优先主题字体（标题用 majorFont、正文用 minorFont；含 CJK 时同时考虑 `ea` 字体）。用 `fontTools` 读取字体 cmap 检查所需字符是否齐全；主题字体缺字形时依次尝试 CJK/拉丁回退栈，选第一个能覆盖全部字符的已安装字体，并把 `glyph_fallback` 写入 `adapt_report.layout_actions`（渲染阶段再由 font plan 写 run 级回退）。
- `_measure_paragraphs()` 用 `PIL.ImageFont.truetype` 以实际字体文件按 pt 加载，逐段用 `_wrap_tokens_pil` 以可用宽度（占位符宽 − 0.2 in，减正文 `marL` 缩进）折行，行高取字体 ascent+descent 与 `1.2*pt` 的较大值，按 `spcBef` 加段前距；高度不超过盒内可用高（占位符高 − 0.1 in）的 96% 才算放下。
- `_fit_items_into_box()` 的固定顺序：
  1. 继承字号能放下 → 不动；
  2. **精简文字**：`simplify_text()` 去掉括号/方括号内的统计细节（`n=`、`p<`/`p=`、`95% CI`、`±`、`s.d.`、`SEM`、`IQR`、置信区间、标准差、标准误、样本量、显著性、`[*#†‡]`），保留 `(Figure 1)`/`(图 2)` 这类图表引用；合并相邻重复措辞、重复句；被删原文写入讲稿备注（`[精简前]` / `[Original wording]`）；
  3. **降字号**：在 `[floor, max]` 内从大到小找第一个能放下的整数 pt；正文/副标题硬下限 **12 pt**，标题下限 **24 pt**；写入 `slide.font_sizes`，`adapt_report` 记 `font_reduced`；
  4. **换版式**：`choose_layouts` 对候选版式（单栏↔双栏）在副本上重试；都放不下才用最终候选；
  5. **移备注**：仍放不下时从末尾整条移入讲稿备注（`overflow_moved_to_notes`），单条过长时按句子边界截断、余下进备注；原文不丢。
- 标题特殊处理：先做统计细节/重复措辞精简；再在自然边界（`：`、`: `、` — `、` - `、` | `、`，`、`, `、`；`、`; `）尝试缩短并比较字号收益——若缩短能把字号抬高 ≥2 pt 且保留 ≥50% 字符则采用，否则保留完整标题并降字号；都不行才在 24 pt 截断加 `…`。任何标题变化都把完整标题写入备注（`[完整标题]` / `[Full title]`）。
- 双栏版式：按条数均分到两个内容占位符（第二栏写入 `slide.placeholders[idx]`），每栏独立量字/精简/降字号/移备注；两栏最终用较小的字号以保持视觉一致。
- 正文每一条的 `level` 参与缩进（master `bodyStyle` 各级 `marL`）。

## 4. 图片与图注

- 起始稿图片逐张写入 `work/figures/`；起始稿有 crop 时先用 Pillow 拍平为真实像素图（`work/figures/`），不把 crop 带进成稿。
- 同页多图优先用 Pillow 等比合成一张面板（保留每张比例）；Pillow 不可用时保留最大一张，其余记入 `skipped_images`。
- 放入模板时按容器等比 contain，`crop_*` 全部归零；`build_manifest.images` 和 `layout_report.layout_checks.images` 记录源像素、显示比例、源比例、裁剪、是否变形。
- 图注放在图片下方（`FigureCaption` 文本框或版式自带的图注占位符），不压图、不压页脚；`_fit_caption()` 在 9.5/9.0/8.5/8.0 pt 中选能放下的最大字号，必要时在页脚安全区内增高文本框，并同步 manifest bbox。
- 表注/图表注同样放在对象下方；`caption_overlaps_visual` / `caption_not_below_visual` / `caption_overlaps_footer` 在质量审计中检查。

## 5. 表格

- `_table_column_widths()` 按每列最大文本显示宽度（CJK 记 2、拉丁记 1，加 2 内边距）比例分配总宽，带最小列宽 0.55 in，小列不足时从富余列按比例回补。
- 字号在 14/13/12/11/10/9 pt 中选能容纳全部行高的最大值；用 Pillow 真实字体按列宽折行计算行高；极端时按比例压缩行高但不低于 0.18 in。
- 表格顶对齐于内容区上方（不再垂直居中留出大空白）；表注紧跟表下方。
- 空单元格/短表也保留表头加粗；`build_manifest.table.col_widths_in` 记录实际列宽。

## 6. 图号、表号与引用

- 图注编号按“来源锚点 > 论文图注索引 > 可见图注 > 出现顺序”裁决；与来源冲突且可判定时纠正并同步正文/标题/讲稿引用。
- 同一编号指向不同图片时后出现者自动重编号（`Figure 1` → `Figure 2`）并同步该页引用；图片相同视为续页不误改。
- 指向不存在的编号且论文也没有时，改指本页图注并记录；无法落地的引用进入 `layout_report.figure_numbering.unresolved_references`。
- 表格/原生图表用同一套规则。

## 7. 全册一致性（`templatefit_batch.py`）

- 页码：封面跳过（`skip_cover`），其余页加 `a:fld type="slidenum"` 文本框（9 pt、右下、与来源条同高），缓存值即当前页号。
- 来源条：底部左，宽度 = 页宽 −1.9 in（给页码让位）；先全册测宽，统一选 8.5 / 8.0 / 7.5 pt 中能容纳所有来源条的最大字号，统一高度（单行 0.24 in / 双行 0.38 in）；`batch_report.source_style` 记录。
- 图注框：统一 9.5→8.0 pt 阶梯；`manifest.text_targets` 的 bbox 同步更新。
- 第 3 页之后标题/来源/页码齐全；同版式标题几何一致；`batch_consistency` 逐项核对。
- 新增图注/来源条/页码文本框显式设置尺寸；占位符内只写字号（不覆盖主题字体/颜色/加粗）。

## 8. 字体与字形覆盖

- `build_font_plan()`：用 `fc-list`（或 `render_check._available_fonts`）探测主题 major/minor latin/ea 字体是否安装；缺失则按衬线/无衬线、拉丁/CJK 回退栈选已安装字体，写入 `fallbacks`。
- `_glyph_coverage()`：对角色字体文件用 `fontTools` cmap 检查全册所有非空白字符（CJK 角色查 CJK/全角，拉丁角色查拉丁字符）；缺字形时选能覆盖的回退字体，写入 `glyph_fallbacks`（含 `missing`、`fallback`、`reason`）。
- `apply_font_plan()`：`--font-policy auto` 时把 `fallbacks`/`glyph_fallbacks` 写到受影响的 run（标题用 major、其余用 minor；CJK run 写 `a:ea`，保持 `a:ea` 在 `a:latin` 之后的 schema 顺序）和表格单元；`theme` 策略不改写，只报告。
- 主题部件（`theme1.xml`）始终不改；`font_plan.json` 记录 `applied_runs`、`note` 与 `coverage`；缺字形回退写入 `result.json.limitations`。导出后 `export_check.fonts` 区分 `planned_fallback`、`installed_but_unused` 与未计划替换。

## 9. 导出与回读

- `render_deck()` 调 LibreOffice 导出 `preview.pdf`，PyMuPDF/pdftoppm 生成逐页 PNG 与 `contact-sheet.png`；无 LibreOffice 时 `render_report.status=not_run/unavailable`，不伪造。
- `audit_deck()` 用 `render_check` 回读 PDF：页数=幻灯片数、PNG 数量、请求字体 vs PDF 实际字体、PDF 图片数量与显示比例、PDF 文本是否缺失计划文本、`_spatial_checks` 逐文本框检查 bbox 溢出（CJK 收尾标点悬挂豁免）、`_quality_checks` 检查提示语残留/空占位符/图注位置/图文重叠/页脚重叠。
- `templatefit_audit.layout_audit()` 汇总成 `layout_report.md/.json` 并合并进 `result.json`。

## 10. 缺料与异常

- 无目标模板：用起始稿自身母版/版式自适配，`template_origin=starting_deck_self`，照常逐字节审计。
- 无起始稿：从论文标题/摘要/方法/结果/局限/结论拼最小骨架页（按固定页数取舍，结论优先）。
- 无论文：来源写“起始稿页 N（未找到论文页锚点）”，不编造页码；文本/Markdown 论文用 `Sec. N` 章节锚点。
- 页数超限：优先把纯文本页合并进前一页的讲稿备注；页数不足不补造页面，标 `partial` 并写 `limitations`。
- 模板提示语（“单击此处添加文本 / Click to add text / Click to edit Master …”）在构建时清除，空占位符删除；审计统计残留数量。
- 输出契约字段按声明类型落盘：字符串给路径/状态，对象/数组给结构化报告，无法映射的列入 `contract_unresolved`。

## 11. 依赖与降级

- 必需：Python 3.10+、`python-pptx`、`lxml`。缺失时 `adapt` 明确报错并写 `status=failed` 的 `result.json`。
- 推荐：LibreOffice（`soffice`/`libreoffice`）、PyMuPDF/pypdf/pdftotext、pdftoppm、Pillow、fontTools、fc-list。
- 缺失时逐项降级并写入 `result.json.limitations`、`layout_report.json`、`font_plan.json`；不伪造 PDF、字体状态或图片检查结果。

## 12. 适用边界

- 只处理 `.pptx/.potx` 静态版式与内容适配；不处理动画、SmartArt、宏、嵌入对象、视频、加密文档。
- 扫描版论文不做 OCR；SVG/EMF/WMF 不直接嵌入（记录 `skipped_images`）；Sankey/网络图/热图只保留起始稿原图。
- 多图并排为等比合成面板，无法保留每张独立可编辑；不保证 PowerPoint 桌面版逐像素一致。
