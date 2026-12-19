# SUBMISSION · P3 学术 PPT 模板与格式适配

作品：`templatefit`（把已有学术初稿整册套入真实 PowerPoint 模板，交付 `.pptx` + 真实 PDF/PNG + 版式检查报告 + 页级证据 + `result.json`）

## 好任务

科研组会、开题、答辩前常有一种“最后一公里”返工：手里有一份能讲但版式粗糙的初稿（`.pptx`），以及学院/课题组规定的真实模板（`.pptx` 或 `.potx`），需要把整册迁过去。难点不在“换一套配色”，而在于：

- 模板的母版、版式、占位符继承关系是否真的发生，而不是把模板截图当背景；
- 标题太长、正文太满时，按占位符真实盒子量字，先精简、再降字号、最后换版式，而不是把字号压到 8 pt；
- 图片等比、多图并排不丢图、图注在图下方且不压图、图号与正文引用一致；
- 表格列宽按内容比例、表格/图注不浮在大片空白里；
- 页脚、页码、来源条、标题位置、字号阶梯在**整册**统一，而不是只修前三页；
- 首页与结尾页使用模板真实封面版式，空占位符与“单击此处添加文本”等模板提示语清干净；
- 导出 PDF 后字体不被静默替换、缺 CJK 字形不出现豆腐块、图片不丢失，pptx 与 PDF 能逐页对照；
- 模板缺版式、占位符缺失、论文/初稿缺失、页数不符时，不崩溃也不编造。

真实的科研流程要求“改完能讲、能查、能复跑”。这道题把“模板套用 + 版式约束 + 字体颜色 + 图表适配 + 批量一致性 + 导出渲染”绑成一个协作任务，正是研究生与科研秘书日常最费时间、也最容易出错的环节。

## 好作品

`templatefit` 是一个离线、可复跑的 Agent Skill，入口 `SKILL.md`（9.7 KB / 115 行；细节在 `references/`）。默认只需要**一条命令**：

```bash
python /skills/weekly-skill/scripts/templatefit.py build --input /input --work /app/work --out /app/output
```

`build` = `prepare` + `adapt` + `finalize`，并写 `build_report.json`（各阶段耗时/摘要）。跑完先看 `result.json` 的 `status` / `limitations` / `contract_unresolved`，再看 `layout_report.md` 的问题清单与 `preview/contact-sheet.png`。三条命令仍保留为可分步复跑：

```bash
python /skills/weekly-skill/scripts/templatefit.py prepare --input /input --work /app/work --out /app/output
python /skills/weekly-skill/scripts/templatefit.py adapt --work /app/work --out /app/output
python /skills/weekly-skill/scripts/templatefit.py finalize --work /app/work --out /app/output
```

- **prepare**：自动识别 `case.json` / `task.md` / 目标模板 / 起始稿 / 论文；抽取论文文本与图表；记录模板母版/版式/占位符/主题与部件哈希；`.potx`/`.ppsx` 生成仅改主部件 content type 的 `.pptx` 工作副本；支持 `--template`、`--starting-deck` 显式覆盖。
- **adapt**：把起始稿抽成页级计划（图片落盘、裁剪拍平、多图等比合成、表格与原生图表重建、来源/讲稿/图注保留），按内容选模板真实版式（**结尾页使用模板真实封面版式**），用 Pillow + 实际字体度量做文字适配，调用模板生成成稿，再跑全册批处理（页码、来源条、图注框、字体/字形回退）。每处改动写入 `adapt_report.json` / `batch_report.json` / `font_plan.json` / `change_log.md`。
- **finalize**：LibreOffice 真实导出 PDF 与逐页 PNG/contact-sheet；用 `render_check` 与 `templatefit_audit` 两套审计回读：模板部件逐字节比对、逐页占位符继承、渲染溢出/缺文本、图片比例/裁剪、图注位置与图文重叠、空占位符/提示语残留、图表数据、图号与引用、全册批量一致性、PDF 字体（计划回退 vs 未计划替换）、PDF 图片数量与比例。产出 `layout_report.md/.json`、`result.json`、页级证据映射、讲稿、页级金标准与 `sources/` 复跑材料。

关键方法（v2 重点）：

1. **真模板继承**：始终 `Presentation(模板)` 打开、清除示例页、`add_slide(模板版式)` 写内容；不重建母版/版式/主题。审计逐字节比对模板部件（`regular`/`boundary` 13/13、`missing` 14/14），并核对每个占位符 `idx/type` 是否存在于所用版式。
2. **真实盒子量字**：`templatefit_extract.py` 从 master `txStyles` 读标题/正文/其他字号、各级 `marL`、段前距，从版式占位符读 level-1 字号覆盖（例如 Two Content 正文 28 pt）；用 `PIL.ImageFont.truetype` 加载主题字体文件（缺字形时用 `fontTools` cmap 选能覆盖的已安装字体），逐段折行算行高。放不下严格按顺序：**精简文字**（去括号统计细节 `n=`/`p<`/`±`/`CI`、去重复措辞，原文进备注）→ **降字号**（正文/副标题 ≥12 pt、标题 ≥24 pt）→ **换版式**（单栏↔双栏）→ 最后整条移讲稿备注。`adapt_report.layout_actions` 记录 `text_simplified` / `font_reduced` / `title_shortened` / `two_column_reflow` / `overflow_moved_to_notes`。
3. **版式与观感**：首页与结尾页都用模板 `Title Slide` 封面版式；表格列宽按内容显示宽度比例分配（`boundary` 为 [2.152, 3.326, 1.957, 1.565] in）并顶对齐于标题下方；图注/表注统一在对象下方、不压图不压页脚；所有图片按容器等比 contain、`crop_*` 归零；全册来源条统一 8.5/8.0/7.5 pt 与高度，页码统一 9 pt 右下，封面跳过页码。
4. **清理与质量审计**：构建时清除“单击此处添加文本 / Click to add text / Click to edit Master …”等提示语并删除空占位符；渲染后由 `render_check._quality_checks` 检查 `prompt_text_residue`、`empty_placeholder_residue`、`caption_overlaps_visual`、`caption_not_below_visual`、`caption_overlaps_footer`、`image_text_overlap`，连同原有 `text_overflow`、`rendered_text_missing`、`image_distorted`、`image_cropped` 一起进入 `layout_report.json` 与 `result.json`。
5. **字体与字形**：主题字体优先；`fc-list` 探测缺失主题字体 → 受影响的 run 写显式已安装回退并记 `font_plan.json`（`planned_fallback`，未计划替换 0）；主题字体存在但缺 CJK/特殊字形 → `glyph_fallbacks` 选覆盖字体并写 `a:ea` 回退，同时在 `result.json.limitations` 记录，绝不出现豆腐块；主题部件不改。
6. **图表/图片/图号**：图片按容器等比 contain，不拉伸不裁切；同页多图用等比合成面板保留全部；原生图表读出数据落 CSV 再重建为可编辑图表并显示数据标签；图注编号按来源锚点 → 论文图注索引 → 可见图注 → 出现顺序裁决，可判定时纠正并同步引用，重复编号且图片不同则自动重编号。

适用条件：`case.json` + `task.md` + 起始稿 `.pptx` + 目标模板 `.pptx/.potx`（论文可选，PDF/MD/TXT/DOCX 均可）。也支持无起始稿（从论文拼骨架）、无模板（用初稿自身版式自适配）、无论文（来源退化为起始稿页并如实标注）、固定页数（纯文本页合并进备注；不足不编造）。

限制：不处理动画、SmartArt、宏、嵌入对象、视频、加密文档；不做 OCR；SVG/EMF/WMF 不直接嵌入；不保证 PowerPoint 桌面版逐像素一致；具体见 `SKILL.md` 与 `references/ADAPTATION_RULES.md`。

## 好效果

以下全部是**在本机实际运行**的结果，不是官方分数或平台白板对照。官方 3 个固定案例由平台运行，作者未接触；没有平台得分。

### 1. 四组自造小数据的完整流程（走 `build`；本机 Windows 11 / Python 3.11.16 / python-pptx 1.0.2 / Pillow 12.3.0 / PyMuPDF 1.28.2 / LibreOffice 26.x / fontTools）

| 案例 | 构造 | 跑完结果（实际读自 `result.json` / `layout_report.json` / `build_report.json`） |
|---|---|---|
| `regular`（常规） | 英文 16:9 模板（Cambria/Calibri，带 1 张模板示例页）+ 起始稿 6 页：封面、问题、方法、原生柱图、宽图、结论；论文为 2 页 PDF | `status=complete`，`layout=pass`，**0 error / 0 warning**；6 页；模板部件 **13/13 未改**；6/6 页使用模板版式；PDF 6 页 / PNG 6 张；标题 43/41/35 pt；图注 9.5 pt、来源条 8.5 pt；溢出 0、图片拉伸 0、空占位符 0、提示语 0、图注问题 0；`contract_unresolved=[]`；耗时 4.14 s |
| `boundary`（边界） | 中文 4:3 模板 + 5 页起始稿（超长标题、8 条密集要点、同页 2 张图、图注写“图 3”但来源是“图 2”、1 页缺来源、1 页缺讲稿、6×4 表格）；论文为 Markdown | `status=partial`（文本论文抽取 status=partial），`layout=pass_with_warnings`，**0 error / 2 warning**；5 页；**13/13 部件未改**；标题由 Pillow 实测与自然边界缩短（30 pt，完整标题入讲稿）；8 条要点按 **4+4** 分到双栏，正文 21/23 pt；2 张图合成为 1 张等比面板（2445×630，显示比例 3.8807 vs 源比例 3.881）；图注自动由“图 3”纠正为“图 2”；表格 4 列按内容比例；来源条全册 8.5 pt；结尾页用模板封面版式；PDF 5 页 / PNG 5 张；溢出 0、图片拉伸 0、空占位符 0、提示语 0、图注问题 0；耗时 4.36 s |
| `missing`（缺失/异常） | 只给 4 页起始稿：无模板、无论文、含 0.35 in 小图标、两个不同图片都标 `Figure 1`、来源写 `p. 9` | `status=partial`（无论文，抽取 failed），`layout=pass_with_warnings`，**0 error / 10 warning**；4 页；用初稿自身母版/版式自适配，部件 **14/14 未改**；重复图注自动把后一个 `Figure 1` 改为 `Figure 2` 并同步引用/来源；小图标被跳过并记录；无论文时来源写“起始稿页 N（未找到论文页锚点）”，未编造页码；PDF 4 页 / PNG 4 张；溢出 0、图片拉伸 0、空占位符 0；耗时 3.80 s |
| `deckless`（无起始稿） | 只有 4:3 模板 + Markdown 论文 | `status=partial`（文本论文），`layout=pass_with_warnings`，**0 error / 4 warning**；5 页（标题+摘要/方法/结果/结论，按固定 5 页舍去 Limitations 并记录）；结尾页用模板封面版式；PDF 5 页 / PNG 5 张；溢出 0、空占位符 0；耗时 3.73 s |

补充实测（走 `build`）：

- **缺失主题字体（fontcase）**：把 `regular` 模板 minor 字体改成不存在的 `MissingFontXYZ` 后重跑：`status=complete`，`layout=pass`，0/0；`font_plan.fallbacks.minor_latin = MissingFontXYZ → Arial`，15 个 run 写显式回退，PDF 字体 `planned_fallback`，**未计划替换 0**；13/13 部件未改。
- **CJK 缺字形（tofucase）**：把 `boundary` 模板 theme 的 ea 字体改成已安装但无 CJK 字形的 `Arial` 后重跑：`layout=pass_with_warnings`，0 error；`font_plan.glyph_fallbacks` 记录 `major_ea`/`minor_ea: Arial → Noto Sans SC`，28 个 run 写 `a:ea` 回退；`result.json.limitations` 记录回退原因与数量；渲染页无豆腐块；13/13 部件未改。
- **`.potx` 模板（potxcase）**：把 `regular` 模板改成真正的 template content type 后重跑：自动生成 `work/template_compat.pptx`，`status=complete`，`layout=pass`，13/13 模板部件一致，6/6 页使用模板版式，`layout_report` 同时记录原 `.potx` 路径/哈希与工作副本路径。
- **自检**：12 个脚本的 `--self-test` 全部退出码 0，合计 **46 项，0 failed**（3+4+3+3+4+5+5+3+5+5+5+1）。
- **人眼检查**：四例的 `preview/contact-sheet.png` 与 representative 单页（regular slide-06 结尾页、boundary slide-02 双栏、slide-03 图、slide-04 表、missing/deckless 全册）均已查看；可见封面/结尾同用模板封面版式、正文无溢出、图注在图下方、表格顶对齐且列宽随内容、无空占位符/提示语/豆腐块。
- **提交包自检**：`kit/selfcheck.py work/P3/submission` → 见 `DONE-v2.md` 的最终读数（目标 0 ERROR）。

### 2. 与“只改前三页/换配色”相比的可验证差异

- 模板继承不是自述：`layout_report.json.template_inheritance` 给出逐字节哈希与逐页占位符 `idx:type`；`regular` 13/13、`boundary` 13/13、`missing` 14/14。
- 溢出处理不是压字号：`boundary` 的标题/要点由 Pillow + 实际字体度量判定，标题先缩短再定字号、要点分两栏后降到 21/23 pt（≥12 pt），完整原文保留在讲稿与 `adapt_report`；`layout_report.layout_checks.overflow_slides=[]`。
- 图片不是拉伸：`layout_report.layout_checks.images` 逐张给出源像素、显示比例、源比例、裁剪与是否变形；`boundary` 合成面板 3.8807 vs 3.881，`regular` 1.9998 vs 2.0；全部 `crop_max=0`。
- 图号不是“看起来对齐”：`boundary` 自动把“图 3”纠正为来源锚点“图 2”；`missing` 把重复的 `Figure 1` 改为 `Figure 2` 并同步引用；`layout_report.figure_numbering` 列出每个图注与引用是否落地。
- 导出的不是“应该没问题”：`export_check` 给出 PDF 页数/PNG 数量、请求字体 vs PDF 实际字体、planned/unplanned、PDF 图片数量与逐张显示比例、缺失文本/溢出页；四例 PDF 页数与幻灯片一致。
- 模板提示语/空占位符不是“看不见就行”：`result.json.layout_report.empty_placeholders=0`、`prompt_text_residue=0`、`caption_placement_issues=0`，对应 `qa_report.json.checks.quality.summary`。

### 3. 尚未验证/不声称的事

- 未在官方 3 个固定案例上运行；没有官方分数、排名或与基础 Agent 的白板对照。
- 未在 Linux 评测容器实测；未在 Microsoft PowerPoint 桌面版逐页放映验证（本机以 LibreOffice 渲染回读为准）。
- 字体回退只保证“已安装字体与 PDF 实际字体一致并记录”，不保证回退前后字形宽度完全相同。
- 复杂动画、SmartArt、嵌入对象、扫描版 PDF、SVG/EMF 图片不在已验证范围。

## 与评分维度的对应

> 维度名与分值按 P3 题面：实际效果 40 / 使用增益 25 / 创新增益 15 / 可靠体验 10 / 生态贡献 10。证据均指到本提交包内文件与本机实测数字（详见 `references/VERIFICATION.md`）。

### 实际效果（40 分）

1. **真模板 + 可编辑 + 导出齐备**：`build` 在 regular / boundary / missing / deckless 四例全部产出可打开的 `deck.pptx`、真实 `preview.pdf`（6/5/4/5 页）、逐页 PNG 与 `contact-sheet.png`；模板母版/版式/主题逐字节一致（13/13、13/13、14/14、13/13），4/4 例 `status` 为 `complete/partial` 且 `layout` 无 error（见 `references/VERIFICATION.md` 第 4 节）。
2. **内容—版式—证据对齐**：`result.json` 逐页记录 `title/claim/source/numbers/evidence`；`page_specs.json`、`evidence_map.csv/.md/.json`、`speaker_notes.md` 可逐页回查；`layout_report.json.figure_numbering`、`batch_consistency`、`export_check` 分别验证图号/引用、全册页码/来源条与 PDF 渲染一致。
3. **版式质量硬指标**：四例 `text_overflow_slides=[]`、`image_distortions=0`、`image_cropped=0`、`empty_placeholders=0`、`prompt_text_residue=0`、`caption_placement_issues=0`、`image_text_overlaps=0`；`layout_report.md` 第 2 节直接列出这些读数。

### 使用增益（25 分）

1. **质量增益（同输入对照）**：`regular` 同模板同 6 页，基线（不加载 Skill 直接贴原文）溢出 3 页、图片拉伸 1 张、空占位符 2 个；`build` 后 0 / 0 / 0。`boundary` 基线 3 页溢出、2 张拉伸、2 个空占位符，`build` 后 0 / 0 / 0（见下节基线对照表）。
2. **效率增益**：默认从三条命令压到**一条 `build`**；四例 3.73–4.54 s 内完成解析、实测排版、字体 plan、渲染、双重审计与报告；人工零改文件即可交付；`build_report.json` 给出 prepare/adapt/finalize 分阶段耗时。
3. **增益可验证**：`scripts/templatefit_baseline.py` 是随包的可复现无 Skill 基线（同输入、同模板、同页数、同一套回读函数），输出 `baseline_metrics.json` 与 `comparison.md`；基线缺陷数与 `build` 结果同机对比，不用自述代替。

### 创新增益（15 分）

1. **新增能力**：按占位符真实盒子 + 实际字体度量做文字适配（`templatefit_extract.py: pick_font_for_text / _measure_paragraphs / _fit_items_into_box`），顺序为精简→降字号（≥12 pt）→换版式→移备注；标题自然边界缩短会比较多字号收益；基线 Agent/常见模板工具很难稳定实现。
2. **方法改进**：`fontTools` cmap 字形覆盖检查 + `glyph_fallbacks`（tofu 用例把 Arial 缺的 CJK 字形回退到 Noto Sans SC，28 个 run 写 `a:ea`，0 error、无豆腐块）；表格按内容宽度比例分列并顶对齐；结尾页使用模板真实封面版式；渲染后 `_quality_checks` 自动检查提示语/空占位符/图注压图/图文重叠。
3. **创新证据**：所有决策写入 `adapt_report.layout_actions`（`text_simplified`/`font_reduced`/`title_shortened`/`glyph_fallback`/`two_column_reflow`/`overflow_moved_to_notes`）与 `font_plan.json`，可逐条复核“为什么改、改到多少”；边界与价值见 `references/ADAPTATION_RULES.md` 与 `references/VERIFICATION.md`。

### 可靠体验（10 分）

1. **调用与易用性**：`SKILL.md` 9.7 KB / 115 行，默认路径 + “跑完先看三处”前置；`build` 一条命令完成全流程；所有 flag 与 `--help` 一致（`build/prepare/adapt/finalize/inspect` 及模块脚本）。
2. **运行稳定性**：四组合成案例（含无模板、无论文、无起始稿、文本论文、超长标题、密集要点、同页多图、表格、图表）全部跑通；12 个脚本 46 项 `--self-test` 全 PASS；重复运行走 `build` 结果一致（输入/模板/成稿/PDF 哈希写入 `result.json.version`）。
3. **异常处理**：缺模板→自适配并记 `template_origin=starting_deck_self`；无起始稿→论文骨架；无论文→来源退化且写 `limitations`；缺主题字体/缺 CJK 字形→计划回退；无 LibreOffice/缺依赖→显式降级写 `status=partial/failed`，不伪造；空占位符/提示语/图注压图→审计 error/warning 并给处理码表（`references/RESULTS_AND_TROUBLESHOOTING.md`）。

### 生态贡献（10 分）

1. **文档完整**：`SKILL.md`（入口与默认路径）+ `references/ADAPTATION_RULES.md`（逐条规则、盒子度量、版式/字体/导出实现）+ `references/RESULTS_AND_TROUBLESHOOTING.md`（输出、状态、问题码）+ `references/VERIFICATION.md`（自检、四例、基线数字与未验证边界）+ `README.md`、`examples/README.md`。
2. **资源可复用**：核心模块 `templatefit_extract.py` / `templatefit_batch.py` / `templatefit_audit.py` / `templatefit.py` 与通用层可独立运行；`make_cases.py` 生成可复现的 4 组合成案例；所有脚本带 `--self-test`；输出 schema（`result.json` / `layout_report.json` / `build_manifest.json` / `font_plan.json`）与页级金标准可供二次开发。
3. **分享价值**：`templatefit_baseline.py` 把“无 Skill 基线”做成可复跑的验证工具；`references/VERIFICATION.md` 公开本机数字、环境与未验证边界；全程离线、不依赖作者本机路径或外部 API，可直接放进其他学术汇报流水线复用。

## 与基线对照

**定义**（`scripts/templatefit_baseline.py`，随包可复跑）：基线 = 不加载 Skill，打开同一模板、清空示例页，把起始稿标题/正文/图片按模板默认标题/标题+内容版式以继承字号直接贴入；不精简、不降字号、不修图片比例（图片填满内容矩形）、表格等宽、不补图注/来源条/页码/字体计划、不删空占位符。随后用与 Skill 相同的回读函数测量缺陷。

**同论文、同模板、同页数（`regular`，6 页；论文为 2 页 PDF，模板为 16:9 Cambria/Calibri 模板）**：

| 指标 | 基线（无 Skill 直接贴） | 本 Skill（`build`） |
|---|---:|---:|
| 页数 / PDF 页数 | 6 / 6 | 6 / 6 |
| 文字溢出页数 | 3 | **0** |
| 图片拉伸张数 | 1 | **0** |
| 图片裁剪张数 | 0 | 0 |
| 空占位符残留 | 2 | **0** |
| 模板提示语残留 | 0 | 0 |
| 图注压图/位置问题 | 0（基线未加图注） | 0 |
| 字体未计划替换 | 0 | 0 |
| 字体计划回退 run | 0 | 0 |
| 耗时 | 3.38 s | 4.14 s |

其余同页数案例（同一套口径）：

| 案例 | 页数 | 溢出页（基线→build） | 图片拉伸（基线→build） | 空占位符（基线→build） | 未计划字体替换（基线→build） | 计划回退 run（基线→build） | 耗时（基线→build） |
|---|---:|---|---|---|---|---|---|
| `boundary` | 5 | 3 → 0 | 2 → 0 | 2 → 0 | 1 → 0 | 0 → 0 | 3.39 s → 4.36 s |
| `missing` | 4 | 0 → 0 | 3 → 0 | 2 → 0 | 0 → 0 | 0 → 0 | 3.19 s → 3.80 s |
| `fontcase` | 6 | 3 → 0 | 1 → 0 | 2 → 0 | 1 → 0 | 0 → 15 | 3.82 s → 4.54 s |
| `tofu` | 5 | 1 → 0 | 2 → 0 | 2 → 0 | 1 → 0 | 0 → 28 | 3.70 s → 5.21 s |

- 基线没有加图注/来源条/页码，所以“图注压图=0”不是基线的优势；本 Skill 是在多做了图注、来源条、页码与字体计划的前提下，仍把溢出、图片拉伸、空占位符降到 0。
- 本 Skill 耗时略高于基线（多做了模板/论文解析、Pillow 实测排版、字体 plan、双重审计与 PDF 回读）；`build_report.json` 可核对每阶段耗时。耗时随机器负载波动，表中是同一轮最终运行读数。
- 基线与本 Skill 的完整读数在 `references/VERIFICATION.md` 第 6 节；本机基线脚本产物不进入提交包。
