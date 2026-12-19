# templatefit

把一份已有的学术演示稿（`.pptx`）**整册**套用到给定的真实 PowerPoint 模板（`.pptx` / `.potx`），并交付可复核的版式检查报告。
- 版本：2.0.0（`scripts/templatefit.py --version`）
- 入口：`SKILL.md`
- 运行方式：离线，不调用外部 API、不联网
- 平台路径约定：`/input` → `/app/work` → `/app/output`；技能安装于 `/skills/weekly-skill`
- 只依赖文本文件；运行产物（`.pptx` / `.pdf` / `.png`）只写入 `/app/output`，不进入提交包

## 解决什么问题

“把一套学术演示稿迁到新模板”不是换配色就结束。真实返工通常出在这些地方：

- 只改了前三页，其余页仍是旧母版/旧版式；
- 模板被当成普通页面重画，母版、版式、主题字体/配色丢失；
- 标题过长、正文太多，靠把字号压到 8 pt 硬塞；
- 图片被拉伸、裁剪，多图并排时丢图；
- 图注编号和正文引用错位；
- 页脚/页码/来源条每页位置都不一样；
- 缺失字体在导出 PDF 时被静默替换，图片在 PDF 里丢失；
- 模板缺版式、占位符缺失、论文缺失或页数不符时直接崩溃或编造内容。

`templatefit` 把“套模板 → 版式约束 → 批量一致性 → 导出回读”做成一条可复跑的命令链：每一步都落盘证据，每处改动都写进 `adapt_report.json` / `layout_report.md` / `result.json`，失败不会被静默吞掉。

## 目录

```text
SKILL.md                   Agent 入口与默认路径（先读它）
README.md                  本文件：原理、模块、输出、限制
SUBMISSION.md              本次提交说明（好任务 / 好作品 / 好效果 / 评分维度 / 基线对照）
references/                SKILL.md 的细节：适配规则、问题码与处理、验证与基线数字
  ADAPTATION_RULES.md
  RESULTS_AND_TROUBLESHOOTING.md
  VERIFICATION.md
examples/
  README.md                合成示例的运行方法与示意输出（明确标注“示例”）
  sample_plan.json         页级适配计划示例（合成数据）
  sample_layout_report.json 版式检查报告示例（合成数据）
scripts/
  templatefit.py           主 CLI：build / prepare / adapt / finalize / inspect
  templatefit_baseline.py  无 Skill 基线对照（验证用，非默认路径）
  templatefit_extract.py   起始稿/论文 → 页级计划（图片落盘、来源/讲稿/图号处理、版式选择、溢出重排）
  templatefit_batch.py     全册批处理（页码、来源条、图注框、字体探测与回退）
  templatefit_audit.py     版式专项审计 + 报告生成 + result.json 合并
  make_cases.py            4 组合成案例生成器（不是正式答案）
  skill_common.py          公共工具、可选依赖探测、环境信息
  paper_ingest.py          输入发现、PDF/文本论文抽取、模板/初稿盘点
  deck_build.py            基于模板的页面构建（占位符、图表、表格、讲稿、证据映射）
  deck_edit.py             初稿盘点/计划重建（本作品用于 `inspect_deck` 与底层兼容）
  chart_util.py            原生图表与数据文件绑定、图表审计
  render_check.py          LibreOffice 渲染、PDF 回读、渲染审计、result.json 合同桥接
```

## 默认流程与数据流

```text
/input/case.json + task.md + starting_deck.pptx + template.pptx/.potx + paper.pdf/.md
        │
        ▼ prepare
work/inputs.json, prepared.json, task.md, paper.md, extract.json,
     template.json（母版/版式/占位符/主题）, start_deck.json,
     template_baseline.json, adapt_config.json
        │
        ▼ adapt
work/adapt_plan.json（页级计划）, adapt_report.json,
     figures/*（从初稿落盘的图片）, data/chart_*.csv（原生图表数据）,
     out/outline.json, deck.pptx, build_manifest.json,
     evidence_map.*, speaker_notes.md, change_log.md,
     font_plan.json, batch_report.json
        │
        ▼ finalize
out/preview.pdf, out/preview/slide-*.png, render_report.json,
    chart_manifest.json, qa_report.json, page_specs.json/.md,
    layout_report.md, layout_report.json, result.json,
    template_profile.json, adapt_report.json, batch_report.json,
    font_plan.json, sources/*
```

默认一条命令：

```bash
python /skills/weekly-skill/scripts/templatefit.py build --input /input --work /app/work --out /app/output
```

`build` = `prepare` + `adapt` + `finalize`，并写 `build_report.json`（分阶段耗时）；跑完先看 `result.json` 与 `layout_report.md`。
分步复跑（等价）：

```bash
python /skills/weekly-skill/scripts/templatefit.py prepare --input /input --work /app/work --out /app/output
python /skills/weekly-skill/scripts/templatefit.py adapt --work /app/work --out /app/output
python /skills/weekly-skill/scripts/templatefit.py finalize --work /app/work --out /app/output
```

`build` / `prepare` / `adapt` / `finalize` 均接受 `--font-policy {auto,theme}`；`build` / `finalize` 另有 `--dpi N`、`--no-render`。
`build` / `prepare` 支持显式覆盖角色：`--template`、`--starting-deck`。可选命令 `inspect --work /app/work` 只打印盘点，不改文件。

## 输入发现规则

`prepare` 读取 `/input/case.json`、`task.md` 及目录里的所有文件：

1. **论文**：`materials.paper` / `paper` / `article` / `manuscript` 字段 → 最大 PDF → 文件名含 paper/article/manuscript/论文 的文本/Word。
2. **目标模板**：`materials.template` / 字段路径含 template/模板/master/母版 → 文件名含 template/模板/master/母版 或 `.potx` → 零页演示文件 → 多个演示文件中页数最少者。`.potx`/`.ppsx` 自动生成 `work/template_compat.pptx`（只改主部件 content type，其余部件逐字节不变）。
3. **起始稿**：`materials.starting_deck` / 字段路径含 starting/start/draft/input_deck/initial/草稿/初稿 → 文件名含 start/draft/初稿/待修改 → 排除模板后的其余演示文件（取页数最多者）。只有一个演示文件且文件名像初稿时，把它当作起始稿，用自身版式自适配。
4. **约束**：`constraints.slide_count`/`max_slides`/`min_slides`、`duration_minutes`、`audience`、`language`，以及 `task.md` 中的 “exactly N slides / 固定为 N 页 / 最多 N 页 / N 分钟 / 语言”等表述。
5. **输出契约**：`output_contract` 原样保存，最终映射进 `result.json`；无法映射的字段保留在 `contract_unresolved`，不伪造。

如果自动发现不对，最省事的是用 `--template` / `--starting-deck` 显式指定一次；之后 `adapt`、`finalize` 直接复用 `work/prepared.json`。

## 模板适配方法

### 1. 模板画像

`inspect_template` 记录：

- 母版数、每个母版的版式列表、版式 `kind`（title/section/content/two_content/figure_caption/...）；
- 每个版式的占位符 `idx`、`type`、`name`、几何（英寸）；
- 主题的 `majorFont` / `minorFont` / `ea` 字体与主色板；
- 模板部件（`ppt/slideMasters/*`、`ppt/slideLayouts/*`、`ppt/theme/*`）的 SHA-256，用于事后逐字节比对。

### 2. 起始稿内容抽取（不丢事实）

- 标题、副标题、正文段落（含缩进级别）、讲稿备注、来源定位、图注按文本原样读出；
- 图片逐张写入 `work/figures/sNN_imgK.*`；非零裁剪用 Pillow 拍平；同一页多张图合成为等比面板；小于 0.45 in 的图标/装饰图跳过并记录；
- 原生表格转成 `headers + rows` 并在成稿里重建为可编辑表格；
- 原生图表读出 categories/series，写入 `work/data/chart_sNN.csv` 并以 `data_file` 绑定，重建为可编辑原生图表（数据标签打开，数据不变）；
- 缺讲稿：按页生成具体讲稿（含本页主张、视觉指向、证据定位、过渡）；
- 缺来源：优先用论文图表锚点，其次按论文页/章节匹配；文本/Markdown 论文用 `Sec. N` 章节锚点；完全无锚点时写“起始稿页 N（未找到论文页锚点）”，不编造页码。

### 3. 图号与引用

- 图注编号优先级：**来源锚点** → 论文图注索引（需要图注相似）→ 可见图注 → 出现顺序；
- 来源锚点与图注冲突且论文索引无法裁决时，跟随显式来源锚点并记录；
- 同一编号出现在不同页且图片不同 → 后出现者按同类最大编号 +1 重编号，并同步该页标题/要点/图注/来源/讲稿中的引用；
- 指向既不在成稿也不在论文的编号 → 若本页有同类图注则改指本页图注，否则在问题清单里报警；
- 表格、原生图表同样参与编号/引用审计。

### 4. 版式选择与溢出重排

- 角色映射：封面与**结尾页（结论/总结/致谢）** → 模板封面版式（Title Slide）；章节页 → 章节版式；文本密集（≥5 条或超单栏；图表+要点）→ 双栏内容版式；宽图（宽高比 ≥ 1.75）单图 → 标题+内容；其余 → 标题+内容。
- 文字适配先量字：用占位符真实宽度/高度（扣 insets、正文 `marL` 缩进与段前距）+ Pillow 加载主题字体文件实测折行与行高；主题字体缺 CJK/特殊字形时用 fontTools cmap 选能覆盖的已安装字体并记录。
- 放不下严格按顺序：**精简文字**（去括号内统计细节 `n=`/`p<`/`±`/`CI` 与重复措辞，原文进讲稿备注）→ **降字号**（正文/副标题 ≥12 pt、标题 ≥24 pt）→ **换版式**（单栏↔双栏）→ 最后整条移入讲稿备注。
- 标题：自然边界（冒号/破折号/竖线/逗号/分号）缩短会比较字号收益（≥2 pt 且保留 ≥50% 字符才采用），完整标题写入讲稿备注；都不行才在 24 pt 截断加 `…`。
- 双栏：要点按条数分到两个内容占位符，每栏独立量字/精简/降字号/移备注，最终字号取两栏较小值保持视觉一致。
- `deck_build` 仍保留只调字号的最后兜底（不覆盖主题字体/颜色），但正常情况下由计划阶段的实测字号直接生效。

### 5. 全册批处理（`templatefit_batch.py`）

- 页码：封面跳过（`skip_cover`）；其余每页在右下角加 `a:fld type="slidenum"`，缓存值等于当前页号，9 pt，使用模板 minor 字体与来源条同色；
- 来源条：`SourceLocator` 宽度改为页宽 −1.9 in，给页码让位；先全册测宽，统一选 8.5/8.0/7.5 pt 中能容纳所有来源条的最大字号与统一高度（单行 0.24 in / 双行 0.38 in），`batch_report.source_style` 记录；
- 图注框：按 9.5 → 9.0 → 8.5 → 8.0 pt 逐级适配，必要时加高，并把新 bbox 同步回 `build_manifest.json`，使渲染审计仍按真实框判断；
- 表格列宽按内容比例、表格顶对齐；图片等比 contain 且 crop 归零；图注/表注在对象下方；构建时清除模板提示语并删除空占位符；
- 字体：见下节；所有改动写入 `batch_report.json` 的 `rules`。

### 6. 字体策略

`--font-policy auto`（未显式指定 `theme` 时的默认；`prepare` 可用同名参数预记录）：

1. 用 `fc-list` 探测主题字体（major/minor 的 latin 与 ea）；探测不可用时不做任何字体改写，在 `font_plan.json.note` 说明；
2. 缺失字体 → 选已安装回退（拉丁按 sans/serif，CJK 优先 Noto Sans/Serif CJK、思源、微软雅黑、文泉驿、DejaVu 等）；
3. 只对受影响的 run 写显式 `a:latin` / `a:ea`（主题部件不改），写 `font_plan.json`（requested / fallback / applied_runs）；
4. 字形覆盖：用 fontTools 读主题字体 cmap，检查全册所需字符（CJK 角色查 CJK/全角，拉丁角色查拉丁字符；`µ`/`±`/箭头等特殊字符也检查）；缺字形时选能覆盖的已安装字体写 `glyph_fallbacks`，对受影响的 run 写 `a:ea`/`a:latin` 回退并在 `result.json.limitations` 记录，避免豆腐块；
5. 审计时把“计划回退”从 `font_substitution` 降级为 info，并区分“已安装但未在 PDF 出现”的 `installed_but_unused`。

`--font-policy theme`：保留主题字体不动，只报告 PDF 实际字体与缺失情况。

### 7. 导出与回读

- LibreOffice：`soffice --headless --convert-to pdf`；临时独立 profile，失败不伪造 PDF；
- PDF → PNG：优先 PyMuPDF，其次 `pdftoppm`；
- PDF 回读：每页文本、字号、字体（去子集前缀）、图片 `get_image_info(xrefs=True)` 的显示框/比例；
- 审计项：PDF 页数=幻灯片数、PNG 张数、请求字体 vs 实际字体、PDF 图片数量（与 manifest 逐页期望比较）、每张图片显示比例、文本是否缺失、文本是否溢出文本框、孤文本、目标框重叠、标题/来源/图注位置与字号一致性；质量专项：空占位符残留、模板提示语残留、图注压图/不在对象下方/压页脚、图片与文字重叠；
- 渲染不可用：`render_unavailable` + `layout_export_missing`，`status=partial`，无 PDF/PNG 时不会写假文件。

## 审计与报告

`finalize` 先后运行两套审计并合并：

1. `render_check.audit_deck`：模板部件哈希、占位符填充、来源/数字/讲稿/图表数据/图片比例、渲染文本、空间溢出、字体、合同字段；
2. `templatefit_audit.layout_audit`：
   - `template_inheritance`：模板部件 `N/N` 逐字节一致、逐页版式/占位符 `idx:type`/局部 xfrm、局部样式覆盖；
   - `layout_checks`：形状越界、内容框重叠、渲染溢出/缺文本页、图片比例/裁剪、字号阶梯、最小留白；
   - `figure_numbering`：图/表/图表编号、来源锚点匹配、正文引用是否落地、论文中是否存在；
   - `batch_consistency`：页码覆盖、同版式标题框几何、来源条/图注样式、第 3 页之后是否齐全；
   - `export_check`：渲染器、PDF/PNG 数量、字体 planned/unplanned、PDF 图片数量/比例、文本完整性；
   - 输出 `layout_report.json` 与 `layout_report.md`，把问题合并进 `qa_report.json`，把摘要与路径写进 `result.json`。

`layout_report.md` 的“问题清单”列 ERROR 与 WARN，info 在 JSON 中完整保留；报告末尾给出复跑命令与限制。

## 状态与判据

- `complete`：没有 error；论文抽取为 complete（或无需抽取）；渲染与版式审计通过；合同字段全部落地或显式列在 `contract_unresolved`。
- `partial`：已产出可用成稿与报告，但存在显式限制：论文抽取 partial/failed（如 Markdown 文本稿、扫描件）、渲染不可用、页数不足、缺模板/缺初稿改用降级路径、未计划字体替换等。
- `failed`：没有可用成稿（如缺 `python-pptx`、模板/输入不可读）；`result.json` 仍会写出 `stage` 与 `error`。

所有 error/warning/limitation 都来自实际运行结果；没有“看起来通过”的静默通过。

## 依赖

| 依赖 | 级别 | 用途 | 缺失时 |
|---|---|---|---|
| Python 3.10+ | 必需 | 运行全部脚本 | 无法运行 |
| `python-pptx` + `lxml` | 必需（生成/编辑） | 打开模板/初稿、写占位符/图片/表格/图表、读回成稿 | `adapt` 报错退出 1，写 `status=failed` 的 `result.json`；`prepare`/`inspect` 仍可有限运行 |
| LibreOffice（`soffice`/`libreoffice`） | 推荐 | `.pptx` → PDF 真实渲染 | 不生成 PDF/PNG，`status=partial`，导出审计标不可用 |
| PyMuPDF（`fitz`）或 `pypdf`/`pdftotext` | 推荐 | PDF 文本/字体回读 | 文本审计降级；PDF 图片审计标不可用 |
| `pdftoppm` | 可选 | 无 PyMuPDF 时 PDF → PNG | 无 PNG 预览，`status=partial` |
| `Pillow` | 推荐 | 图片尺寸、裁剪拍平、多图合成、**字体度量/折行** | 用 PNG/GIF/BMP/JPEG 头解析尺寸；裁剪不拍平、多图保留最大一张；文字适配退回粗估，均记录 |
| `fontTools` | 推荐 | 字体 cmap 字形覆盖检查（缺 CJK/特殊字形回退） | 跳过字形级检查，只保留 fc-list 字体安装探测，在 limitation 说明 |
| `fc-list` | 可选 | 主题字体是否安装 | `font_plan.note` 说明，不做字体改写；导出审计仍报告实际字体 |
| `reportlab` | 仅示例生成 | `make_cases.py` 生成合成论文 PDF | 示例生成跳过 PDF 变体（报错说明） |
| `openpyxl` | 可选 | 读取 `.xlsx` 图表数据文件（本作品主流程不用） | 该数据文件不可用，图表跳过并警告 |

安装（有网时可选用）：`python -m pip install python-pptx pillow pymupdf pypdf reportlab openpyxl`。
本机验证环境：Windows 11、Python 3.11.16、python-pptx 1.0.2、Pillow 12.3.0、PyMuPDF 1.28.2、pypdf 6.19.0、LibreOffice（本机版本 26.x，PDF 导出实测 6/5/4/5 页均正常）。

## 结果怎么读（`result.json` 关键字段）

- `status`：`complete` / `partial` / `failed`；
- `summary`：页数、来源/讲稿覆盖、模板使用、渲染状态、PDF/PNG 数量、错误/警告数、版式状态、模板部件一致数、字体是否 OK；
- `qa.issues` 与 `layout_report.json.issues`：逐条 code/severity/message/slide；
- `template_inheritance`：模板部件核对、逐页版式与占位符、几何重设、局部样式；
- `layout_checks`：溢出页、缺文本页、图片变形数、字号阶梯、最小留白；
- `figure_numbering`：图注/引用明细、无法落地的引用；
- `batch_consistency`：页码覆盖、同版式标题框一致性、第 3 页之后是否完整；
- `export_check`：字体 planned/unplanned、PDF 图片数量/比例、缺失页；
- `changes`：适配/批处理/合并/字体回退的逐条记录；
- `limitations` / `uncertainty`：显式限制与不确定项；
- `contract_fields` / `contract_fill` / `contract_unresolved`：输出契约映射。

## 复跑与自测

生成合成小数据（写入指定目录，不进入提交包）：

```bash
python /skills/weekly-skill/scripts/make_cases.py --out /app/work/demo_cases --variant all
# 然后对每个目录默认跑一条 build（等价于 prepare + adapt + finalize）：
python /skills/weekly-skill/scripts/templatefit.py build --input /app/work/demo_cases/regular --work /app/work/demo_regular --out /app/output/demo_regular
```

`examples/README.md` 给出 4 组变体的调用与示意输出（明确标注为示例）。
自测命令见 `SKILL.md` 的“自检”一节；`--self-test` 全部退出码 0。

## 限制与维护

- 不解析动画、SmartArt、宏、嵌入对象、视频、加密文档；不做 OCR。
- 不支持 SVG/EMF/WMF 直接嵌入（跳过并记录）；原生图表只支持柱/条/折线/饼/环/面积/散点。
- 多图并排用等比合成面板实现；若需要每张图独立可编辑，请拆到多页或在 `adapt_plan.json` 里分页。
- 标题精简/正文移备注会改变可见文字量（完整内容保留在讲稿备注与 `adapt_report.json`），这是“可读字号优先”的取舍；如不允许，可在 `work/adapt_plan.json` 手工改 `title`/`bullets` 后重跑 `adapt`。
- 字体回退会改变实际字形；`font_plan.json` 与 `export_check.fonts` 记录每一条映射。
- 模板页脚占位符/装饰图由模板自身保留；本作品新增“来源条 + 页码”作为全册统一页脚带，不伪造模板页脚文本。
- 未在官方 3 个固定案例上运行，未产生官方分数；平台白板对照由平台运行和生成。本机同输入无 Skill 基线见 `references/VERIFICATION.md` 与 `SUBMISSION.md`。
- 维护：所有输入/输出路径由命令行传入；新增版式策略时改 `templatefit_extract.choose_layouts`，新增审计项时在 `templatefit_audit` 增加 check 并同步 `layout_report.md`。
