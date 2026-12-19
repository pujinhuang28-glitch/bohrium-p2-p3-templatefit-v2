# 结果状态、输出与异常处理

## 输出文件（`/app/output`）

| 文件 | 内容 |
|---|---|
| `deck.pptx` | 套用模板后的可编辑成稿；每页使用模板真实版式，模板母版/版式/主题逐字节不变 |
| `preview.pdf`、`preview/slide-*.png`、`preview/contact-sheet.png` | LibreOffice 真实导出与逐页预览（不可用时不伪造，`status=partial`） |
| `layout_report.md` / `layout_report.json` | 版式检查报告：模板继承逐页表、几何/溢出/图片/字号、图号与引用、全册一致性、导出字体与图片、问题清单、复跑命令 |
| `result.json` | `case_id`、`status`、页级 `slides`、`qa`、`template_inheritance`、`layout_checks`、`figure_numbering`、`batch_consistency`、`export_check`、`outputs`、`version`、`limitations`、`uncertainty`、`changes`、`contract_fields/contract_fill/contract_unresolved` |
| `build_report.json` | `build` 一条命令的三阶段耗时、`status`、`layout_status`、`summary`、`pdf_pages`、`png_count`、`elapsed_seconds` |
| `qa_report.json` | 独立回读审计的逐项检查与问题清单 |
| `page_specs.json/.md` | 页级金标准：主张、证据定位、数字、图表、讲稿与逐页检查 |
| `evidence_map.csv/.md/.json` | 页级证据映射 |
| `speaker_notes.md`、`outline.json`、`change_log.md` | 逐页讲稿、规范化计划、修改记录 |
| `template_profile.json`、`adapt_report.json`、`batch_report.json`、`font_plan.json` | 模板结构、适配决策（含 `layout_actions`：`text_simplified` / `font_reduced` / `title_shortened` / `glyph_fallback` / `two_column_reflow` / `overflow_moved_to_notes`）、批处理规则、字体探测与回退映射 |
| `build_manifest.json`、`chart_manifest.json`、`render_report.json`、`sources/` | 构建清单、图表绑定、渲染记录、输入与中间文件副本（可复跑） |

## 状态

- `complete`：成稿、渲染、专项审计全部通过。
- `partial`：缺料、文本/Markdown 论文（`extract.status=partial`）、渲染不可用、页数不足、字体未计划替换等硬限制；看 `result.json.limitations` 与 `uncertainty`。
- `failed`：必需依赖缺失或输入无法处理；`result.json.status=failed`，`adapt` 退出码 1，不写假稿。
- `layout_report.status`：`pass` / `pass_with_warnings` / `fail`（有 error 即 fail）。

## 问题码与处理

| 问题码 | 含义 | 处理 |
|---|---|---|
| `template_parts_modified` / `layout_template_parts_changed` | 模板母版/版式/主题被改（不应发生） | 回退重跑 `adapt`；不要手改 `deck.pptx` XML |
| `layout_text_overflow` / `text_overflow` | 渲染文本超出目标文本框 | 看 `layout_report.json.layout_checks.overflow_detail` / `qa_report.json.checks.spatial.rows`；改 `work/adapt_plan.json` 的 `title`/`bullets` 后重跑 `adapt` + `finalize` |
| `rendered_text_missing` / `layout_text_clipped` | PDF 中缺失计划文本（裁剪/溢出） | 同上；检查字号与框高 |
| `prompt_text_residue` | 模板提示语残留（“单击此处添加文本 / Click to add text …”） | 重跑 `adapt`；检查模板版式自带静态文本 |
| `empty_placeholder_residue` | 空占位符残留 | 重跑 `adapt`（构建会删除空占位符）；检查起始稿是否有空占位符 |
| `caption_overlaps_visual` / `caption_not_below_visual` / `caption_overlaps_footer` | 图注压图、不在图下或压页脚 | 重跑 `adapt`；检查图片容器高度与 `caption_fit` 结果 |
| `image_text_overlap` / `layout_content_overlap` | 图片与文字框/内容框重叠 | 看 `layout_report.json` 的 bbox，重跑 `adapt` |
| `image_distorted` / `layout_image_distorted` | 图片被拉伸 | 重跑 `adapt`（contain + crop 归零）；检查起始稿图片是否被错误裁剪 |
| `image_cropped` / `layout_image_cropped` | 图片仍有非零 crop | 重跑 `adapt`；Pillow 不可用时裁剪无法拍平 |
| `font_substitution` / `layout_export_font_substitution` | 主题字体缺失且没有计划回退 | `--font-policy auto` 重跑；看 `font_plan.json.fallbacks` |
| `font_glyph_fallback`（`font_plan.glyph_fallbacks`） | 主题字体存在但缺字形（如 CJK） | 已是计划回退；`fallbacks` 写 run 级 `a:ea`，`limitations` 记录；不会有豆腐块 |
| `slide_count_mismatch` / `slide_count_not_met` | 页数与约束不符 | `adapt` 合并纯文本页进备注；仍不足如实保留 `partial`，不编造页面 |
| `source_page_out_of_range` | 来源页码超出论文页数 | 文本/Markdown 论文改用 `Sec. N` 章节锚点；PDF 论文核对 `extract.json.pages` |
| `layout_figure_reference_unresolved` | 正文引用了成稿与论文都不存在的图/表号 | 看 `figure_numbering.unresolved_references`，在 plan 或起始稿修正 |
| `render_unavailable` / `layout_export_missing` | 没有 LibreOffice 或渲染失败 | 不伪造 PDF；在安装 LibreOffice 的机器重跑 `finalize`，或保留 `partial` 并在交付说明写明 |
| `preview_png_incomplete` | PNG 数量少于幻灯片 | 检查 PyMuPDF/pdftoppm；重跑 `finalize` |
| `no_starting_deck` / `template_not_provided_self_adapt` | 缺起始稿或模板 | 按规则生成骨架页 / 用初稿自身版式自适配，已写入 `limitations` |
| `paper_sections_dropped_for_slide_count` | 页数约束下舍弃的论文小节 | 看 `adapt_report.merged_slides` 或 `result.json.meta`；需要时放宽页数或调整论文 |

## 字体回退的判定

- 主题字体**未安装**：`font_plan.fallbacks` → `apply_font_plan` 写显式回退 → `export_check.fonts` 标 `planned_fallback`，不算静默替换。
- 主题字体**已安装但 PDF 未出现**：标 `installed_but_unused`（例如仅用于标题但全册无拉丁字形），不算替换。
- 主题字体**已安装但缺字形**：`font_plan.glyph_fallbacks` 触发 run 级覆盖字体回退，写入 `limitations`；`theme` 策略下不改写、只报告。
- `--font-policy auto`：`prepare` 记录，`adapt` 执行；`theme`：保留主题字体不动只报告。

## 常见“先看哪里”

1. `result.json`：`status`、`limitations`、`uncertainty`、`contract_unresolved`。
2. `layout_report.md` 第 2 节（溢出/图片/字号/空占位符/图注）与第 6 节问题清单。
3. `layout_report.json.layout_checks.overflow_detail`、`qa_report.json.checks.quality.summary`。
4. `preview/contact-sheet.png` 与单页 PNG：人眼确认观感。
5. `work/adapt_plan.json`（标题/要点/`font_sizes`/`placeholders`）可直接微调后重跑 `adapt` + `finalize`。
