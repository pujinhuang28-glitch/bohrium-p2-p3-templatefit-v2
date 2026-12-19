# 示例（合成数据，非官方案例）

本目录只放**文本示例**。所有 `.pptx` / `.pdf` / `.png` 都由 `scripts/make_cases.py` 在运行时生成到工作目录，不随提交包分发。

> 明确声明：这里的输入、论文、模板、初稿、图注、数值全部是为测试编造的合成数据；这里的“示意输出”来自本机合成运行，**不是官方 3 个固定案例的结果，也不是预先做好的答案**。官方案例由平台用同一套 Skill 实际运行。

## 1. 生成四组合成数据

```bash
python /skills/weekly-skill/scripts/make_cases.py --out /app/work/demo_cases --variant all
```

| 变体 | 输入 | 目的 |
|---|---|---|
| `regular` | 英文 16:9 模板（Cambria/Calibri，自定义主题色，含 1 张模板示例页）+ 4:3 起始稿 6 页（封面、问题、方法、原生柱图、宽图、结论）+ 2 页英文 PDF 论文 | 常规路径：模板真实套用、原生图表/图片保留、页数一致 |
| `boundary` | 中文 4:3 模板 + 5 页起始稿（超长标题、8 条密集要点、同页 2 图、错误图注“图 3”对来源“图 2”、1 页缺来源、2 页缺讲稿、6×4 表格）+ Markdown 中文论文 | 边界路径：标题精简、双栏重排、多图合成、图号纠正、来源/讲稿补全 |
| `missing` | 只有 4 页起始稿：无模板、无论文，含 0.35 in 小图标、两张不同图片都标 `Figure 1`、来源写 `p. 9` | 缺失/异常路径：自适配、重复图号重编号、来源如实退化 |
| `deckless` | 只有 4:3 模板 + Markdown 英文论文（额外覆盖） | 无起始稿时从论文拼最小骨架，按固定页数取舍 |

每个变体目录包含 `case.json`、`task.md`、`starting_deck.pptx`（deckless 除外）、`template.pptx`（missing 除外）、`paper.pdf` 或 `paper.md`。

## 2. 跑默认命令（以 regular 为例）

```bash
python /skills/weekly-skill/scripts/templatefit.py build --input /app/work/demo_cases/regular --work /app/work/demo_regular --out /app/output/demo_regular
```

`build` = `prepare` + `adapt` + `finalize`；如需分步排查，可改用 `templatefit.py prepare` / `adapt` / `finalize` 三条命令（参数见 `SKILL.md`）。

其它变体把路径里的 `regular` 换成 `boundary` / `missing` / `deckless` 即可。

## 3. 示意输出（示例）

以下是本机 2026-12-19 运行时实际读到的关键值（示例，不是官方分数）：

- `regular`：`result.json.status = complete`，`layout_report.status = pass`，6 页，**0 error / 0 warning**，模板部件 **13/13** 未改，6/6 页使用模板版式，PDF 6 页、PNG 6 张，PDF 图片 1 张、比例异常 0，`contract_unresolved = []`；溢出 0、空占位符 0、提示语 0、图注问题 0。
- `boundary`：`status = partial`（Markdown 论文抽取为 partial），`layout_report.status = pass_with_warnings`，5 页，**0 error / 2 warning**；标题由“研究背景与问题：为什么单一剂量无法区分单调响应与阈值效应，以及为什么跨细胞背景的复现仍然悬而未决且需要系统比较”精简为“研究背景与问题：为什么单一剂量无法区分单调响应与阈值效应”（30 pt，完整标题写入讲稿）；8 条要点按 **4+4** 分到双栏（正文 21/23 pt）；2 张图合成为 1 张等比面板（2445×630，显示比例 3.8807 vs 源比例 3.881）；图注自动从“图 3”纠正为“图 2”；表格列宽按内容比例并顶对齐；结尾页用模板封面版式；缺少来源的表格页自动定位为 `Sec. 4（结果）`；PDF 5 页、PNG 5 张。
- `missing`：`status = partial`（无论文），`layout_report.status = pass_with_warnings`，4 页，**0 error / 10 warning**；用初稿自身母版/版式自适配，模板部件 **14/14** 未改；后出现的重复 `Figure 1` 自动改为 `Figure 2` 并同步该页引用与来源；0.35 in 图标被跳过并记录；来源写“起始稿页 N（未找到论文页锚点）”，没有编造页码。
- `deckless`：`status = partial`（Markdown 论文），`layout_report.status = pass_with_warnings`，5 页，**0 error / 4 warning**；按固定 5 页保留标题/摘要/方法/结果/结论，舍去 Limitations 并在 `limitations` 记录；结尾页用模板封面版式。

### 版式检查报告摘录（`regular`，示例）

```text
overall: pass (errors 0, warnings 0)

1. 模板继承
- 模板部件（slideMasters / slideLayouts / theme）逐字节比对：13/13 未改动
- 使用模板版式的页：6/6；占位符核对 12 个，失配 0
- 占位符内显式字体/颜色/加粗 run：0 个

2. 版式约束
- 形状越界：无；内容框重叠：0 对
- 渲染文本溢出页：无；PDF 缺失文本页：无
- 图片：共 1 张，比例异常 0 张；裁剪未清 0 张

4. 批量一致性
- 页码策略：skip_cover；覆盖 5/5；第 3 页之后的 3 页标题/来源/页码齐全
- 各版式的标题框几何一致：是

5. 导出检查
- 渲染：complete（libreoffice）；PDF 6 页 / 幻灯片 6 页；PNG 6 张
- 字体：请求 Cambria, Calibri；PDF 实际 Cambria, Calibri, ArialMT, Calibri-Bold, Cambria-Bold
  - Cambria → present；Calibri → present
- 未计划替换的字体：0 个；PDF 图片 1 张，放置 1 处；比例异常 0 处；缺图页 无
```

（实际报告还包含逐页版式/占位符表、图片比例表、图号与引用表、问题清单、复跑命令和限制。）

## 4. 本目录的两个 JSON

- `sample_plan.json`：`adapt` 写出的页级计划示例（`regular` 合成运行），含 `_example: true` 与 `_note`；路径已改成 `input/...` 相对写法。可用于理解 `bullets` / `figure` / `table` / `chart` / `source` / `notes` / `layout` 字段。
- `sample_layout_report.json`：`finalize` 写出的版式检查报告示例（`regular` 合成运行），含 `_example: true` 与 `_note`；路径已脱敏为 `output/...` / `input/...`。

这两份示例只说明接口与报告结构，不是正式案例的参考答案；正式运行请以 `make_cases.py` 现场生成的输入和现场运行的 `result.json` 为准。

## 5. 额外实测（非本目录示例）

- 缺失主题字体：把 `regular` 模板 minor 字体改为不存在的 `MissingFontXYZ`，`font_plan.json` 记录回退到 Arial，18 个 run 写入显式回退，PDF 字体检查为 `planned_fallback`，未计划替换 0，结果 `complete`。
- `.potx` 模板：把 `regular` 模板改为真正 template content type，自动生成 `work/template_compat.pptx`，结果 `complete`，13/13 模板部件一致，`layout_report` 同时记录原 `.potx` 路径/哈希与工作副本。
- 无渲染：`finalize --no-render` 不生成 PDF/PNG，`render_report.status = not_run`，导出审计标不可用，`status = partial`。
- 这些与四组变体的完整记录见 `../SUBMISSION.md` 的“好效果”一节。
