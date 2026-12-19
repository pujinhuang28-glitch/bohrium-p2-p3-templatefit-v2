#!/usr/bin/env python3
"""make_cases - three small synthetic cases for templatefit (NOT official cases).

Variants
--------
regular   English 16:9 template (custom theme, one sample slide) + 4:3 starting
          deck: cover, question, methods, native chart, figure, table.
boundary  Chinese 4:3 template + a hostile starting deck: very long title,
          eight dense bullets (two-column reflow or notes move), two pictures on
          one slide, a wrong caption label, one missing source, one missing
          notes, a 6x4 table and a native chart.
missing   No template and no paper: the deck is adapted with its own layouts;
          tiny logo, duplicate caption, a source beyond any paper page.
deckless  Template + paper.md only: exercises the paper-derived skeleton path.

The .pptx files are generated at run time into a work directory, never stored in
the submission.  `--self-test` builds all four variants in a temp folder.
"""
from __future__ import annotations

import argparse
import csv
import json
import sys
from pathlib import Path

from skill_common import TOOL_NAME, VERSION, ensure_dir, load_json, save_json, now_iso

try:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore
    from pptx.chart.data import CategoryChartData  # type: ignore
    from pptx.enum.chart import XL_CHART_TYPE  # type: ignore
    HAS_PPTX = True
except Exception:  # pragma: no cover
    Presentation = None
    HAS_PPTX = False

try:
    from PIL import Image, ImageDraw  # type: ignore
    HAS_PIL = True
except Exception:  # pragma: no cover
    Image = None
    HAS_PIL = False


CONTRACT_FIELDS = [
    {"name": "pptx_path", "type": "string"},
    {"name": "layout_report_path", "type": "string"},
    {"name": "preview_pdf_path", "type": "string"},
    {"name": "slide_count", "type": "integer"},
    {"name": "template_used", "type": "boolean"},
    {"name": "status", "type": "string"},
    {"name": "evidence_map_path", "type": "string"},
    {"name": "change_log_path", "type": "string"},
    {"name": "uncertainty", "type": "array"},
]


# ---------------------------------------------------------------------------
# template helpers (synthetic templates only)
# ---------------------------------------------------------------------------

def _theme_xml(data, colors, major, minor, ea):
    import xml.etree.ElementTree as ET
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    NS = {"a": A}
    root = ET.fromstring(data)
    scheme = root.find(".//a:clrScheme", NS)
    if scheme is not None:
        for child in list(scheme):
            key = child.tag.split("}")[-1]
            if key in colors:
                for sub in list(child):
                    child.remove(sub)
                ET.SubElement(child, "{%s}srgbClr" % A, {"val": colors[key].upper()})
    fs = root.find(".//a:fontScheme", NS)
    if fs is not None:
        for group, latin in (("majorFont", major), ("minorFont", minor)):
            node = fs.find("a:" + group, NS)
            if node is None:
                continue
            for tag, value in (("latin", latin), ("ea", ea)):
                sub = node.find("a:" + tag, NS)
                if sub is not None and value:
                    sub.set("typeface", value)
    ET.register_namespace("a", A)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def rewrite_theme(pptx_path, colors, major, minor, ea):
    import zipfile
    import os
    tmp_path = Path(pptx_path).with_suffix(".theme.tmp")
    with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                data = _theme_xml(data, colors, major, minor, ea)
            zout.writestr(item, data)
    os.replace(tmp_path, pptx_path)


def _scale_shapes(shapes, factor):
    for shape in shapes:
        try:
            if shape._element.spPr.xfrm is None:
                continue
        except Exception:
            continue
        try:
            if shape.left is not None:
                shape.left = int(shape.left * factor)
            if shape.width is not None:
                shape.width = int(shape.width * factor)
        except Exception:
            pass


def make_template(path, aspect="16:9", colors=None, major="Cambria", minor="Calibri",
                  ea="Microsoft YaHei", sample_slide=True):
    if not HAS_PPTX:
        raise RuntimeError("python-pptx is required to generate the synthetic template")
    prs = Presentation()
    if aspect == "16:9":
        old_w = prs.slide_width
        new_w = int(13.333 * 914400)
        factor = new_w / float(old_w)
        for master in prs.slide_masters:
            _scale_shapes(master.shapes, factor)
            for layout in master.slide_layouts:
                _scale_shapes(layout.shapes, factor)
        prs.slide_width = new_w
        prs.slide_height = int(7.5 * 914400)
    prs.core_properties.title = "Synthetic academic template (example)"
    prs.core_properties.author = "templatefit demo generator"
    if sample_slide:
        try:
            lay = prs.slide_layouts[1]
            s = prs.slides.add_slide(lay)
            s.shapes.title.text = "Template sample page (must be removed)"
            if len(s.placeholders) > 1:
                s.placeholders[1].text = "This sample page exists only so the builder's template cleanup is exercised."
        except Exception:
            pass
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(path))
    rewrite_theme(path, colors or {
        "dk2": "1F2A44", "lt2": "EEF3F8", "accent1": "1F4E79", "accent2": "2A9D8F",
        "accent3": "C0504D", "accent4": "E9C46A", "accent5": "6C757D", "accent6": "8E7DBE",
    }, major, minor, ea)
    return path


def _new_plain_deck():
    """A deliberately generic 4:3 deck that does not share the target theme."""
    return Presentation()


def _add_textbox(slide, name, text, x, y, w, h, size=12, bold=False):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.text = text
    if size:
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.size = Pt(size)
                if bold:
                    r.font.bold = True
    return tb


# ---------------------------------------------------------------------------
# synthetic images
# ---------------------------------------------------------------------------

def make_bar_image(path, title="Synthetic response", values=(0, 12.5, 28.0, 51.0),
                   labels=("0", "5", "10", "20")):
    if not HAS_PIL:
        return None
    w, h = 1200, 600
    im = Image.new("RGB", (w, h), (255, 255, 255))
    d = ImageDraw.Draw(im)
    d.rectangle([80, 60, w - 60, h - 90], outline=(40, 40, 40), width=2)
    top = max(values) or 1
    base_y = h - 110
    bar_w = 140
    for i, (v, lab) in enumerate(zip(values, labels)):
        bh = int((v / top) * (h - 240))
        x0 = 140 + i * 240
        d.rectangle([x0, base_y - bh, x0 + bar_w, base_y], fill=(31, 78, 121))
        d.text((x0 + 50, base_y + 12), lab, fill=(20, 20, 20))
        d.text((x0 + 30, base_y - bh - 22), ("%g" % v), fill=(20, 20, 20))
    d.text((120, 20), title, fill=(20, 20, 20))
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    im.save(str(path), format="PNG")
    return path


def make_logo_image(path):
    if not HAS_PIL:
        return None
    im = Image.new("RGBA", (48, 48), (200, 40, 40, 255))
    im.save(str(path), format="PNG")
    return path


# ---------------------------------------------------------------------------
# paper writers
# ---------------------------------------------------------------------------

REGULAR_PAPER = [
    ("Abstract", [
        "Whether a synthetic reporter stays predictable across a dose range remains unclear.",
        "We used a controlled assay with six independent samples per dose and a vehicle control.",
        "The reporter signal increased by 12.5% at 10 uM relative to vehicle and reached 5.1-fold over baseline at 20 uM.",
    ]),
    ("Methods", [
        "Cells were exposed to 0, 5, 10 and 20 uM of the compound for 24 h.",
        "Reporter signal was measured in triplicate wells and normalised to the vehicle control.",
        "Six independent samples per dose were analysed with a two-sided test.",
    ]),
    ("Results", [
        "The response rose monotonically from 0 to 20 uM.",
        "At 10 uM the mean signal was 28.0 units, 12.5% above vehicle.",
        "At 20 uM the mean signal was 51.0 units, 5.1-fold over baseline.",
        "Replication across two cell backgrounds was consistent with the primary assay.",
    ]),
    ("Limitations", [
        "The panel of three cell lines limits generalisation.",
        "No in vivo validation was performed.",
    ]),
    ("Conclusion", [
        "The reporter behaves predictably across the tested dose range.",
        "The result supports further testing but does not establish clinical utility.",
    ]),
]

BOUNDARY_PAPER = """# 合成报告基因的剂量响应

## 摘要
合成报告基因在不同剂量下是否保持可预测性仍不清楚。本研究在三种细胞背景中比较 0、5、10 和 20 µM 四个剂量，每个剂量 6 个独立样本，并以载体处理作为对照。10 µM 时报告信号较对照升高 12.5%，20 µM 时达到基线的 5.1 倍。结果支持在测试剂量范围内可预测地使用该报告基因，但细胞系数量有限，外推需谨慎。

## 方法
细胞在 0、5、10 和 20 µM 条件下处理 24 小时。报告信号在三个复孔中测量，并对载体对照归一化。每个剂量 6 个独立样本，采用双侧检验。

## 结果
响应从 0 到 20 µM 单调上升。0 µM 时平均信号为 25.0 单位（1.0 倍），5 µM 时为 27.0 单位（1.08 倍），10 µM 时为 28.0 单位（1.125 倍，较对照高 12.5%），20 µM 时为 51.0 单位（5.1 倍）。两个细胞背景中的复现结果与主实验一致。

## 局限
三种细胞系限制了结论的普适性。研究未进行体内验证。

## 结论
在测试剂量范围内，报告信号随剂量上升。该结果支持进一步测试，但不能直接外推到临床。
"""


def write_paper_pdf(path, title="Dose-dependent activation of a synthetic reporter in human cells"):
    """Two-page English PDF with the numbers used by the regular synthetic deck."""
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.lib.units import mm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle
        from reportlab.lib import colors
    except Exception as exc:
        raise RuntimeError("reportlab is required for the PDF synthetic case: %s" % exc)
    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm,
                            topMargin=18 * mm, bottomMargin=18 * mm, title=title)
    story = [Paragraph(title, styles["Title"]), Spacer(1, 6)]
    story.append(Paragraph("A. Researcher, B. Scientist, C. Colleague - Synthetic Example University", styles["Normal"]))
    story.append(Spacer(1, 8))
    for name, paras in REGULAR_PAPER[:2]:
        story.append(Paragraph(name, styles["Heading2"]))
        for p in paras:
            story.append(Paragraph(p, styles["Normal"]))
            story.append(Spacer(1, 4))
    story.append(Paragraph("Table 1 | Reporter signal by dose (mean of six samples).", styles["Normal"]))
    story.append(Spacer(1, 4))
    data = [["Dose (uM)", "Mean signal (units)", "Relative to vehicle"],
            ["0", "25.0", "1.0"],
            ["5", "27.0", "1.08"],
            ["10", "28.0", "1.125"],
            ["20", "51.0", "5.1"]]
    t = Table(data, hAlign="LEFT")
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                           ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke)]))
    story.append(t)
    story.append(PageBreak())
    story.append(Paragraph("Figure 1 | Dose-dependent reporter signal. Values are mean +/- s.d. (n = 6 per dose).", styles["Normal"]))
    story.append(Spacer(1, 4))
    for name, paras in REGULAR_PAPER[2:]:
        story.append(Paragraph(name, styles["Heading2"]))
        for p in paras:
            story.append(Paragraph(p, styles["Normal"]))
            story.append(Spacer(1, 4))
    doc.build(story)
    return path


# ---------------------------------------------------------------------------
# starting decks
# ---------------------------------------------------------------------------

def _native_chart(slide, x, y, w, h, categories, values):
    cd = CategoryChartData()
    cd.categories = categories
    cd.add_series("Relative signal", values)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    gf.name = "Chart: Relative signal"
    try:
        chart = gf.chart
        chart.has_title = True
        chart.chart_title.text_frame.text = "Relative reporter signal"
        chart.has_legend = False
    except Exception:
        pass
    return gf


def _native_table(slide, headers, rows, x, y, w, h):
    shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(w), Inches(h))
    table = shape.table
    for ci, hcell in enumerate(headers):
        table.cell(0, ci).text = str(hcell)
    for ri, row in enumerate(rows, 1):
        for ci, val in enumerate(row):
            table.cell(ri, ci).text = str(val)
    return shape


def make_regular_deck(path, asset_dir):
    prs = _new_plain_deck()
    title_layout, content_layout = prs.slide_layouts[0], prs.slide_layouts[1]
    # 1 cover
    s = prs.slides.add_slide(title_layout)
    s.shapes.title.text = "Dose-dependent activation of a synthetic reporter"
    if len(s.placeholders) > 1:
        s.placeholders[1].text = "A. Researcher | Synthetic Example University | Group meeting"
    s.notes_slide.notes_text_frame.text = (
        "Open with the question: does the reporter stay predictable across a dose range? "
        "Say that the deck adapts an existing draft to the lab template, then move to the next slide.")
    # 2 question
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "The response is tested at a single dose too often"
    s.placeholders[1].text = (
        "Synthetic reporter circuits are usually tested at one dose.\n"
        "A single dose cannot separate a monotonic response from a threshold effect.\n"
        "We ask whether the response rises from 0 to 20 uM and replicates across backgrounds.")
    _add_textbox(s, "SourceLocator", "Source: p. 1, Introduction", 0.4, 6.9, 8.5, 0.3, size=9)
    s.notes_slide.notes_text_frame.text = (
        "Explain the gap in one sentence, then point to the two questions on the page. "
        "Do not add numbers that are not in the paper.")
    # 3 methods
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "Methods: four doses, six samples per dose"
    s.placeholders[1].text = (
        "Cells exposed to 0, 5, 10 and 20 uM for 24 h.\n"
        "Reporter signal measured in triplicate wells and normalised to vehicle.\n"
        "Six independent samples per dose; two-sided test.")
    _add_textbox(s, "SourceLocator", "Source: p. 1, Methods", 0.4, 6.9, 8.5, 0.3, size=9)
    s.notes_slide.notes_text_frame.text = (
        "Walk through the design briefly; the audience needs the dose range and n, not the protocol. "
        "Bridge to the response data on the next slide.")
    # 4 chart
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "Signal rises monotonically from 0 to 20 uM"
    _native_chart(s, 0.7, 1.6, 7.8, 4.4, ["0", "5", "10", "20"], [25.0, 27.0, 28.0, 51.0])
    _add_textbox(s, "FigureCaption", "Table 1 | Reporter signal by dose (mean of six samples).", 0.7, 6.15, 8.0, 0.35, size=10)
    _add_textbox(s, "SourceLocator", "Source: p. 2, Table 1", 0.4, 6.9, 8.5, 0.3, size=9)
    s.notes_slide.notes_text_frame.text = (
        "Point to the 10 uM bar first (28.0 units, 12.5% above vehicle), then the 20 uM bar (51.0 units, 5.1-fold). "
        "State that the 5 uM change is small. Transition to the figure.")
    # 5 figure
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "Dose-response curve: 12.5% at 10 uM, 5.1-fold at 20 uM"
    img = make_bar_image(asset_dir / "starting_fig1.png")
    if img:
        s.shapes.add_picture(str(img), Inches(1.0), Inches(1.6), Inches(7.2), Inches(3.6))
    _add_textbox(s, "FigureCaption", "Figure 1 | Dose-dependent reporter signal. Values are mean +/- s.d. (n = 6 per dose).", 1.0, 5.35, 7.2, 0.5, size=10)
    _add_textbox(s, "SourceLocator", "Source: p. 2, Figure 1; p. 2, Results", 0.4, 6.9, 8.5, 0.3, size=9)
    s.notes_slide.notes_text_frame.text = (
        "Point to the axis label and the 12.5% value. Mention the 5.1-fold result at 20 uM. "
        "If asked about error bars, say they are s.d. across six samples.")
    # 6 conclusion
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "Conclusion: predictable in this model, not yet clinical"
    s.placeholders[1].text = (
        "Response rose monotonically from 0 to 20 uM.\n"
        "Replication in two of three backgrounds supports the primary assay.\n"
        "Three cell lines and no in vivo work limit generalisation.")
    _add_textbox(s, "SourceLocator", "Source: p. 2, Discussion; p. 2, Limitations", 0.4, 6.9, 8.5, 0.3, size=9)
    s.notes_slide.notes_text_frame.text = (
        "Return to the question from the opening slide and answer it in one sentence. "
        "Name the limitation honestly, then invite questions.")
    prs.core_properties.title = "Synthetic regular starting deck (example)"
    prs.save(str(path))
    return path


def make_boundary_deck(path, asset_dir):
    prs = _new_plain_deck()
    title_layout, content_layout = prs.slide_layouts[0], prs.slide_layouts[1]
    s = prs.slides.add_slide(title_layout)
    s.shapes.title.text = "合成报告基因的剂量响应：从初稿到模板的整册适配"
    if len(s.placeholders) > 1:
        s.placeholders[1].text = "示例作者 | 合成示例大学 | 组会汇报"
    s.notes_slide.notes_text_frame.text = "开场说明这是把一份初稿整册迁入目标模板，重点在于版式一致与证据不丢；随后进入研究背景。"
    # dense slide with long title
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "研究背景与问题：为什么单一剂量无法区分单调响应与阈值效应，以及为什么跨细胞背景的复现仍然悬而未决且需要系统比较"
    s.placeholders[1].text = (
        "合成报告基因通常在单一剂量下测试，难以判断响应是否单调。\n"
        "本文比较 0、5、10 和 20 µM 四个剂量，并检验跨细胞背景的可重复性。\n"
        "每个剂量设置 6 个独立样本，并以载体处理作为对照。\n"
        "10 µM 时报告信号较对照升高 12.5%，20 µM 时达到基线的 5.1 倍。\n"
        "两个细胞背景中的复现结果与主实验一致。\n"
        "三种细胞系仍然限制了结论的普适性。\n"
        "研究没有进行体内验证，因此不能直接外推到临床。\n"
        "本页的目标是让听众在进入方法前先记住问题、设计与主要发现的边界。")
    _add_textbox(s, "SourceLocator", "来源：Sec. 2, 摘要；Sec. 4, 结果", 0.4, 6.9, 8.5, 0.3, size=9)
    s.notes_slide.notes_text_frame.text = "先交代研究缺口，再说明四个剂量、每组 6 个样本和两个需要回答的问题；最后用 12.5% 与 5.1 倍两个数字过渡到方法。"
    # two pictures on one slide
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "结果：剂量响应在两个细胞背景中一致"
    img1 = make_bar_image(asset_dir / "boundary_fig1.png")
    img2 = make_bar_image(asset_dir / "boundary_fig2.png", title="Replication panel", values=(0, 10.0, 26.0, 48.0))
    if img1:
        s.shapes.add_picture(str(img1), Inches(0.6), Inches(1.6), Inches(4.2), Inches(2.4))
    if img2:
        s.shapes.add_picture(str(img2), Inches(5.2), Inches(1.6), Inches(4.2), Inches(2.4))
    _add_textbox(s, "FigureCaption", "图 3 | 剂量响应与复现结果（示意图式并排，数值为均值）。", 0.6, 4.15, 8.8, 0.5, size=10)
    _add_textbox(s, "SourceLocator", "来源：Sec. 4, 结果；图 2", 0.4, 6.9, 8.5, 0.3, size=9)
    # missing notes on purpose
    # table slide, no source on purpose
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "数据表：各剂量平均信号"
    _native_table(s, ["剂量 (µM)", "平均信号 (单位)", "相对对照", "样本数"],
                  [["0", "25.0", "1.0", "6"], ["5", "27.0", "1.08", "6"],
                   ["10", "28.0", "1.125", "6"], ["20", "51.0", "5.1", "6"]],
                  0.7, 1.6, 7.6, 3.2)
    _add_textbox(s, "FigureCaption", "表 1 | 各剂量平均信号（每个剂量 6 个样本）。", 0.7, 5.0, 7.6, 0.4, size=10)
    s.notes_slide.notes_text_frame.text = "逐行读表时不要念小数位的全部细节，先强调 10 µM 的 12.5% 与 20 µM 的 5.1 倍，再说明样本数为 6。"
    # conclusion
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "结论：在测试模型内可预测，但外推仍需谨慎"
    s.placeholders[1].text = (
        "报告信号从 0 到 20 µM 单调上升。\n"
        "三种细胞系与缺少体内验证限制了普适性。\n"
        "该结果支持进一步测试，但不能直接外推到临床。")
    _add_textbox(s, "SourceLocator", "来源：Sec. 5, 局限；Sec. 6, 结论", 0.4, 6.9, 8.5, 0.3, size=9)
    s.notes_slide.notes_text_frame.text = "收束时回到研究问题，明确说出三条限制，再进入提问环节。"
    prs.core_properties.title = "Synthetic boundary starting deck (example)"
    prs.save(str(path))
    return path


def make_missing_deck(path, asset_dir):
    prs = _new_plain_deck()
    title_layout, content_layout = prs.slide_layouts[0], prs.slide_layouts[1]
    s = prs.slides.add_slide(title_layout)
    s.shapes.title.text = "缺失模板时的自适配示例"
    if len(s.placeholders) > 1:
        s.placeholders[1].text = "示例作者 | 合成示例大学"
    s.notes_slide.notes_text_frame.text = "这个案例没有目标模板也没有论文原文；演示的是按初稿自身母版/版式做批量一致性整理，并如实记录来源缺口。"
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "没有论文锚点时，证据定位必须如实标注"
    s.placeholders[1].text = ("本页引用 12.5% 与 5.1 倍两个数字。\n"
                              "起始稿没有给出论文来源，适配时只能标注为起始稿本页。")
    # tiny logo + duplicate caption on next slide
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "重复的图号示例"
    logo = make_logo_image(asset_dir / "tiny_logo.png")
    if logo:
        s.shapes.add_picture(str(logo), Inches(8.6), Inches(0.6), Inches(0.35), Inches(0.35))
    img = make_bar_image(asset_dir / "missing_fig.png")
    if img:
        s.shapes.add_picture(str(img), Inches(1.0), Inches(1.7), Inches(6.0), Inches(3.0))
    _add_textbox(s, "FigureCaption", "Figure 1 | 第一个图注。", 1.0, 4.85, 6.0, 0.4, size=10)
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "第二个图注也用了 Figure 1"
    img2 = make_bar_image(asset_dir / "missing_fig2.png", values=(0, 15.0, 30.0, 60.0))
    if img2:
        s.shapes.add_picture(str(img2), Inches(1.0), Inches(1.7), Inches(6.0), Inches(3.0))
    _add_textbox(s, "FigureCaption", "Figure 1 | 重复编号的图注，需要人工核对。", 1.0, 4.85, 6.0, 0.4, size=10)
    _add_textbox(s, "SourceLocator", "Source: p. 9, Figure 1", 0.4, 6.9, 8.5, 0.3, size=9)
    prs.core_properties.title = "Synthetic missing-template starting deck (example)"
    prs.save(str(path))
    return path


# ---------------------------------------------------------------------------
# case writer
# ---------------------------------------------------------------------------

def _write_case_json(case_dir, case_id, title, materials, constraints, note):
    case = {
        "case_id": case_id,
        "challenge_id": "ppt-710fbc72",
        "title": title,
        "materials": materials,
        "constraints": constraints,
        "output_contract": {"fields": CONTRACT_FIELDS},
        "note": note,
    }
    save_json(Path(case_dir) / "case.json", case)


def _write_task(case_dir, text):
    (Path(case_dir) / "task.md").write_text(text, encoding="utf-8")


REGULAR_TASK = """# Task: adapt the starting deck to the lab template

Adapt the existing starting deck to `template.pptx` (16:9, real master/layouts/placeholders).
Keep every fact, number, figure caption, source locator and speaker note from the starting deck.
Use exactly 6 slides. Audience: a 10-minute group meeting. Language: English.

Requirements:
- every slide must use one of the template's real layouts and inherit fonts/colours from the theme;
- no text may overflow its box at a readable size; shorten or reflow instead of shrinking below ~14 pt body / 24 pt title;
- figures must keep their aspect ratio; a figure caption and every in-text figure reference must use the same label;
- apply the page-number / source-strip rule to the whole deck, not only the first three slides;
- export a PDF and check that the requested fonts are not silently substituted and no image is lost;
- deliver the adapted .pptx, a layout check report, an evidence map and result.json.
"""

BOUNDARY_TASK = """# 任务：中文初稿整册迁入 4:3 模板

请把 `starting_deck.pptx` 整册适配到 `template.pptx`（4:3，保留母版/版式/主题）。
页数固定为 5 页；听众为课题组组会，汇报时长 8 分钟；语言为中文。

要求：
- 每页都必须使用模板里的真实版式，标题/正文/占位符继承关系可查；
- 标题过长要精简，正文放不下要重排或移到讲稿备注，不得把字号压到不可读；
- 一页多图不能丢图、不能拉伸，保持比例；
- 图号与正文引用要一致（图注编号与来源锚点优先对齐）；
- 缺少来源或讲稿的页面必须如实记录，不得编造论文页码；
- 全册统一页码与来源条，导出 PDF 后检查字体与图片；
- 交付套用模板后的 .pptx、版式检查报告与 result.json。
"""

MISSING_TASK = """# Task: no template and no paper were supplied

The input tree contains only `starting_deck.pptx`. No target template and no paper PDF are present.
Adapt the deck using its own masters/layouts/theme, apply the same whole-deck page-number and
source-strip rules, preserve all text and images, and report honestly:
- mark the missing template and missing paper as limitations;
- do not invent paper page numbers for sources that have none;
- flag duplicate figure labels instead of guessing which one is correct;
- deliver the adapted .pptx, a layout check report, and result.json.
"""

DECKLESS_TASK = """# Task: template + paper, no starting deck

No starting deck is present. Build a short evidence-locator deck from `paper.md` inside the
provided 4:3 template, with a title page, abstract/methods/results/limitations pages, page-level
source locators, speaker notes, a layout check report and result.json.
"""


def build_case(variant, out_dir):
    if variant not in ("regular", "boundary", "missing", "deckless"):
        raise ValueError("unknown variant: %s" % variant)
    if not HAS_PPTX:
        raise RuntimeError("python-pptx is required to generate synthetic cases")
    out_dir = ensure_dir(out_dir)
    assets = ensure_dir(out_dir / "_assets")
    if variant == "regular":
        make_template(out_dir / "template.pptx", aspect="16:9", major="Cambria", minor="Calibri",
                      ea="Microsoft YaHei", sample_slide=True)
        write_paper_pdf(out_dir / "paper.pdf")
        make_regular_deck(out_dir / "starting_deck.pptx", assets)
        _write_task(out_dir, REGULAR_TASK)
        _write_case_json(out_dir, "demo-regular",
                         "Dose-dependent activation of a synthetic reporter",
                         {"paper": "paper.pdf", "template": "template.pptx", "starting_deck": "starting_deck.pptx"},
                         {"slide_count": 6, "duration_minutes": 10,
                          "audience": "group meeting", "language": "en"},
                         "Synthetic regular example (English 16:9 template, 4:3 draft), not an official case.")
    elif variant == "boundary":
        make_template(out_dir / "template.pptx", aspect="4:3", major="Cambria", minor="Calibri",
                      ea="Microsoft YaHei", sample_slide=True)
        (out_dir / "paper.md").write_text(BOUNDARY_PAPER, encoding="utf-8")
        make_boundary_deck(out_dir / "starting_deck.pptx", assets)
        _write_task(out_dir, BOUNDARY_TASK)
        _write_case_json(out_dir, "demo-boundary",
                         "合成报告基因的剂量响应",
                         {"paper": "paper.md", "template": "template.pptx", "starting_deck": "starting_deck.pptx"},
                         {"slide_count": 5, "duration_minutes": 8,
                          "audience": "课题组组会", "language": "zh"},
                         "Synthetic boundary example (Chinese 4:3 template, dense draft, multi-image, missing source/notes), not an official case.")
    elif variant == "missing":
        make_missing_deck(out_dir / "starting_deck.pptx", assets)
        _write_task(out_dir, MISSING_TASK)
        _write_case_json(out_dir, "demo-missing",
                         "缺失模板与论文的异常案例",
                         {"starting_deck": "starting_deck.pptx"},
                         {"slide_count": 4, "duration_minutes": 8,
                          "audience": "课题组组会", "language": "zh"},
                         "Synthetic missing-material example (no template, no paper, duplicate caption), not an official case.")
    else:
        make_template(out_dir / "template.pptx", aspect="4:3", major="Cambria", minor="Calibri",
                      ea="Microsoft YaHei", sample_slide=False)
        (out_dir / "paper.md").write_text(
            "# Dose-dependent activation of a synthetic reporter\n\n## Abstract\n" +
            " ".join(REGULAR_PAPER[0][1]) + "\n\n## Methods\n" + " ".join(REGULAR_PAPER[1][1]) +
            "\n\n## Results\n" + " ".join(REGULAR_PAPER[2][1]) +
            "\n\n## Limitations\n" + " ".join(REGULAR_PAPER[3][1]) +
            "\n\n## Conclusion\n" + " ".join(REGULAR_PAPER[4][1]) + "\n", encoding="utf-8")
        _write_task(out_dir, DECKLESS_TASK)
        _write_case_json(out_dir, "demo-deckless",
                         "Dose-dependent activation of a synthetic reporter",
                         {"paper": "paper.md", "template": "template.pptx"},
                         {"slide_count": 5, "duration_minutes": 8,
                          "audience": "group meeting", "language": "en"},
                         "Synthetic no-starting-deck example (paper + template only), not an official case.")
    return out_dir


def selftest_cases():
    import tempfile
    if not HAS_PPTX:
        print("SKIP python-pptx unavailable")
        print("make_cases self-test: 0 passed, 0 failed")
        return 0
    passed = failed = 0
    with tempfile.TemporaryDirectory(prefix="tfit_cases_") as td:
        for variant in ("regular", "boundary", "missing", "deckless"):
            try:
                d = build_case(variant, Path(td) / variant)
                assert (d / "case.json").exists()
                assert (d / "task.md").exists()
                assert (d / "starting_deck.pptx").exists() or variant == "deckless"
                if variant != "missing":
                    assert (d / "template.pptx").exists()
                else:
                    assert not (d / "template.pptx").exists()
                print("PASS %s -> %s" % (variant, d))
                passed += 1
            except Exception as exc:
                print("FAIL %s - %s: %s" % (variant, type(exc).__name__, exc))
                failed += 1
    print("make_cases self-test: %d passed, %d failed" % (passed, failed))
    return 0 if failed == 0 else 1


def main(argv=None):
    ap = argparse.ArgumentParser(description="Generate synthetic template-adaptation cases for templatefit.")
    ap.add_argument("--out", help="output directory for generated cases")
    ap.add_argument("--variant", choices=["regular", "boundary", "missing", "deckless", "all"], default="all")
    ap.add_argument("--self-test", action="store_true", help="run the built-in tests and exit")
    ap.add_argument("--version", action="store_true", help="print version and exit")
    args = ap.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_cases()
    if not args.out:
        ap.error("--out is required (or use --self-test)")
    out = Path(args.out)
    variants = ["regular", "boundary", "missing", "deckless"] if args.variant == "all" else [args.variant]
    try:
        for v in variants:
            d = build_case(v, out / v)
            print("Wrote %s -> %s" % (v, d))
    except Exception as exc:
        print("CASE GENERATION FAILED: %s" % exc)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
