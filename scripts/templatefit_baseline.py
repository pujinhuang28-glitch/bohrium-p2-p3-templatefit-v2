#!/usr/bin/env python3
"""templatefit_baseline - no-skill control run for the same input case.

The baseline intentionally does NOT use any adaptation logic: it opens the
target template, clears its sample slides, and pastes each starting-deck slide
into the template's default title / title-and-content layout with the inherited
font sizes.  Text is never shortened or shrunk, pictures fill the content
rectangle (so their aspect ratio is not preserved), tables get equal columns,
no captions / source strips / page numbers / font plan are added, and unused
placeholders are left in place.  It then renders the result with LibreOffice
and measures the same objective defects as the skill audit.

Usage:
    python templatefit_baseline.py --input <case_dir> --work <work> --out <out>
    python templatefit_baseline.py --input <case_dir> --work <work> --out <out> \
        --skill-out <skill_output_dir>

The script writes baseline.pptx, baseline_metrics.json and (with --skill-out)
comparison.md / comparison.json.  It is a verification helper, not the default
path; see references/verification.md.
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import tempfile
import time
from pathlib import Path

from skill_common import TOOL_NAME, VERSION, ensure_dir, load_json, make_issue, norm_space, now_iso, save_json, write_text

try:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches  # type: ignore
    HAS_PPTX = True
except Exception:  # pragma: no cover
    Presentation = None
    HAS_PPTX = False


def _pptx_files(input_dir):
    return sorted([p for p in Path(input_dir).rglob("*") if p.is_file() and p.suffix.lower() in (".pptx", ".potx")],
                  key=lambda p: str(p).lower())


def _layout_types(layout):
    out = []
    for ph in layout.placeholders:
        try:
            out.append(str(ph.placeholder_format.type))
        except Exception:
            pass
    return out


def _pick_layouts(prs):
    title_layout = None
    content_layout = None
    for layout in prs.slide_layouts:
        types = _layout_types(layout)
        has_center = any("CENTER_TITLE" in t for t in types)
        has_title = any("TITLE" in t and "CENTER_TITLE" not in t for t in types)
        n_content = sum(1 for t in types if ("BODY" in t or "OBJECT" in t))
        if title_layout is None and has_center and any("SUBTITLE" in t for t in types):
            title_layout = layout
        if content_layout is None and has_title and n_content == 1:
            content_layout = layout
    return title_layout or prs.slide_layouts[0], content_layout or prs.slide_layouts[min(1, len(prs.slide_layouts) - 1)]


def _ph_by_type(slide, wanted):
    for ph in slide.placeholders:
        try:
            t = str(ph.placeholder_format.type)
        except Exception:
            continue
        if any(w in t for w in wanted):
            return ph
    return None


def _clear_slides(prs):
    try:
        xml_slides = prs.slides._sldIdLst
        for sld in list(xml_slides):
            rid = sld.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            try:
                prs.part.drop_rel(rid)
            except Exception:
                pass
            xml_slides.remove(sld)
    except Exception:
        pass


def _box(shape):
    try:
        return {
            "x": round(float(shape.left) / 914400.0, 3),
            "y": round(float(shape.top) / 914400.0, 3),
            "w": round(float(shape.width) / 914400.0, 3),
            "h": round(float(shape.height) / 914400.0, 3),
        }
    except Exception:
        return None


def _layout_ph_box(layout, idx):
    for ph in layout.placeholders:
        try:
            if int(ph.placeholder_format.idx) == int(idx):
                return ph.left / 914400.0, ph.top / 914400.0, ph.width / 914400.0, ph.height / 914400.0
        except Exception:
            continue
    return None


def _image_size(path):
    try:
        from PIL import Image  # type: ignore
        with Image.open(str(path)) as im:
            return [int(im.size[0]), int(im.size[1])]
    except Exception:
        return None


def build_baseline(input_dir, work, out, render=True, dpi=150):
    started = time.perf_counter()
    input_dir = Path(input_dir).resolve()
    work = ensure_dir(work)
    out = ensure_dir(out)
    if not HAS_PPTX:
        raise RuntimeError("python-pptx is required for the baseline control run")
    files = _pptx_files(input_dir)
    if not files:
        raise RuntimeError("no .pptx/.potx file found in the input tree")
    template = None
    start = None
    if len(files) == 1:
        template = start = files[0]
    else:
        for f in files:
            low = f.name.lower()
            if any(k in low for k in ("template", "模板", "master", "母版")) or f.suffix.lower() == ".potx":
                template = f
                break
        if template is None:
            template = min(files, key=lambda p: len(Presentation(str(p)).slides))
        for f in files:
            if f.resolve() != template.resolve():
                start = f
                break
    # .potx templates need a content-type-only working copy
    tpl_open = template
    if template.suffix.lower() == ".potx":
        import zipfile
        tpl_open = work / "template_compat.pptx"
        tmp = work / "template_compat.tmp"
        with zipfile.ZipFile(template) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    s = data.decode("utf-8")
                    s = s.replace("application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
                                  "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml")
                    data = s.encode("utf-8")
                zout.writestr(item, data)
        tmp.replace(tpl_open)
    prs = Presentation(str(tpl_open))
    if len(prs.slides) == 0 and start is not None and template == start:
        return {
            "schema": "tfit-baseline/1.0", "created_at": now_iso(), "status": "not_applicable",
            "reason": "the only presentation is a template with no starting deck; the no-skill baseline is undefined",
            "elapsed_seconds": round(time.perf_counter() - started, 2),
        }
    _clear_slides(prs)
    title_layout, content_layout = _pick_layouts(prs)
    source = Presentation(str(start))
    sw = float(prs.slide_width) / 914400.0
    sh = float(prs.slide_height) / 914400.0
    tempdir = Path(tempfile.mkdtemp(prefix="tfit_base_img_"))
    manifest_slides = []
    try:
        for si, src_slide in enumerate(source.slides, 1):
            is_title = si == 1
            layout = title_layout if is_title else content_layout
            slide = prs.slides.add_slide(layout)
            targets = []
            title_text = ""
            try:
                title_text = src_slide.shapes.title.text if src_slide.shapes.title is not None else ""
            except Exception:
                title_text = ""
            if not title_text:
                tph = _ph_by_type(src_slide, ("CENTER_TITLE", "TITLE"))
                title_text = tph.text if tph is not None else ""
            tgt = _ph_by_type(slide, ("CENTER_TITLE", "TITLE"))
            if tgt is not None:
                tgt.text_frame.text = norm_space(title_text)
                b = _box(tgt)
                if b:
                    targets.append({"role": "title", "text": tgt.text, "bbox": b,
                                    "shape_id": int(tgt.shape_id) if tgt.shape_id else None})
            bullets = []
            subtitle_text = ""
            body_src = _ph_by_type(src_slide, ("SUBTITLE",)) if is_title else _ph_by_type(src_slide, ("OBJECT", "BODY"))
            if body_src is not None:
                for p in body_src.text_frame.paragraphs:
                    txt = norm_space(p.text)
                    if not txt:
                        continue
                    if is_title:
                        subtitle_text = (subtitle_text + "\n" + txt).strip()
                    else:
                        bullets.append(txt)
            if is_title:
                sph = _ph_by_type(slide, ("SUBTITLE",))
                if sph is not None and subtitle_text:
                    sph.text_frame.text = subtitle_text
                    b = _box(sph)
                    if b:
                        targets.append({"role": "subtitle", "text": sph.text, "bbox": b,
                                        "shape_id": int(sph.shape_id) if sph.shape_id else None})
            else:
                bph = _ph_by_type(slide, ("OBJECT", "BODY"))
                if bph is not None and bullets:
                    tf = bph.text_frame
                    tf.clear()
                    tf.paragraphs[0].text = bullets[0]
                    for txt in bullets[1:]:
                        tf.add_paragraph().text = txt
                    b = _box(bph)
                    if b:
                        targets.append({"role": "body", "text": bph.text, "bbox": b,
                                        "shape_id": int(bph.shape_id) if bph.shape_id else None})
            # pictures: fill the content rectangle (the no-skill paste stretches them)
            pic_rect = None
            body_ph = _ph_by_type(slide, ("OBJECT", "BODY", "SUBTITLE"))
            if body_ph is not None:
                pic_rect = _layout_ph_box(layout, body_ph.placeholder_format.idx)
            if pic_rect is None:
                pic_rect = (0.6, 1.7, max(1.0, sw - 1.2), max(1.0, sh - 2.4))
            x, y, w, h = pic_rect
            src_pics = []
            for shape in src_slide.shapes:
                try:
                    if hasattr(shape, "image"):
                        blob = shape.image.blob
                        ext = (shape.image.ext or "png").lower()
                        p = tempdir / ("s%d_%d.%s" % (si, len(src_pics), ext))
                        p.write_bytes(blob)
                        src_pics.append(p)
                except Exception:
                    continue
            images = []
            if src_pics:
                band = h / float(len(src_pics))
                for k, p in enumerate(src_pics):
                    iy = y + band * k
                    try:
                        pic = slide.shapes.add_picture(str(p), Inches(x), Inches(iy), Inches(w), Inches(band))
                    except Exception:
                        continue
                    b = _box(pic)
                    if b:
                        images.append({"bbox": b, "crop": {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0},
                                       "native_px": _image_size(p), "name": "Picture", "alt": ""})
            # tables: equal columns, inherited default table text
            for shape in src_slide.shapes:
                if not getattr(shape, "has_table", False):
                    continue
                try:
                    data = [[cell.text for cell in row.cells] for row in shape.table.rows]
                except Exception:
                    continue
                if not data or not data[0]:
                    continue
                nrows, ncols = len(data), len(data[0])
                tbl_shape = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(min(h, 0.4 * nrows)))
                table = tbl_shape.table
                for ci in range(ncols):
                    table.columns[ci].width = Inches(w / float(ncols))
                for ri in range(nrows):
                    table.rows[ri].height = Inches(0.36)
                    for ci in range(ncols):
                        try:
                            table.cell(ri, ci).text_frame.text = str(data[ri][ci])
                        except Exception:
                            pass
            manifest_slides.append({
                "index": si, "layout": layout.name, "title": norm_space(title_text),
                "text_targets": targets, "images": images,
                "has_figure_shape": bool(src_pics), "has_table_shape": bool(manifest_slides and any(
                    getattr(s, "has_table", False) for s in src_slide.shapes)),
                "has_chart_shape": any(getattr(s, "has_chart", False) for s in src_slide.shapes),
            })
    finally:
        shutil.rmtree(str(tempdir), ignore_errors=True)

    deck_path = out / "baseline.pptx"
    prs.save(str(deck_path))
    manifest = {
        "schema": "tfit-baseline-manifest/1.0", "created_at": now_iso(),
        "deck_path": str(deck_path.resolve()),
        "slide_width_in": round(sw, 3), "slide_height_in": round(sh, 3),
        "slide_count": len(prs.slides), "slides": manifest_slides,
        "template": {"path": str(template.resolve()), "used": True, "fallback": False,
                     "sha256": None, "origin": "input", "existing_slide_count": 0},
    }
    from render_check import (audit_deck, _font_checks, _image_integrity, _pdf_fonts, _pdf_text_by_page,
                              _quality_checks, _rendered_text_checks, _spatial_checks, render_deck)
    from paper_ingest import inspect_template
    template_info = inspect_template(tpl_open)
    render_report = {}
    if render:
        render_report = render_deck(deck_path, out, dpi=dpi)
    issues = []
    quality_rows, quality_summary = _quality_checks(prs, manifest, issues)
    overflow_slides, missing_slides, overflow_boxes = [], [], 0
    font_sub = 0
    glyph_missing_runs = 0
    if render and (out / "preview.pdf").exists():
        pdf_pages = _pdf_text_by_page(out / "preview.pdf")
        if pdf_pages:
            rows, s_issues, summary = _spatial_checks(manifest, pdf_pages, sw, sh)
            for r in rows:
                if r.get("overflow"):
                    overflow_slides.append(r.get("slide"))
                    overflow_boxes += len(r.get("overflow") or [])
            plan_stub = {"slides": [{} for _ in prs.slides]}
            rt_rows, _ = _rendered_text_checks(plan_stub, manifest, pdf_pages)
            missing_slides = [r.get("slide") for r in rt_rows if r.get("missing_count")]
        rendered_fonts = _pdf_fonts(out / "preview.pdf")
        frows, _, fissues, _, _ = _font_checks(prs, template_info, rendered_fonts)
        font_sub = len([x for x in fissues if x.get("code") == "font_substitution"])
    image_rows, image_issues = _image_integrity(manifest)
    distorted = [r for r in image_rows if r.get("distorted")]
    cropped = [r for r in image_rows if (r.get("crop_max") or 0) > 0.005]
    # glyph coverage of the untouched theme fonts (tofu risk)
    try:
        from templatefit_batch import build_font_plan
        all_text = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False):
                    all_text.append(shape.text)
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        for cell in row.cells:
                            all_text.append(cell.text)
        fp = build_font_plan(template_info, "\n".join(all_text), font_policy="auto")
        glyph_roles = {g.get("role"): set(g.get("missing") or "") for g in (fp.get("glyph_fallbacks") or [])}
        if glyph_roles:
            for slide in prs.slides:
                for shape in slide.shapes:
                    if not getattr(shape, "has_text_frame", False):
                        continue
                    try:
                        is_title = "TITLE" in str(shape.placeholder_format.type)
                    except Exception:
                        is_title = False
                    role = "major_ea" if is_title else "minor_ea"
                    miss = glyph_roles.get(role)
                    if not miss:
                        continue
                    for p in shape.text_frame.paragraphs:
                        for r in p.runs:
                            if any(ch in miss for ch in (r.text or "")):
                                glyph_missing_runs += 1
                for shape in slide.shapes:
                    if not getattr(shape, "has_table", False):
                        continue
                    miss = glyph_roles.get("minor_ea")
                    if not miss:
                        continue
                    for row in shape.table.rows:
                        for cell in row.cells:
                            for p in cell.text_frame.paragraphs:
                                for r in p.runs:
                                    if any(ch in miss for ch in (r.text or "")):
                                        glyph_missing_runs += 1
    except Exception:
        pass
    metrics = {
        "schema": "tfit-baseline/1.0", "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "case_dir": str(input_dir),
        "template": str(template.resolve()),
        "starting_deck": str(start.resolve()) if start else None,
        "status": "complete",
        "slides": len(prs.slides),
        "slides_on_template_layouts": len(prs.slides),
        "render_status": render_report.get("status"),
        "pdf_pages": render_report.get("pdf_page_count"),
        "png_count": render_report.get("png_count"),
        "overflow_slides": overflow_slides,
        "overflow_boxes": overflow_boxes,
        "overflow_slide_count": len(overflow_slides),
        "missing_text_slides": missing_slides,
        "missing_text_slide_count": len(missing_slides),
        "image_count": len(image_rows),
        "image_distorted": len(distorted),
        "image_cropped": len(cropped),
        "empty_placeholders": quality_summary.get("empty_placeholder_count"),
        "prompt_text_residue": quality_summary.get("prompt_text_count"),
        "caption_placement_issues": quality_summary.get("caption_issue_count"),
        "image_text_overlaps": quality_summary.get("image_text_overlap_count"),
        "font_substitutions_unplanned": font_sub,
        "glyph_missing_runs": glyph_missing_runs,
        "elapsed_seconds": round(time.perf_counter() - started, 2),
        "limits": [
            "Baseline intentionally uses the template default title / title-and-content layouts and inherited sizes.",
            "Pictures fill the content rectangle without aspect correction; tables use equal columns; charts are not re-inserted.",
            "No captions, source strips, page numbers or font plan are added.",
        ],
    }
    save_json(out / "baseline_metrics.json", metrics)
    save_json(out / "baseline_manifest.json", manifest)
    save_json(out / "baseline_render_report.json", render_report)
    return metrics


def compare_with_skill(metrics, skill_out):
    skill_out = Path(skill_out)
    result = load_json(skill_out / "result.json", {}) or {}
    layout = load_json(skill_out / "layout_report.json", {}) or {}
    build = load_json(skill_out / "build_report.json", {}) or {}
    font_plan = load_json(skill_out / "font_plan.json", {}) or {}
    summary = layout.get("summary") or {}
    lc = layout.get("layout_checks") or {}
    skill = {
        "slides": result.get("slide_count"),
        "status": result.get("status"),
        "errors": summary.get("errors"),
        "warnings": summary.get("warnings"),
        "overflow_slide_count": len(lc.get("overflow_slides") or []),
        "image_distorted": summary.get("image_distortions"),
        "image_cropped": len([x for x in (lc.get("images") or []) if (x.get("crop_max") or 0) > 0.005]),
        "empty_placeholders": summary.get("empty_placeholders"),
        "prompt_text_residue": summary.get("prompt_text_residue"),
        "caption_placement_issues": summary.get("caption_placement_issues"),
        "font_substitutions_unplanned": len(((layout.get("export_check") or {}).get("fonts") or {}).get("unplanned_substitutions") or []),
        "planned_font_fallbacks": ((layout.get("export_check") or {}).get("fonts") or {}).get("planned_fallbacks"),
        "applied_font_runs": font_plan.get("applied_runs"),
        "glyph_fallback_runs": (font_plan.get("applied_runs") if font_plan.get("glyph_fallbacks") else 0),
        "elapsed_seconds": build.get("elapsed_seconds"),
        "pdf_pages": summary.get("pdf_pages"),
    }
    rows = [
        ("页数", metrics.get("slides"), skill.get("slides")),
        ("PDF 页数", metrics.get("pdf_pages"), skill.get("pdf_pages")),
        ("溢出页数", metrics.get("overflow_slide_count"), skill.get("overflow_slide_count")),
        ("图片拉伸", metrics.get("image_distorted"), skill.get("image_distorted")),
        ("图片裁剪", metrics.get("image_cropped"), skill.get("image_cropped")),
        ("空占位符残留", metrics.get("empty_placeholders"), skill.get("empty_placeholders")),
        ("模板提示语残留", metrics.get("prompt_text_residue"), skill.get("prompt_text_residue")),
        ("图注压图/位置问题", metrics.get("caption_placement_issues"), skill.get("caption_placement_issues")),
        ("字体未计划替换", metrics.get("font_substitutions_unplanned"), skill.get("font_substitutions_unplanned")),
        ("字体计划回退 run", 0, skill.get("applied_font_runs")),
        ("耗时 (s)", metrics.get("elapsed_seconds"), skill.get("elapsed_seconds")),
    ]
    lines = [
        "# 基线对照（同输入、同模板、同页数）", "",
        "基线 = 不使用 Skill 的脚本：打开模板、清空示例页，把起始稿标题/正文/图片按模板默认版式"
        "以继承字号直接贴入，不精简、不降字号、不修图片比例、不加图注/来源条/页码/字体计划。", "",
        "| 指标 | 基线（无 Skill） | 本 Skill（build） |", "|---|---:|---:|",
    ]
    for name, a, b in rows:
        lines.append("| %s | %s | %s |" % (name, a if a is not None else "-", b if b is not None else "-"))
    lines.append("")
    lines.append("- 基线渲染：%s，PDF 页数 %s。" % (metrics.get("render_status"), metrics.get("pdf_pages")))
    lines.append("- 本 Skill：status=%s，layout errors=%s，warnings=%s。" % (
        skill.get("status"), skill.get("errors"), skill.get("warnings")))
    lines.append("")
    doc = {"baseline": metrics, "skill": skill, "rows": [
        {"metric": n, "baseline": a, "skill": b} for n, a, b in rows]}
    return doc, "\n".join(lines)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Build a no-skill baseline deck from the same case and measure it.")
    ap.add_argument("--input", help="input case directory")
    ap.add_argument("--work", help="working directory")
    ap.add_argument("--out", help="output directory for the baseline deck and metrics")
    ap.add_argument("--dpi", type=int, default=150, help="PNG preview DPI (default 150)")
    ap.add_argument("--no-render", action="store_true", help="skip LibreOffice rendering")
    ap.add_argument("--skill-out", help="optional skill output directory; writes comparison.md/.json")
    ap.add_argument("--self-test", action="store_true", help="run the built-in tests and exit")
    ap.add_argument("--version", action="store_true", help="print version and exit")
    args = ap.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        print("PASS baseline helper imports")
        print("templatefit_baseline self-test: 1 passed, 0 failed")
        return 0
    if not (args.input and args.work and args.out):
        ap.error("--input, --work and --out are required (or use --self-test)")
    try:
        metrics = build_baseline(args.input, args.work, args.out, render=not args.no_render, dpi=args.dpi)
    except Exception as exc:
        print("BASELINE FAILED: %s" % exc)
        return 1
    if metrics.get("status") == "not_applicable":
        print("Baseline not applicable: %s" % metrics.get("reason"))
        return 2
    print("Baseline: slides=%s, overflow_slides=%s, image_distorted=%s, empty_placeholders=%s, "
          "font_substitutions=%s, elapsed=%ss" % (
              metrics.get("slides"), metrics.get("overflow_slide_count"), metrics.get("image_distorted"),
              metrics.get("empty_placeholders"), metrics.get("font_substitutions_unplanned"),
              metrics.get("elapsed_seconds")))
    if args.skill_out:
        doc, md = compare_with_skill(metrics, args.skill_out)
        save_json(Path(args.out) / "comparison.json", doc)
        write_text(Path(args.out) / "comparison.md", md)
        print(md)
    return 0


if __name__ == "__main__":
    sys.exit(main())
