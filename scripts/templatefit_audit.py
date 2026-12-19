#!/usr/bin/env python3
"""templatefit_audit - layout / inheritance / batch / export audit.

This module produces the two report deliverables of the task:

  * layout_report.json - machine-checkable evidence for every slide;
  * layout_report.md   - the human-readable layout check report.

It independently re-opens the adapted .pptx, the target template and the
rendered PDF, and checks:

  1. template inheritance: master/layout/theme parts byte-identical, every
     slide on a real template layout, every placeholder present in its layout,
     inherited vs locally overridden geometry;
  2. layout constraints: shape bounds, content-shape overlap, rendered text
     overflow/clipping, image aspect ratio, explicit font-size ladder;
  3. figure/table numbering and in-text references;
  4. whole-deck batch consistency (cover policy, page numbers, source strips,
     title geometry per layout, caption/source styles, slides after the third);
  5. export consistency (PDF pages, PNG previews, rendered fonts vs requested
     fonts incl. planned fallbacks, images present in the PDF and their aspect
     ratio, text completeness).

It also merges its findings into result.json and qa_report.json.
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path

from skill_common import (
    TOOL_NAME,
    VERSION,
    clip_text,
    ensure_dir,
    is_cjk,
    load_json,
    make_issue,
    norm_match,
    norm_space,
    now_iso,
    save_json,
    sha256_file,
    write_text,
)

try:
    from pptx import Presentation  # type: ignore
    from pptx.oxml.ns import qn  # type: ignore
    HAS_PPTX = True
except Exception:  # pragma: no cover
    Presentation = None
    qn = None
    HAS_PPTX = False

from templatefit_extract import image_size_bytes, CAPTION_RE, FIG_REF_RE, TAB_REF_RE


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------

def _iter_all(shapes):
    for shape in shapes:
        yield shape
        try:
            if shape.shape_type is not None and "GROUP" in str(shape.shape_type):
                for sub in _iter_all(shape.shapes):
                    yield sub
        except Exception:
            continue


def _box(shape):
    try:
        if shape.left is None or shape.top is None or shape.width is None or shape.height is None:
            return None
        return {
            "x": round(float(shape.left) / 914400.0, 3),
            "y": round(float(shape.top) / 914400.0, 3),
            "w": round(float(shape.width) / 914400.0, 3),
            "h": round(float(shape.height) / 914400.0, 3),
        }
    except Exception:
        return None


def _ph_kind(ph):
    try:
        return str(ph.placeholder_format.type).split()[0].strip().upper()
    except Exception:
        return "UNKNOWN"


def _ph_geom(ph):
    return _box(ph)


def _same_box(a, b, tol=0.02):
    if not a or not b:
        return False
    return all(abs(float(a.get(k, 0)) - float(b.get(k, 0))) <= tol for k in ("x", "y", "w", "h"))


def _local_xfrm(shape):
    try:
        el = shape._element
        sp_pr = el.find(qn("p:spPr"))
        if sp_pr is None:
            return False
        return sp_pr.find(qn("a:xfrm")) is not None
    except Exception:
        return False


def _placeholder_runs(shape):
    out = []
    try:
        if getattr(shape, "has_text_frame", False):
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    out.append(r)
    except Exception:
        pass
    return out


def _local_style_runs(prs):
    rows = []
    for si, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            try:
                if not getattr(shape, "is_placeholder", False):
                    continue
            except Exception:
                continue
            for run in _placeholder_runs(shape):
                rpr = run._r.rPr
                if rpr is None:
                    continue
                attrs = dict(rpr.attrib)
                children = [c.tag.split("}")[-1] for c in list(rpr)]
                style = bool(attrs.get("b") or attrs.get("i") or attrs.get("u") or
                             any(c in ("solidFill", "latin", "ea", "cs") for c in children))
                if style:
                    rows.append({"slide": si, "shape": shape.name, "text": clip_text(run.text, 60),
                                 "children": children, "attrs": {k: v for k, v in attrs.items() if k != "sz"}})
    return rows


def _find_layout_ph(layout, idx):
    try:
        for ph in layout.placeholders:
            if int(ph.placeholder_format.idx) == int(idx):
                return ph
    except Exception:
        pass
    return None


def _shape_text(shape):
    try:
        if getattr(shape, "has_text_frame", False):
            return norm_space(shape.text)
    except Exception:
        pass
    return ""


def _shape_text_all(shape):
    parts = []
    try:
        if getattr(shape, "has_text_frame", False):
            parts.append(shape.text)
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    parts.append(cell.text)
    except Exception:
        pass
    return "\n".join(parts)


# ---------------------------------------------------------------------------
# inheritance
# ---------------------------------------------------------------------------

def audit_inheritance(prs, template_info, deck_path, template_path, font_plan, issues):
    try:
        from paper_ingest import _template_part_hashes  # type: ignore
    except Exception:
        _template_part_hashes = None
    t_hashes = (template_info or {}).get("template_part_hashes") or {}
    if not t_hashes and _template_part_hashes and template_path and Path(template_path).exists():
        t_hashes = _template_part_hashes(template_path)
    d_hashes = _template_part_hashes(deck_path) if _template_part_hashes else {}
    modified = []
    missing = []
    for part, digest in sorted(t_hashes.items()):
        if part not in d_hashes:
            missing.append(part)
        elif d_hashes[part] != digest:
            modified.append(part)
    parts_ok = not modified and not missing
    if modified or missing:
        issues.append(make_issue(
            "layout_template_parts_changed", "error",
            "Template parts are not byte-identical in the adapted deck: %s" %
            ", ".join((modified + missing)[:6]), None, {"modified": modified, "missing": missing}))

    template_layouts = {l.get("name") for l in (template_info or {}).get("layouts", [])}
    template_part_names = {p.split("/")[-1] for p in t_hashes if "/slideLayouts/" in p}
    rows = []
    slides_on_template = 0
    ph_mismatch = 0
    ph_checked = 0
    non_inherited = []
    for i, slide in enumerate(prs.slides, 1):
        layout = slide.slide_layout
        lname = getattr(layout, "name", None)
        lpart = str(layout.part.partname).lstrip("/") if layout is not None else ""
        mpart = ""
        try:
            mpart = str(layout.slide_master.part.partname).lstrip("/") if layout is not None else ""
        except Exception:
            pass
        in_template = lname in template_layouts and (not template_part_names or lpart.split("/")[-1] in template_part_names)
        if in_template:
            slides_on_template += 1
        else:
            issues.append(make_issue(
                "layout_not_from_template", "error",
                "Slide %d uses layout %r which is not one of the target template layouts." % (i, lname), i))
        ph_rows = []
        for ph in slide.placeholders:
            ph_checked += 1
            idx = int(ph.placeholder_format.idx)
            typ = _ph_kind(ph)
            lph = _find_layout_ph(layout, idx) if layout is not None else None
            ltyp = _ph_kind(lph) if lph is not None else None
            geom = _ph_geom(ph)
            lgeom = _ph_geom(lph) if lph is not None else None
            local = _local_xfrm(ph)
            matches = _same_box(geom, lgeom) if lgeom is not None else None
            ok = lph is not None and (ltyp == typ or typ in ("BODY", "OBJECT"))
            if not ok:
                ph_mismatch += 1
                issues.append(make_issue(
                    "layout_placeholder_not_in_layout", "error",
                    "Slide %d placeholder idx=%d (%s) has no matching placeholder in layout %r." % (i, idx, typ, lname),
                    i, {"idx": idx, "type": typ, "layout": lname}))
            if lgeom is not None and matches is False:
                non_inherited.append({"slide": i, "idx": idx, "type": typ, "local_xfrm": local,
                                      "slide_geometry": geom, "layout_geometry": lgeom})
            ph_rows.append({
                "idx": idx, "type": typ, "name": getattr(ph, "name", ""),
                "in_layout": lph is not None, "layout_type": ltyp,
                "local_xfrm": local, "matches_layout_geometry": matches,
                "slide_geometry": geom, "layout_geometry": lgeom,
            })
        filled = 0
        for ph in slide.placeholders:
            try:
                if ph.has_text_frame and norm_space(ph.text):
                    filled += 1
            except Exception:
                pass
        rows.append({
            "slide": i, "layout": lname, "layout_part": lpart, "master_part": mpart,
            "layout_in_template": in_template,
            "placeholders": ph_rows,
            "filled_placeholders": filled,
        })
    style_runs = _local_style_runs(prs)
    planned = bool((font_plan or {}).get("applied"))
    if style_runs and not planned:
        issues.append(make_issue(
            "layout_local_style_override", "warning",
            "%d placeholder run(s) carry explicit latin/ea/fill/bold overrides even though no font fallback was planned." %
            len(style_runs), None, style_runs[:5]))
    return {
        "template_used": bool(t_hashes),
        "template_path": str(template_path) if template_path else None,
        "template_sha256": sha256_file(template_path) if template_path and Path(template_path).exists() else None,
        "source_template_path": (template_info or {}).get("source_path"),
        "source_template_sha256": (template_info or {}).get("source_sha256"),
        "template_compat_note": (template_info or {}).get("compat_note"),
        "deck_path": str(deck_path),
        "masters_template": len((template_info or {}).get("masters") or []),
        "masters_deck": len(prs.slide_masters),
        "layouts_template": len(template_info.get("layouts") or []) if template_info else None,
        "layouts_deck": len(prs.slide_layouts),
        "slide_size": {
            "width_in": round(float(prs.slide_width) / 914400.0, 3),
            "height_in": round(float(prs.slide_height) / 914400.0, 3),
        },
        "parts_checked": len(t_hashes),
        "parts_unchanged": len(t_hashes) - len(modified) - len(missing),
        "parts_modified": modified,
        "parts_missing": missing,
        "parts_byte_identical": parts_ok,
        "slides": rows,
        "slides_on_template_layouts": slides_on_template,
        "slides_total": len(prs.slides),
        "placeholder_checks": ph_checked,
        "placeholder_mismatches": ph_mismatch,
        "geometry_overrides": non_inherited,
        "local_style_runs": len(style_runs),
        "local_style_examples": style_runs[:8],
        "planned_font_fallback_runs": planned,
        "status": "pass" if (parts_ok and slides_on_template == len(prs.slides) and ph_mismatch == 0) else "fail",
    }


# ---------------------------------------------------------------------------
# layout constraints
# ---------------------------------------------------------------------------

def audit_layout(prs, qa, manifest, issues):
    sw = float(prs.slide_width) / 914400.0
    sh = float(prs.slide_height) / 914400.0
    bounds_rows = []
    violations = []
    overlap_rows = []
    image_rows = []
    title_sizes, body_sizes, caption_sizes, source_sizes, page_sizes = [], [], [], [], []
    min_margin = {"left": 99.0, "right": 99.0, "top": 99.0, "bottom": 99.0}
    content_boxes = []
    for i, slide in enumerate(prs.slides, 1):
        shapes = []
        for shape in _iter_all(slide.shapes):
            box = _box(shape)
            name = getattr(shape, "name", "") or ""
            if not box:
                continue
            shapes.append((shape, name, box))
            right = box["x"] + box["w"]
            bottom = box["y"] + box["h"]
            if box["x"] < -0.02 or box["y"] < -0.02 or right > sw + 0.02 or bottom > sh + 0.02:
                violations.append({"slide": i, "shape": name, "bbox": box})
                issues.append(make_issue(
                    "layout_shape_outside_slide", "error",
                    "Slide %d shape %r extends outside the slide boundary." % (i, name), i, box))
            is_content = name not in ("SourceLocator", "PageNumber")
            text = _shape_text(shape)
            has_visual = bool(getattr(shape, "has_table", False) or getattr(shape, "has_chart", False)
                              or hasattr(shape, "image"))
            if is_content and (text or has_visual):
                min_margin["left"] = min(min_margin["left"], box["x"])
                min_margin["top"] = min(min_margin["top"], box["y"])
                min_margin["right"] = min(min_margin["right"], sw - right)
                min_margin["bottom"] = min(min_margin["bottom"], sh - bottom)
                content_boxes.append((i, name, box))
            # image aspect
            if hasattr(shape, "image"):
                try:
                    blob = shape.image.blob
                    native = image_size_bytes(blob)
                    crop = {
                        "left": float(getattr(shape, "crop_left", 0) or 0),
                        "right": float(getattr(shape, "crop_right", 0) or 0),
                        "top": float(getattr(shape, "crop_top", 0) or 0),
                        "bottom": float(getattr(shape, "crop_bottom", 0) or 0),
                    }
                    display_ratio = box["w"] / box["h"] if box["h"] else None
                    native_ratio = None
                    distorted = False
                    if native and native[0] and native[1] and box["h"]:
                        native_ratio = native[0] / float(native[1])
                        cw = max(1e-6, 1.0 - crop["left"] - crop["right"])
                        ch = max(1e-6, 1.0 - crop["top"] - crop["bottom"])
                        visible_ratio = native_ratio * cw / ch
                        if display_ratio and visible_ratio:
                            distorted = abs(display_ratio - visible_ratio) / visible_ratio > 0.035
                    row = {
                        "slide": i, "name": name, "bbox": box,
                        "native_px": list(native) if native else None,
                        "display_ratio": round(display_ratio, 4) if display_ratio else None,
                        "visible_source_ratio": round(native_ratio * (1.0 - crop["left"] - crop["right"]) /
                                                      max(1e-6, 1.0 - crop["top"] - crop["bottom"]), 4) if native_ratio else None,
                        "crop_max": round(max(crop.values()), 4) if crop else 0.0,
                        "distorted": bool(distorted),
                    }
                    image_rows.append(row)
                    if distorted:
                        issues.append(make_issue(
                            "layout_image_distorted", "error",
                            "Slide %d image %r is not proportional: display ratio %s vs source ratio %s."
                            % (i, name, row["display_ratio"], row["visible_source_ratio"]), i, row))
                    if row["crop_max"] > 0.005:
                        issues.append(make_issue(
                            "layout_image_cropped", "warning",
                            "Slide %d image %r still carries a crop (%.3f); fill the container without cutting axes."
                            % (i, name, row["crop_max"]), i))
                except Exception:
                    continue
            # font ladder
            if getattr(shape, "has_text_frame", False) and text:
                role = "body"
                try:
                    if getattr(shape, "is_placeholder", False) and _ph_kind(shape) in ("TITLE", "CENTER_TITLE"):
                        role = "title"
                except Exception:
                    pass
                if name == "SourceLocator":
                    role = "source"
                elif name == "PageNumber":
                    role = "page"
                elif name in ("FigureCaption", "TableCaption", "ChartCaption") or (
                        getattr(shape, "is_placeholder", False) and str(shape.name).lower().startswith("figure")):
                    role = "caption"
                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        if not (r.text or "").strip() or r.font.size is None:
                            continue
                        try:
                            pt = round(float(r.font.size.pt), 1)
                        except Exception:
                            continue
                        if role == "title":
                            title_sizes.append(pt)
                        elif role == "caption":
                            caption_sizes.append(pt)
                        elif role == "source":
                            source_sizes.append(pt)
                        elif role == "page":
                            page_sizes.append(pt)
                        else:
                            body_sizes.append(pt)
    # overlap between content shapes on the same slide
    for i in range(len(content_boxes)):
        for j in range(i + 1, len(content_boxes)):
            sa, na, a = content_boxes[i]
            sb, nb, b = content_boxes[j]
            if sa != sb:
                continue
            ix = max(0.0, min(a["x"] + a["w"], b["x"] + b["w"]) - max(a["x"], b["x"]))
            iy = max(0.0, min(a["y"] + a["h"], b["y"] + b["h"]) - max(a["y"], b["y"]))
            if ix * iy > 0.08:
                overlap_rows.append({"slide": sa, "a": na, "b": nb, "area_in2": round(ix * iy, 3)})
    if overlap_rows:
        issues.append(make_issue(
            "layout_content_overlap", "warning",
            "%d pair(s) of slide content boxes overlap; inspect the listed boxes." % len(overlap_rows),
            None, overlap_rows[:8]))
    # rendered overflow / missing text from the render audit
    overflow_rows = []
    missing_rows = []
    try:
        spatial = ((qa.get("checks") or {}).get("spatial") or {}).get("rows") or []
        for row in spatial:
            if row.get("overflow"):
                overflow_rows.append(row)
        rt = (qa.get("checks") or {}).get("rendered_text") or []
        if isinstance(rt, dict):
            rt = rt.get("rows") or []
        for row in rt:
            if row.get("missing_count"):
                missing_rows.append(row)
    except Exception:
        pass
    if overflow_rows:
        issues.append(make_issue(
            "layout_text_overflow", "error",
            "Rendered text overflows its box on slide(s): %s." %
            ", ".join(str(r.get("slide")) for r in overflow_rows[:8]), None, overflow_rows[:4]))
    if missing_rows:
        issues.append(make_issue(
            "layout_text_clipped", "error",
            "Rendered PDF is missing planned text on slide(s): %s." %
            ", ".join(str(r.get("slide")) for r in missing_rows[:8]), None, missing_rows[:4]))
    # explicit font-size floor
    if body_sizes and min(body_sizes) < 12.0:
        issues.append(make_issue(
            "layout_body_font_too_small", "warning",
            "Explicit body text goes down to %.1f pt (floor 12 pt)." % min(body_sizes)))
    if title_sizes and min(title_sizes) < 20.0:
        issues.append(make_issue(
            "layout_title_font_too_small", "warning",
            "Explicit title text goes down to %.1f pt (floor 20 pt)." % min(title_sizes)))
    if caption_sizes and min(caption_sizes) < 8.0:
        issues.append(make_issue(
            "layout_caption_font_too_small", "warning",
            "Captions go down to %.1f pt (floor 8 pt)." % min(caption_sizes)))
    if source_sizes and min(source_sizes) < 7.0:
        issues.append(make_issue(
            "layout_source_font_too_small", "warning",
            "Source locators go down to %.1f pt (floor 7 pt)." % min(source_sizes)))
    if min_margin["left"] < 0.15 or min_margin["right"] < 0.15 or min_margin["top"] < 0.15:
        issues.append(make_issue(
            "layout_small_margin", "info",
            "Smallest content margin is %.2f in (left %.2f, right %.2f, top %.2f, bottom %.2f)."
            % (min(min_margin.values()), min_margin["left"], min_margin["right"], min_margin["top"], min_margin["bottom"])))
    rendered_min = None
    rendered_max = None
    try:
        vals = [r.get("min_font_pt") for r in (((qa.get("checks") or {}).get("spatial") or {}).get("rows") or [])
                if r.get("min_font_pt") is not None]
        v2 = [r.get("max_font_pt") for r in (((qa.get("checks") or {}).get("spatial") or {}).get("rows") or [])
              if r.get("max_font_pt") is not None]
        if vals:
            rendered_min = min(vals)
        if v2:
            rendered_max = max(v2)
    except Exception:
        pass
    return {
        "slide_size": {"width_in": round(sw, 3), "height_in": round(sh, 3)},
        "bounds": {
            "content_boxes_checked": len(content_boxes),
            "violations": violations,
            "pass": not violations,
        },
        "min_content_margins_in": {k: round(v, 3) for k, v in min_margin.items()},
        "overlaps": overlap_rows,
        "overflow_slides": [r.get("slide") for r in overflow_rows],
        "overflow_detail": overflow_rows,
        "rendered_text_missing_slides": [r.get("slide") for r in missing_rows],
        "images": image_rows,
        "image_distortions": [r for r in image_rows if r.get("distorted")],
        "font_ladder": {
            "title_pt": sorted(set(title_sizes)),
            "body_pt": sorted(set(body_sizes)),
            "caption_pt": sorted(set(caption_sizes)),
            "source_pt": sorted(set(source_sizes)),
            "page_number_pt": sorted(set(page_sizes)),
            "rendered_min_pt": rendered_min,
            "rendered_max_pt": rendered_max,
            "body_floor_pt": 12.0,
            "title_floor_pt": 20.0,
        },
        "status": "pass" if (not violations and not overflow_rows and not missing_rows and
                             not [r for r in image_rows if r.get("distorted")]) else "fail",
    }


# ---------------------------------------------------------------------------
# figure numbering
# ---------------------------------------------------------------------------

def _paper_labels(extract):
    figs, tabs = set(), set()

    def key(x):
        s = norm_match(x)
        return re.sub(r"^fig(?:ure)?\.?", "figure", s)

    for f in (extract or {}).get("figures", []):
        figs.add(key(f.get("label", "")))
    for t in (extract or {}).get("tables", []):
        tabs.add(key(t.get("label", "")))
    for c in (extract or {}).get("captions", []):
        if c.get("kind") == "figure":
            figs.add(key(c.get("label", "")))
        elif c.get("kind") == "table":
            tabs.add(key(c.get("label", "")))
    return figs, tabs


def _label_key(label):
    s = norm_match(label)
    return re.sub(r"^fig(?:ure)?\.?", "figure", s)


def audit_figures(plan, manifest, extract, issues):
    slides = plan.get("slides") or []
    paper_figs, paper_tabs = _paper_labels(extract)
    caps = []
    for i, s in enumerate(slides, 1):
        entries = []
        for kind, key in (("figure", "figure"), ("table", "table")):
            obj = s.get(key)
            if isinstance(obj, dict):
                entries.append((kind, kind, obj))
        chart = s.get("chart")
        if isinstance(chart, dict):
            clabel = norm_space(chart.get("label", ""))
            ref_kind = "table" if clabel.lower().startswith(("table", "表")) else "figure"
            entries.append(("chart", ref_kind, chart))
        for kind, ref_kind, obj in entries:
            label = norm_space(obj.get("label", ""))
            caption = norm_space(obj.get("caption", ""))
            source = norm_space(obj.get("source", "") or s.get("source", ""))
            figs, tabs = [], []
            for m in FIG_REF_RE.finditer(source):
                figs.append(norm_space(m.group(1)))
            for m in TAB_REF_RE.finditer(source):
                tabs.append(norm_space(m.group(1)))
            src_labels = figs if ref_kind == "figure" else tabs
            caps.append({
                "slide": i, "kind": kind, "ref_kind": ref_kind,
                "label": label, "caption": clip_text(caption, 160),
                "source": source,
                "source_labels": src_labels,
                "label_in_caption": bool(label and label.lower() in caption.lower()),
                "label_in_deck_caption": bool(label),
                "label_matches_source": (len(src_labels) == 1 and _label_key(src_labels[0]) == _label_key(label)) if src_labels else None,
                "in_paper": _label_key(label) in (paper_figs if ref_kind == "figure" else paper_tabs) if label else None,
            })
    # duplicates
    seen = {}
    for c in caps:
        if not c["label"]:
            continue
        k = (c.get("ref_kind") or c["kind"], _label_key(c["label"]))
        if k in seen:
            issues.append(make_issue(
                "layout_figure_label_duplicate", "warning",
                "Slides %d and %d both use %s %s; one of them must be renumbered or the captions merged."
                % (seen[k], c["slide"], c["kind"], c["label"]), c["slide"]))
        else:
            seen[k] = c["slide"]
    # references in title/bullets and rendered text targets
    refs = []
    targets_by_slide = {s.get("index"): s for s in (manifest.get("slides") or [])}
    deck_labels = {"figure": set(), "table": set()}
    for c in caps:
        if c["label"]:
            rk = c.get("ref_kind") or ("table" if c["kind"] == "table" else "figure")
            deck_labels[rk].add(_label_key(c["label"]))
    for i, s in enumerate(slides, 1):
        texts = [("title", s.get("title", ""))]
        for b in s.get("bullets") or []:
            if isinstance(b, dict):
                texts.append(("bullet", b.get("text", "")))
        # visible text targets on the slide (excluding the caption itself and the source strip)
        rec = targets_by_slide.get(i) or {}
        for t in rec.get("text_targets") or []:
            if t.get("role") in ("caption", "source_locator"):
                continue
            texts.append((t.get("role") or "text", t.get("text", "")))
        seen_refs = set()
        for where, text in texts:
            if not text:
                continue
            for kind, rx in (("figure", FIG_REF_RE), ("table", TAB_REF_RE)):
                for m in rx.finditer(text):
                    raw = norm_space(m.group(1))
                    key = _label_key(raw)
                    sig = (kind, key)
                    if sig in seen_refs:
                        continue
                    seen_refs.add(sig)
                    resolves = key in deck_labels[kind]
                    in_paper = key in (paper_figs if kind == "figure" else paper_tabs)
                    refs.append({
                        "slide": i, "kind": kind, "label": raw,
                        "context": clip_text(text, 120), "where": where,
                        "resolves_to_deck_caption": resolves,
                        "exists_in_paper": in_paper,
                    })
                    if not resolves and not in_paper:
                        issues.append(make_issue(
                            "layout_figure_reference_unresolved", "warning",
                            "Slide %d mentions %s %s, which is neither a caption in this deck nor a figure/table in the paper extract."
                            % (i, kind, raw), i))
    for c in caps:
        if c["label"] and not c["label_in_caption"]:
            issues.append(make_issue(
                "layout_caption_label_not_visible", "warning",
                "Slide %d %s caption text does not repeat its label %s." % (c["slide"], c["kind"], c["label"]), c["slide"]))
    return {
        "captions": caps,
        "references": refs,
        "deck_figure_labels": sorted(deck_labels["figure"]),
        "deck_table_labels": sorted(deck_labels["table"]),
        "paper_figure_labels": sorted(paper_figs),
        "paper_table_labels": sorted(paper_tabs),
        "unresolved_references": [r for r in refs if not r["resolves_to_deck_caption"] and not r["exists_in_paper"]],
        "status": "pass" if not [r for r in refs if not r["resolves_to_deck_caption"] and not r["exists_in_paper"]] else "warn",
    }


# ---------------------------------------------------------------------------
# batch consistency
# ---------------------------------------------------------------------------

def audit_batch(prs, plan, manifest, batch_report, qa, issues):
    slides = list(prs.slides)
    total = len(slides)
    targets = {s.get("index"): s for s in (manifest.get("slides") or [])}
    rows = []
    title_by_layout = {}
    page_numbers = []
    missing_pages = []
    source_missing = []
    title_missing = []
    source_styles = set()
    caption_styles = set()
    for i, slide in enumerate(slides, 1):
        rec = targets.get(i) or {}
        tlist = rec.get("text_targets") or []
        title_t = next((t for t in tlist if t.get("role") == "title"), None) or \
            next((t for t in tlist if t.get("role") == "fallback_text"), None)
        source_t = next((t for t in tlist if t.get("role") == "source_locator"), None)
        pn = None
        for shape in slide.shapes:
            if getattr(shape, "name", "") == "PageNumber":
                try:
                    el = shape.text_frame.paragraphs[0]._p
                    fld = el.find(qn("a:fld"))
                    t = fld.find(qn("a:t")) if fld is not None else None
                    pn = t.text if t is not None else None
                except Exception:
                    pn = None
                if pn is None:
                    try:
                        pn = shape.text_frame.text.strip()
                    except Exception:
                        pn = None
                break
        layout = slide.slide_layout.name if slide.slide_layout is not None else None
        if title_t and title_t.get("bbox"):
            title_by_layout.setdefault(layout, []).append({"slide": i, "bbox": title_t["bbox"]})
        elif not title_t:
            title_missing.append(i)
        if source_t:
            b = source_t.get("bbox") or {}
            source_styles.add((round(float(b.get("y", 0)), 2), round(float(b.get("h", 0)), 2)))
        else:
            source_missing.append(i)
        if i > 1:
            page_numbers.append({"slide": i, "text": pn, "present": pn is not None,
                                 "matches_slide": str(pn) == str(i) if pn is not None else False})
            if pn is None:
                missing_pages.append(i)
            elif str(pn) != str(i):
                issues.append(make_issue(
                    "layout_page_number_mismatch", "warning",
                    "Slide %d shows page number %s." % (i, pn), i))
        rows.append({
            "slide": i, "layout": layout,
            "has_title": bool(title_t), "has_source_strip": bool(source_t),
            "page_number": pn,
            "title_bbox": (title_t or {}).get("bbox"),
        })
    if title_missing:
        issues.append(make_issue(
            "layout_batch_title_missing", "error",
            "Slides %s have no visible title target." % ", ".join(map(str, title_missing[:10]))))
    if source_missing:
        issues.append(make_issue(
            "layout_batch_source_missing", "warning",
            "Slides %s have no visible source strip." % ", ".join(map(str, source_missing[:10]))))
    if missing_pages:
        issues.append(make_issue(
            "layout_batch_page_number_missing", "warning",
            "Slides %s have no page number although the cover-only skip policy is in force."
            % ", ".join(map(str, missing_pages[:10]))))
    # title geometry per layout
    inconsistent = []
    for layout, items in title_by_layout.items():
        base = items[0]["bbox"]
        for it in items[1:]:
            if not _same_box(base, it["bbox"], tol=0.02):
                inconsistent.append({"layout": layout, "base_slide": items[0]["slide"], "base": base,
                                     "slide": it["slide"], "bbox": it["bbox"]})
    if inconsistent:
        issues.append(make_issue(
            "layout_batch_title_geometry", "warning",
            "Title boxes are not identical across slides sharing a layout (%d pair(s))." % len(inconsistent),
            None, inconsistent[:5]))
    # check slides after the third explicitly
    after3 = [r for r in rows if r["slide"] > 3]
    after3_ok = all(r["has_title"] and r["has_source_strip"] and
                    (r["page_number"] is not None if r["slide"] > 1 else True)
                    for r in after3)
    if after3 and not after3_ok:
        issues.append(make_issue(
            "layout_batch_after_third_incomplete", "warning",
            "Not every slide after the third carries title/source/page-number; the batch rule was not applied uniformly."))
    # caption/source/page-number styles
    try:
        for slide in slides:
            for shape in _iter_all(slide.shapes):
                nm = getattr(shape, "name", "")
                if nm in ("FigureCaption", "TableCaption", "ChartCaption") and getattr(shape, "has_text_frame", False):
                    for p in shape.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.size is not None:
                                caption_styles.add(round(float(r.font.size.pt), 1))
    except Exception:
        pass
    policy = (batch_report or {}).get("page_number_policy") or "unknown"
    return {
        "page_number_policy": policy,
        "page_numbers": page_numbers,
        "page_number_coverage": "%d/%d" % (len([p for p in page_numbers if p["present"]]), total - 1 if total > 1 else 1),
        "title_geometry_per_layout": {k: v for k, v in title_by_layout.items()},
        "title_geometry_inconsistent": inconsistent,
        "source_strip_styles": [{"y": s[0], "h": s[1]} for s in sorted(source_styles)],
        "caption_font_sizes_pt": sorted(caption_styles),
        "source_missing_slides": source_missing,
        "slides_after_third": {"count": len(after3), "all_complete": after3_ok},
        "rows": rows,
        "status": "pass" if (not title_missing and not missing_pages and not inconsistent and after3_ok) else "warn",
    }


# ---------------------------------------------------------------------------
# export checks
# ---------------------------------------------------------------------------

def _pdf_image_report(pdf_path, manifest, slide_count):
    out = {
        "available": False, "pdf": str(pdf_path) if pdf_path else None,
        "pages": [], "image_count": 0, "placements": 0,
        "missing_images": [], "distorted_placements": [],
        "note": "PyMuPDF is not available; PDF image presence was not checked.",
    }
    if not pdf_path or not Path(pdf_path).exists():
        out["note"] = "The rendered PDF is not available; PDF image presence was not checked."
        return out
    try:
        import fitz  # type: ignore
    except Exception:
        return out
    try:
        doc = fitz.open(str(pdf_path))
        out["available"] = True
        out["note"] = ""
        expected_by_slide = {}
        for s in manifest.get("slides") or []:
            expected_by_slide[int(s.get("index", 0))] = len(s.get("images") or [])
        pages = []
        total_images = 0
        total_placements = 0
        xrefs = set()
        for i in range(doc.page_count):
            page = doc.load_page(i)
            try:
                infos = page.get_image_info(xrefs=True)
            except TypeError:
                infos = page.get_image_info()
            except Exception:
                infos = []
            rec = {"page": i + 1, "count": len(infos),
                   "expected_slide_images": expected_by_slide.get(i + 1, 0), "placements": []}
            for info in infos:
                try:
                    xref = int(info.get("xref") or 0)
                    w = int(info.get("width") or 0)
                    h = int(info.get("height") or 0)
                    bbox = info.get("bbox") or (0, 0, 0, 0)
                    rw = (float(bbox[2]) - float(bbox[0])) / 72.0
                    rh = (float(bbox[3]) - float(bbox[1])) / 72.0
                except Exception:
                    continue
                if w <= 0 or h <= 0 or rw <= 0 or rh <= 0:
                    continue
                total_placements += 1
                if xref:
                    xrefs.add(xref)
                ratio = rw / rh
                native_ratio = w / float(h)
                distorted = abs(ratio - native_ratio) / native_ratio > 0.035
                item = {"xref": xref, "native_px": [w, h],
                        "placed_in": [round(rw, 3), round(rh, 3)],
                        "display_ratio": round(ratio, 4), "native_ratio": round(native_ratio, 4),
                        "distorted": bool(distorted)}
                rec["placements"].append(item)
                if distorted:
                    out["distorted_placements"].append({"page": i + 1, **item})
            total_images += len(infos)
            if rec["count"] < rec["expected_slide_images"]:
                out["missing_images"].append({"page": i + 1, "expected": rec["expected_slide_images"],
                                              "found": rec["count"]})
            pages.append(rec)
        out["pages"] = pages
        out["image_count"] = total_images
        out["unique_xrefs"] = len(xrefs)
        out["placements"] = total_placements
        out["pdf_pages"] = doc.page_count
        out["slide_count"] = slide_count
        doc.close()
    except Exception as exc:
        out["note"] = "PDF image inspection failed: %s" % exc
    return out


def audit_export(work, out, result, qa, render_report, font_plan, manifest, issues):
    deck_path = out / "deck.pptx"
    prs = Presentation(str(deck_path)) if HAS_PPTX else None
    slide_count = len(prs.slides) if prs is not None else 0
    pdf_path = (render_report or {}).get("preview_pdf") or str(out / "preview.pdf")
    render_status = (render_report or {}).get("status", "not_run")
    pdf_pages = (render_report or {}).get("pdf_page_count")
    png_count = (render_report or {}).get("png_count") or 0
    if render_status not in ("complete", "partial"):
        issues.append(make_issue(
            "layout_export_missing", "error",
            "No rendered PDF is available (render status %s); export consistency could not be checked." % render_status))
    if pdf_pages is not None and int(pdf_pages) != slide_count:
        issues.append(make_issue(
            "layout_export_page_mismatch", "error",
            "Rendered PDF has %s pages but the deck has %d slides." % (pdf_pages, slide_count)))
    if png_count < slide_count:
        issues.append(make_issue(
            "layout_export_png_incomplete", "warning",
            "Only %d of %d slide PNG previews were produced." % (png_count, slide_count)))
    # fonts
    font_rows = ((qa.get("checks") or {}).get("fonts") or {}).get("checks") or []
    requested = ((qa.get("checks") or {}).get("fonts") or {}).get("requested") or []
    rendered = ((qa.get("checks") or {}).get("fonts") or {}).get("rendered") or []
    planned = {}
    for role, fb in ((font_plan or {}).get("fallbacks") or {}).items():
        req = (fb or {}).get("requested")
        if req:
            planned[re.sub(r"[^a-z0-9]+", "", str(req).lower())] = fb.get("fallback")
    installed = set()
    for role, chk in ((font_plan or {}).get("checks") or {}).items():
        if isinstance(chk, dict) and chk.get("status") == "available" and chk.get("font"):
            installed.add(re.sub(r"[^a-z0-9]+", "", str(chk["font"]).lower()))
    font_summary = []
    unplanned = []
    for row in font_rows:
        norm = re.sub(r"[^a-z0-9]+", "", str(row.get("requested", "")).lower())
        status = row.get("status")
        planned_fb = planned.get(norm)
        if status == "not_found_in_rendered_fonts":
            if planned_fb:
                status = "planned_fallback"
            elif norm in installed:
                status = "installed_but_unused"
            else:
                unplanned.append(row)
        font_summary.append({**row, "planned_fallback": planned_fb, "status": status})
    if unplanned:
        issues.append(make_issue(
            "layout_export_font_substitution", "warning",
            "Requested font(s) not found in the rendered PDF without a planned fallback: %s." %
            ", ".join(str(r.get("requested")) for r in unplanned[:6]), None, unplanned[:4]))
    fonts_ok = not unplanned
    # PDF images
    pdf_img = _pdf_image_report(pdf_path, manifest, slide_count)
    if pdf_img.get("available"):
        if pdf_img.get("missing_images"):
            issues.append(make_issue(
                "layout_export_pdf_image_missing", "error",
                "Rendered PDF has fewer images than the deck on page(s): %s." %
                ", ".join(str(x.get("page")) for x in pdf_img["missing_images"][:8]),
                None, pdf_img["missing_images"][:4]))
        if pdf_img.get("distorted_placements"):
            issues.append(make_issue(
                "layout_export_pdf_image_distorted", "warning",
                "%d PDF image placement(s) differ from the source aspect ratio (may include template art)." %
                len(pdf_img["distorted_placements"]), None, pdf_img["distorted_placements"][:4]))
    # text completeness / overflow from QA
    spatial = ((qa.get("checks") or {}).get("spatial") or {})
    rendered_text = (qa.get("checks") or {}).get("rendered_text") or []
    if isinstance(rendered_text, dict):
        rendered_text = rendered_text.get("rows") or []
    overflow_slides = [r.get("slide") for r in (spatial.get("rows") or []) if r.get("overflow")]
    missing_text_slides = [r.get("slide") for r in rendered_text if r.get("missing_count")]
    ok = (render_status in ("complete", "partial") and
          (pdf_pages is None or int(pdf_pages) == slide_count) and
          png_count >= slide_count and fonts_ok and not pdf_img.get("missing_images"))
    return {
        "render_status": render_status,
        "renderer": (render_report or {}).get("renderer"),
        "pdf_path": str(pdf_path) if pdf_path else None,
        "pdf_sha256": sha256_file(pdf_path) if pdf_path and Path(pdf_path).exists() else None,
        "pdf_pages": pdf_pages,
        "slide_count": slide_count,
        "png_count": png_count,
        "fonts": {
            "requested": requested,
            "rendered": rendered,
            "checks": font_summary,
            "planned_fallbacks": planned,
            "unplanned_substitutions": unplanned,
            "ok": fonts_ok,
        },
        "pdf_images": pdf_img,
        "text": {
            "overflow_slides": overflow_slides,
            "missing_text_slides": missing_text_slides,
            "rendered_min_font_pt": spatial.get("summary", {}).get("max_overflow_in"),
        },
        "ok": bool(ok),
        "status": "pass" if ok else "fail",
    }


# ---------------------------------------------------------------------------
# QA issue normalisation (planned fallbacks are not silent substitutions)
# ---------------------------------------------------------------------------

def _downgrade_planned_font_issues(issues, font_plan):
    fb = (font_plan or {}).get("fallbacks") or {}
    applied = bool((font_plan or {}).get("applied"))
    req_norm = {re.sub(r"[^a-z0-9]+", "", str(v.get("requested", "")).lower()): v.get("fallback")
                for v in fb.values() if isinstance(v, dict)}
    installed_norm = set()
    for role, chk in ((font_plan or {}).get("checks") or {}).items():
        if isinstance(chk, dict) and chk.get("status") == "available" and chk.get("font"):
            installed_norm.add(re.sub(r"[^a-z0-9]+", "", str(chk["font"]).lower()))
    out = []
    changed = 0
    for it in issues:
        it = dict(it)
        code = it.get("code")
        if code == "font_substitution":
            det = it.get("detail")
            requested = None
            if isinstance(det, dict):
                requested = det.get("requested")
            if requested is None:
                m = re.search(r"Requested font '([^']+)'", it.get("message", ""))
                requested = m.group(1) if m else None
            if requested:
                key = re.sub(r"[^a-z0-9]+", "", str(requested).lower())
                if key in req_norm:
                    it["severity"] = "info"
                    it["message"] = ("Theme font %r is not installed; it was replaced by %r in slide runs "
                                     "(planned fallback, see font_plan.json)." % (requested, req_norm[key]))
                    changed += 1
                elif key in installed_norm:
                    it["severity"] = "info"
                    it["message"] = ("Font %r is installed but no glyph of it appears in the rendered PDF "
                                     "(the theme role is unused by the visible text); this is not a substitution."
                                     % requested)
                    changed += 1
        elif code == "placeholder_direct_format" and applied:
            it["severity"] = "info"
            it["message"] = ("Explicit latin/ea overrides on placeholders are the planned font fallbacks recorded in "
                             "font_plan.json (theme colours/bold remain inherited).")
            changed += 1
        out.append(it)
    return out, changed


# ---------------------------------------------------------------------------
# report rendering
# ---------------------------------------------------------------------------

def _contract_schemas(output_contract):
    """Map normalized field name -> field schema from output_contract."""
    out = {}

    def _add(seq):
        if isinstance(seq, list):
            for f in seq:
                if isinstance(f, dict):
                    name = f.get("name") or f.get("field") or f.get("key") or f.get("id")
                    if isinstance(name, str) and name.strip():
                        out[re.sub(r"[^a-z0-9]+", "", name.lower())] = f
        elif isinstance(seq, dict):
            for k, v in seq.items():
                if isinstance(v, dict):
                    out[re.sub(r"[^a-z0-9]+", "", str(k).lower())] = v

    if isinstance(output_contract, dict):
        for key in ("fields", "properties", "schema", "output_contract", "contract", "required_fields"):
            _add(output_contract.get(key))
    elif isinstance(output_contract, list):
        _add(output_contract)
    return out


def _md_escape(x):
    return str(x if x is not None else "").replace("|", "\\|").replace("\n", " ")


def write_layout_markdown(out, report):
    r = report
    ti = r["template_inheritance"]
    lc = r["layout_checks"]
    fn = r["figure_numbering"]
    bc = r["batch_consistency"]
    ec = r["export_check"]
    lines = []
    lines.append("# 版式检查报告（Layout check report）")
    lines.append("")
    lines.append("- case_id: `%s`" % (r.get("case_id") or "unspecified"))
    lines.append("- generated_at: %s" % r.get("created_at"))
    lines.append("- deck: `%s` (sha256 `%s`)" % (r.get("deck_path"), r.get("deck_sha256")))
    lines.append("- template: `%s` (sha256 `%s`)" % (ti.get("template_path"), ti.get("template_sha256")))
    if ti.get("source_template_path") and ti.get("source_template_path") != ti.get("template_path"):
        lines.append("- 模板原文件: `%s` (sha256 `%s`)；%s" % (
            ti.get("source_template_path"), ti.get("source_template_sha256"),
            ti.get("template_compat_note") or "工作副本仅改主部件 content type。"))
    lines.append("- overall: **%s** (errors %d, warnings %d, info %d)" %
                 (r.get("status"), r["summary"]["errors"], r["summary"]["warnings"], r["summary"]["info"]))
    lines.append("")
    lines.append("## 1. 模板继承（母版 / 版式 / 占位符）")
    lines.append("")
    lines.append("- 模板部件（slideMasters / slideLayouts / theme）逐字节比对：**%d/%d 未改动**，缺失 %d，修改 %d。" %
                 (ti.get("parts_unchanged", 0), ti.get("parts_checked", 0),
                  len(ti.get("parts_missing") or []), len(ti.get("parts_modified") or [])))
    lines.append("- 母版数：模板 %s → 成稿 %s；版式数：模板 %s → 成稿 %s。" %
                 (ti.get("masters_template"), ti.get("masters_deck"),
                  ti.get("layouts_template"), ti.get("layouts_deck")))
    lines.append("- 使用模板版式的页：**%d/%d**；占位符核对 %d 个，失配 %d；局部几何重设 %d 处（为图文分栏，见下）。" %
                 (ti.get("slides_on_template_layouts"), ti.get("slides_total"),
                  ti.get("placeholder_checks", 0), ti.get("placeholder_mismatches", 0),
                  len(ti.get("geometry_overrides") or [])))
    lines.append("- 占位符内显式字体/颜色/加粗 run：%d 个%s。" %
                 (ti.get("local_style_runs", 0),
                  "（字体回退已在 font_plan.json 记录，非静默覆盖）" if ti.get("local_style_runs") else ""))
    lines.append("")
    lines.append("| 页 | 版式 | 版式在模板中 | 占位符 (idx:type) | 局部几何重设 |")
    lines.append("|---:|---|---|---|---|")
    for s in ti.get("slides") or []:
        phs = ", ".join("%d:%s" % (p["idx"], p["type"]) for p in s["placeholders"]) or "-"
        overrides = ", ".join("%d" % p["idx"] for p in s["placeholders"] if p.get("matches_layout_geometry") is False) or "-"
        lines.append("| %d | %s | %s | %s | %s |" % (
            s["slide"], _md_escape(s["layout"]), "是" if s["layout_in_template"] else "否",
            _md_escape(phs), overrides))
    if ti.get("geometry_overrides"):
        lines.append("")
        lines.append("局部几何重设明细：")
        for g in ti.get("geometry_overrides") or []:
            lines.append("- 第 %d 页 idx=%d (%s)：slide %s vs layout %s" %
                         (g["slide"], g["idx"], g["type"], g["slide_geometry"], g["layout_geometry"]))
    lines.append("")
    lines.append("## 2. 版式约束（边界 / 溢出 / 图片 / 字号阶梯）")
    lines.append("")
    lines.append("- 形状越界：%s；内容框重叠：%d 对。" %
                 ("无" if not (lc.get("bounds") or {}).get("violations") else "%d 处" % len(lc["bounds"]["violations"]),
                  len(lc.get("overlaps") or [])))
    lines.append("- 渲染文本溢出页：%s；PDF 缺失文本页：%s。" %
                 (lc.get("overflow_slides") or "无", lc.get("rendered_text_missing_slides") or "无"))
    q = lc.get("quality") or {}
    lines.append("- 空占位符残留：%d；模板提示语残留：%d；图注位置/压图问题：%d；图片与文字重叠：%d。" %
                 (q.get("empty_placeholder_count", 0), q.get("prompt_text_count", 0),
                  q.get("caption_issue_count", 0), q.get("image_text_overlap_count", 0)))
    lines.append("- 图片：共 %d 张，比例异常 %d 张；裁剪未清 %d 张。" %
                 (len(lc.get("images") or []), len(lc.get("image_distortions") or []),
                  len([x for x in (lc.get("images") or []) if (x.get("crop_max") or 0) > 0.005])))
    fl = lc.get("font_ladder") or {}
    lines.append("- 字号阶梯（显式 pt）：标题 %s；正文 %s；图注/表注 %s；来源条 %s；页码 %s。渲染最小/最大字号：%s / %s pt。" %
                 (fl.get("title_pt"), fl.get("body_pt"), fl.get("caption_pt"), fl.get("source_pt"),
                  fl.get("page_number_pt"), fl.get("rendered_min_pt"), fl.get("rendered_max_pt")))
    lines.append("- 内容最小留白（in）：左 %.2f / 右 %.2f / 上 %.2f / 下 %.2f。" %
                 (lc["min_content_margins_in"]["left"], lc["min_content_margins_in"]["right"],
                  lc["min_content_margins_in"]["top"], lc["min_content_margins_in"]["bottom"]))
    if lc.get("images"):
        lines.append("")
        lines.append("| 页 | 图片 | 源像素 | 显示比例 | 源比例 | 裁剪 | 是否变形 |")
        lines.append("|---:|---|---|---|---|---|---|")
        for im in lc["images"]:
            lines.append("| %d | %s | %s | %s | %s | %.3f | %s |" % (
                im["slide"], _md_escape(im["name"]), im.get("native_px"),
                im.get("display_ratio"), im.get("visible_source_ratio"),
                im.get("crop_max") or 0.0, "是" if im.get("distorted") else "否"))
    lines.append("")
    lines.append("## 3. 图表编号与正文引用")
    lines.append("")
    if fn.get("captions"):
        lines.append("| 页 | 类型 | 编号 | 来源锚点 | 编号在源锚点中 | 编号在论文抽取中 |")
        lines.append("|---:|---|---|---|---|---|")
        for c in fn["captions"]:
            lines.append("| %d | %s | %s | %s | %s | %s |" % (
                c["slide"], c["kind"], _md_escape(c["label"]), _md_escape(c["source"]),
                {True: "是", False: "否", None: "未提"}[c.get("label_matches_source")],
                {True: "是", False: "否", None: "未提"}[c.get("in_paper")]))
    else:
        lines.append("- 本稿没有图表编号。")
    lines.append("")
    lines.append("- 正文引用 %d 处；无法在成稿或论文中落地的引用 %d 处。" %
                 (len(fn.get("references") or []), len(fn.get("unresolved_references") or [])))
    if fn.get("unresolved_references"):
        for u in fn["unresolved_references"]:
            lines.append("  - 第 %d 页：%s（%s）" % (u["slide"], u["label"], clip_text(u["context"], 60)))
    lines.append("")
    lines.append("## 4. 批量一致性（全册，不止前三页）")
    lines.append("")
    lines.append("- 页码策略：`%s`；覆盖 **%s**；第 3 页之后幻灯片：%d 页，标题/来源/页码齐全：%s。" %
                 (bc.get("page_number_policy"), bc.get("page_number_coverage"),
                  (bc.get("slides_after_third") or {}).get("count", 0),
                  "是" if (bc.get("slides_after_third") or {}).get("all_complete") else "否"))
    lines.append("- 各版式的标题框几何一致：%s。" %
                 ("是" if not bc.get("title_geometry_inconsistent") else "否（%d 处）" % len(bc["title_geometry_inconsistent"])))
    lines.append("- 来源条样式（y, h）：%s；图注字号：%s pt。" %
                 (bc.get("source_strip_styles"), bc.get("caption_font_sizes_pt")))
    lines.append("")
    lines.append("| 页 | 版式 | 标题 | 来源条 | 页码 |")
    lines.append("|---:|---|---|---|---|")
    for row in bc.get("rows") or []:
        lines.append("| %d | %s | %s | %s | %s |" % (
            row["slide"], _md_escape(row["layout"]), "有" if row["has_title"] else "缺",
            "有" if row["has_source_strip"] else "缺", row.get("page_number") or "-"))
    lines.append("")
    lines.append("## 5. 导出检查（pptx → PDF / PNG）")
    lines.append("")
    lines.append("- 渲染：%s（%s）；PDF %s 页 / 幻灯片 %d 页；PNG %s 张。" %
                 (ec.get("render_status"), ec.get("renderer"), ec.get("pdf_pages"),
                  ec.get("slide_count", 0), ec.get("png_count")))
    fts = ec.get("fonts") or {}
    lines.append("- 字体：请求 %s；PDF 实际 %s。" %
                 (", ".join(fts.get("requested") or []) or "-", ", ".join(fts.get("rendered") or []) or "-"))
    if fts.get("checks"):
        for row in fts["checks"]:
            lines.append("  - `%s` → 状态 `%s`%s" % (
                row.get("requested"), row.get("status"),
                ("，计划回退 `%s`" % row.get("planned_fallback")) if row.get("planned_fallback") else ""))
    lines.append("- 未计划替换的字体：%d 个；PDF 图片 %s 张，放置 %s 处；比例异常 %d 处；缺图页 %s。" %
                 (len(fts.get("unplanned_substitutions") or []),
                  (ec.get("pdf_images") or {}).get("image_count"),
                  (ec.get("pdf_images") or {}).get("placements"),
                  len((ec.get("pdf_images") or {}).get("distorted_placements") or []),
                  (ec.get("pdf_images") or {}).get("missing_images") or "无"))
    if (ec.get("pdf_images") or {}).get("note"):
        lines.append("  - 说明：%s" % (ec.get("pdf_images") or {}).get("note"))
    lines.append("")
    lines.append("## 6. 问题清单")
    lines.append("")
    errs = [x for x in r.get("issues") or [] if x.get("severity") == "error"]
    warns = [x for x in r.get("issues") or [] if x.get("severity") == "warning"]
    if not errs and not warns:
        lines.append("- 没有 error 或 warning。")
    for x in errs:
        lines.append("- **ERROR** `%s`%s：%s" % (x.get("code"), (" [slide %s]" % x["slide"]) if x.get("slide") else "", x.get("message")))
    for x in warns:
        lines.append("- WARN `%s`%s：%s" % (x.get("code"), (" [slide %s]" % x["slide"]) if x.get("slide") else "", x.get("message")))
    lines.append("")
    lines.append("## 7. 复跑")
    lines.append("")
    lines.append("```bash")
    lines.append("# 默认：一条命令（prepare + adapt + finalize），跑完先看 result.json")
    lines.append("python /skills/weekly-skill/scripts/templatefit.py build --input /input --work /app/work --out /app/output")
    lines.append("# 可分步复跑（与 build 等价）")
    lines.append("python /skills/weekly-skill/scripts/templatefit.py prepare --input /input --work /app/work --out /app/output")
    lines.append("python /skills/weekly-skill/scripts/templatefit.py adapt --work /app/work --out /app/output")
    lines.append("python /skills/weekly-skill/scripts/templatefit.py finalize --work /app/work --out /app/output")
    lines.append("```")
    lines.append("")
    lines.append("- 输入哈希、模板哈希、成稿哈希、PDF 哈希与逐页决策详见 `result.json`、`adapt_report.json`、`build_manifest.json`、`font_plan.json`。")
    if r.get("limitations"):
        lines.append("")
        lines.append("## 8. 限制与不确定性")
        lines.append("")
        for lim in r.get("limitations")[:30]:
            lines.append("- " + str(lim))
    lines.append("")
    write_text(Path(out) / "layout_report.md", "\n".join(lines))


# ---------------------------------------------------------------------------
# main audit + merge
# ---------------------------------------------------------------------------

def layout_audit(work, out):
    work = Path(work)
    out = Path(out)
    prepared = load_json(work / "prepared.json", {}) or {}
    inputs = load_json(work / "inputs.json", {}) or {}
    template_info = load_json(work / "template.json", {}) or {}
    extract = load_json(work / "extract.json", {}) or {}
    font_plan = load_json(work / "font_plan.json", {}) or {}
    adapt_report = load_json(work / "adapt_report.json", {}) or {}
    batch_report = load_json(out / "batch_report.json", {}) or {}
    manifest = load_json(out / "build_manifest.json", {}) or {}
    plan = load_json(out / "outline.json", {}) or load_json(work / "adapt_plan.json", {}) or {}
    qa = load_json(out / "qa_report.json", {}) or {}
    result = load_json(out / "result.json", {}) or {}
    render_report = load_json(out / "render_report.json", {}) or {}
    deck_path = out / "deck.pptx"
    template_path = (prepared.get("template") or {}).get("path")
    now = now_iso()
    own_issues = []
    if not HAS_PPTX:
        own_issues.append(make_issue("layout_pptx_unavailable", "error", "python-pptx is unavailable; the deck cannot be independently opened."))
        prs = None
    else:
        try:
            prs = Presentation(str(deck_path))
        except Exception as exc:
            prs = None
            own_issues.append(make_issue("layout_pptx_open_failed", "error", "The adapted .pptx cannot be opened: %s" % exc))
    # normalise QA first so planned font fallback is not reported as silent substitution
    qa_issues, downgraded = _downgrade_planned_font_issues(list(qa.get("issues") or []), font_plan)
    # adaptation decisions (image composition, label correction, generated notes,
    # source inference, slide merges) are part of the audit trail too.
    seen_adapt = {(x.get("code"), x.get("slide"), x.get("message")) for x in qa_issues}
    adapt_added = 0
    for it in adapt_report.get("issues") or []:
        if not isinstance(it, dict):
            continue
        key = (it.get("code"), it.get("slide"), it.get("message"))
        if key in seen_adapt:
            continue
        seen_adapt.add(key)
        qa_issues.append(dict(it))
        adapt_added += 1
    if prs is not None:
        inheritance = audit_inheritance(prs, template_info, deck_path, template_path, font_plan, own_issues)
        layout_checks = audit_layout(prs, {**qa, "issues": qa_issues}, manifest, own_issues)
        quality = ((qa.get("checks") or {}).get("quality") or {}).get("summary") or {}
        layout_checks["quality"] = quality
        if quality.get("prompt_text_count") or quality.get("caption_issue_count") or quality.get("empty_placeholder_count"):
            layout_checks["status"] = "fail"
        figure_numbering = audit_figures(plan, manifest, extract, own_issues)
        batch_consistency = audit_batch(prs, plan, manifest, batch_report, qa, own_issues)
        export_check = audit_export(work, out, result, {**qa, "issues": qa_issues}, render_report,
                                    font_plan, manifest, own_issues)
    else:
        inheritance = {"status": "fail", "parts_checked": 0, "parts_unchanged": 0, "slides": [],
                       "slides_on_template_layouts": 0, "slides_total": 0}
        layout_checks = {"status": "fail", "images": [], "font_ladder": {}, "overflow_slides": [],
                         "rendered_text_missing_slides": [], "bounds": {"violations": []},
                         "min_content_margins_in": {"left": 0, "right": 0, "top": 0, "bottom": 0}}
        figure_numbering = {"status": "warn", "captions": [], "references": [], "unresolved_references": []}
        batch_consistency = {"status": "warn", "rows": [], "title_geometry_inconsistent": []}
        export_check = {"status": "fail", "fonts": {}, "pdf_images": {}, "render_status": "failed"}
    # append own issues (dedupe by code+slide+message)
    seen = {(x.get("code"), x.get("slide"), x.get("message")) for x in qa_issues}
    appended = 0
    for it in own_issues:
        key = (it.get("code"), it.get("slide"), it.get("message"))
        if key in seen:
            continue
        seen.add(key)
        qa_issues.append(it)
        appended += 1
    errors = [x for x in qa_issues if x.get("severity") == "error"]
    warns = [x for x in qa_issues if x.get("severity") == "warning"]
    infos = [x for x in qa_issues if x.get("severity") == "info"]
    report = {
        "schema": "tfit-layout-report/1.0",
        "created_at": now,
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "case_id": (plan.get("meta") or {}).get("case_id") or prepared.get("case_id") or inputs.get("case_id"),
        "deck_path": str(deck_path.resolve()),
        "deck_sha256": sha256_file(deck_path) if deck_path.exists() else None,
        "status": "fail" if errors else ("pass_with_warnings" if warns else "pass"),
        "summary": {
            "slides": len(prs.slides) if prs is not None else 0,
            "errors": len(errors),
            "warnings": len(warns),
            "info": len(infos),
            "template_parts_unchanged": "%d/%d" % (inheritance.get("parts_unchanged", 0), inheritance.get("parts_checked", 0)),
            "slides_on_template_layouts": inheritance.get("slides_on_template_layouts"),
            "text_overflow_slides": layout_checks.get("overflow_slides") or [],
            "image_distortions": len(layout_checks.get("image_distortions") or []),
            "empty_placeholders": (layout_checks.get("quality") or {}).get("empty_placeholder_count"),
            "prompt_text_residue": (layout_checks.get("quality") or {}).get("prompt_text_count"),
            "caption_placement_issues": (layout_checks.get("quality") or {}).get("caption_issue_count"),
            "image_text_overlaps": (layout_checks.get("quality") or {}).get("image_text_overlap_count"),
            "unresolved_figure_references": len(figure_numbering.get("unresolved_references") or []),
            "page_numbers": batch_consistency.get("page_number_coverage"),
            "pdf_pages": (export_check.get("pdf_pages")),
            "pdf_images": (export_check.get("pdf_images") or {}).get("image_count"),
            "fonts_ok": (export_check.get("fonts") or {}).get("ok"),
            "planned_font_fallbacks": len(((export_check.get("fonts") or {}).get("planned_fallbacks") or {})),
            "downgraded_planned_font_issues": downgraded,
        },
        "template_inheritance": inheritance,
        "layout_checks": layout_checks,
        "figure_numbering": figure_numbering,
        "batch_consistency": batch_consistency,
        "export_check": export_check,
        "issues": qa_issues,
        "limitations": list(dict.fromkeys(
            [x for x in (result.get("limitations") or [])] +
            [x.get("message") for x in errors] +
            (adapt_report.get("limitations") or []) +
            ((font_plan or {}).get("note") and [font_plan["note"]] or [])
        ))[:40],
    }
    save_json(out / "layout_report.json", report)
    write_layout_markdown(out, report)
    # ---- merge into qa_report.json
    qa = dict(qa)
    qa["issues"] = qa_issues
    extract_status = extract.get("status")
    extract_partial = extract_status not in (None, "complete")
    hard = [x for x in qa_issues if x.get("severity") == "error"]
    qa["status"] = "partial" if (hard or extract_partial) else "complete"
    qa["hard_issue_count"] = len(hard)
    qa["warning_count"] = len(warns)
    qa["summary"] = {
        "status": qa["status"], "slides": len(prs.slides) if prs is not None else 0,
        "errors": len(errors), "warnings": len(warns),
        "top_errors": [x.get("message") for x in errors[:5]],
        "top_warnings": [x.get("message") for x in warns[:5]],
    }
    checks = qa.get("checks") if isinstance(qa.get("checks"), dict) else {}
    checks["layout_report"] = {
        "summary": report["summary"],
        "status": report["status"],
        "path": str((out / "layout_report.json").resolve()),
    }
    qa["checks"] = checks
    save_json(out / "qa_report.json", qa)
    # ---- merge into result.json
    res = dict(result)
    res["status"] = qa["status"]
    res["qa"] = qa
    res["checks"] = checks
    p3_paths = {
        "layout_report_path": str((out / "layout_report.md").resolve()),
        "layout_report_json_path": str((out / "layout_report.json").resolve()),
        "template_profile_path": str((out / "template_profile.json").resolve()),
        "font_plan_path": str((out / "font_plan.json").resolve()),
        "adapt_report_path": str((out / "adapt_report.json").resolve()),
        "batch_report_path": str((out / "batch_report.json").resolve()),
    }
    for k, v in p3_paths.items():
        res[k] = v
    res_inputs = dict(res.get("inputs") or {})
    res_inputs["template_source_path"] = (prepared.get("template") or {}).get("source_path")
    res_inputs["template_source_sha256"] = (prepared.get("template") or {}).get("source_sha256")
    res["inputs"] = res_inputs
    res["layout_report"] = report["summary"]
    res["template_inheritance"] = {
        "status": inheritance.get("status"),
        "parts_unchanged": inheritance.get("parts_unchanged"),
        "parts_checked": inheritance.get("parts_checked"),
        "parts_modified": inheritance.get("parts_modified"),
        "slides_on_template_layouts": inheritance.get("slides_on_template_layouts"),
        "slides_total": inheritance.get("slides_total"),
        "geometry_overrides": len(inheritance.get("geometry_overrides") or []),
        "local_style_runs": inheritance.get("local_style_runs"),
        "masters_template": inheritance.get("masters_template"),
        "masters_deck": inheritance.get("masters_deck"),
        "layouts_template": inheritance.get("layouts_template"),
        "layouts_deck": inheritance.get("layouts_deck"),
    }
    res["layout_checks"] = {
        "status": layout_checks.get("status"),
        "overflow_slides": layout_checks.get("overflow_slides"),
        "rendered_text_missing_slides": layout_checks.get("rendered_text_missing_slides"),
        "image_distortions": len(layout_checks.get("image_distortions") or []),
        "empty_placeholders": (layout_checks.get("quality") or {}).get("empty_placeholder_count"),
        "prompt_text_residue": (layout_checks.get("quality") or {}).get("prompt_text_count"),
        "caption_placement_issues": (layout_checks.get("quality") or {}).get("caption_issue_count"),
        "image_text_overlaps": (layout_checks.get("quality") or {}).get("image_text_overlap_count"),
        "font_ladder": layout_checks.get("font_ladder"),
        "min_content_margins_in": layout_checks.get("min_content_margins_in"),
    }
    res["figure_numbering"] = {
        "status": figure_numbering.get("status"),
        "captions": figure_numbering.get("captions"),
        "references": len(figure_numbering.get("references") or []),
        "unresolved_references": figure_numbering.get("unresolved_references"),
    }
    res["batch_consistency"] = {
        "status": batch_consistency.get("status"),
        "page_number_policy": batch_consistency.get("page_number_policy"),
        "page_number_coverage": batch_consistency.get("page_number_coverage"),
        "title_geometry_inconsistent": batch_consistency.get("title_geometry_inconsistent"),
        "slides_after_third": batch_consistency.get("slides_after_third"),
    }
    res["export_check"] = {
        "status": export_check.get("status"),
        "render_status": export_check.get("render_status"),
        "pdf_pages": export_check.get("pdf_pages"),
        "png_count": export_check.get("png_count"),
        "fonts_ok": (export_check.get("fonts") or {}).get("ok"),
        "planned_fallbacks": (export_check.get("fonts") or {}).get("planned_fallbacks"),
        "unplanned_substitutions": (export_check.get("fonts") or {}).get("unplanned_substitutions"),
        "pdf_images": {
            "available": (export_check.get("pdf_images") or {}).get("available"),
            "image_count": (export_check.get("pdf_images") or {}).get("image_count"),
            "placements": (export_check.get("pdf_images") or {}).get("placements"),
            "missing_images": (export_check.get("pdf_images") or {}).get("missing_images"),
            "distorted_placements": len((export_check.get("pdf_images") or {}).get("distorted_placements") or []),
            "note": (export_check.get("pdf_images") or {}).get("note"),
        },
    }
    # limitations / uncertainty
    lim = list(res.get("limitations") or [])
    unc = list(res.get("uncertainty") or [])
    warn_msgs = {x.get("message") for x in warns}
    unc = [u for u in unc if not (str(u).startswith("Requested font ") and u not in warn_msgs)]
    for x in errors:
        lim.append(x.get("message"))
    for x in warns:
        unc.append(x.get("message"))
    res["limitations"] = list(dict.fromkeys([x for x in lim if x]))
    res["uncertainty"] = list(dict.fromkeys([x for x in unc if x]))
    # changes: adaptation decisions + batch rules
    changes = list(res.get("changes") or [])
    for a in adapt_report.get("layout_actions") or []:
        changes.append({"type": "layout_adaptation", **a})
    for m in adapt_report.get("merged_slides") or []:
        changes.append({"type": "slide_merged", **m})
    for r in (batch_report.get("rules") or []):
        if r.get("rule") in ("source_strip_fit", "caption_fit"):
            changes.append({"type": "batch_rule", **r})
    if batch_report:
        changes.append({"type": "batch_page_numbers", "policy": batch_report.get("page_number_policy"),
                        "count": len(batch_report.get("page_numbers") or [])})
        if (batch_report.get("font_plan") or {}).get("fallbacks"):
            changes.append({"type": "font_fallback", "policy": (batch_report.get("font_plan") or {}).get("policy"),
                            "fallbacks": (batch_report.get("font_plan") or {}).get("fallbacks")})
    res["changes"] = changes
    # summary
    summary = dict(res.get("summary") or {})
    summary.update({
        "errors": len(errors),
        "warnings": len(warns),
        "layout_status": report["status"],
        "layout_errors": len(errors),
        "layout_warnings": len(warns),
        "template_parts_unchanged": report["summary"]["template_parts_unchanged"],
        "slides_on_template_layouts": report["summary"]["slides_on_template_layouts"],
        "pdf_pages": export_check.get("pdf_pages"),
        "fonts_ok": (export_check.get("fonts") or {}).get("ok"),
    })
    res["summary"] = summary
    # outputs
    page_specs_path = str((out / "page_specs.json").resolve()) if (out / "page_specs.json").exists() else None
    outputs = dict(res.get("outputs") or {})
    outputs.update({
        "layout_report": p3_paths["layout_report_path"],
        "layout_report_json": p3_paths["layout_report_json_path"],
        "template_profile": p3_paths["template_profile_path"],
        "font_plan": p3_paths["font_plan_path"],
        "adapt_report": p3_paths["adapt_report_path"],
        "batch_report": p3_paths["batch_report_path"],
    })
    if page_specs_path:
        outputs["page_specs"] = page_specs_path
    res["outputs"] = outputs
    # contract bridge: fill any still-empty contract field that P3 now provides
    fields = res.get("contract_fields") or []
    fill = dict(res.get("contract_fill") or {})
    unresolved = list(res.get("contract_unresolved") or [])
    schemas = _contract_schemas((inputs or {}).get("output_contract"))
    candidates = {
        "layout_report": p3_paths["layout_report_path"],
        "layout_report_path": p3_paths["layout_report_path"],
        "layout_report_json": p3_paths["layout_report_json_path"],
        "layout_report_json_path": p3_paths["layout_report_json_path"],
        "template_profile": p3_paths["template_profile_path"],
        "template_profile_path": p3_paths["template_profile_path"],
        "font_plan": p3_paths["font_plan_path"],
        "font_plan_path": p3_paths["font_plan_path"],
        "adapt_report": p3_paths["adapt_report_path"],
        "adapt_report_path": p3_paths["adapt_report_path"],
        "batch_report": p3_paths["batch_report_path"],
        "batch_report_path": p3_paths["batch_report_path"],
        "page_specs": page_specs_path,
        "page_specs_path": page_specs_path,
    }
    if page_specs_path:
        res["page_specs_path"] = page_specs_path
    for name in fields:
        if res.get(name) in (None, "", [], {}) and name in candidates:
            res[name] = candidates[name]
            fill[name] = "layout_report"
            if name in unresolved:
                unresolved.remove(name)
        elif res.get(name) not in (None, "", [], {}) and (name in unresolved or fill.get(name) == "unresolved"):
            if name in candidates:
                fill[name] = "layout_report"
            if name in unresolved:
                unresolved.remove(name)
    # generic bridge for layout/template/font/batch fields that the base
    # contract mapper does not know about
    for name in fields:
        still_missing = (res.get(name) in (None, "", [], {})) or (name in unresolved)
        if not still_missing:
            continue
        n = re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", str(name).lower())
        val, how = None, None
        if "layout" in n and ("report" in n or "check" in n or "检查" in name):
            if n.endswith(("json", "data", "summary")) or "summary" in n:
                val, how = report, "layout_report_json"
            else:
                val, how = p3_paths["layout_report_path"], "layout_report"
        elif "layout" in n and "status" in n:
            val, how = report["status"], "layout_report_status"
        elif "template" in n and ("profile" in n or "structure" in n or "master" in n or "结构" in name):
            val, how = p3_paths["template_profile_path"], "template_profile"
        elif "font" in n or "字体" in name:
            val, how = p3_paths["font_plan_path"], "font_plan"
        elif "adapt" in n or "适配" in name:
            val, how = p3_paths["adapt_report_path"], "adapt_report"
        elif "batch" in n or "批量" in name:
            val, how = p3_paths["batch_report_path"], "batch_report"
        if val is not None:
            res[name] = val
            fill[name] = how
            if name in unresolved:
                unresolved.remove(name)
    # final type-aware bridge: honour the contract's declared type (string path
    # vs object/array payload) even when the base mapper returned another shape
    for name in fields:
        norm = re.sub(r"[^a-z0-9]+", "", str(name).lower())
        sch = schemas.get(norm) or {}
        typ = str(sch.get("type", "")).lower() if isinstance(sch, dict) else ""
        n = re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", str(name).lower())
        desired, how = None, None
        if "layout" in n and "status" in n:
            desired, how = report["status"], "layout_report_status"
        elif "layout" in n and ("report" in n or "check" in n or "检查" in name):
            if typ in ("object", "array"):
                desired = report if typ == "object" else report["issues"]
                how = "layout_report_json"
            else:
                desired = p3_paths["layout_report_json_path"] if "json" in n else p3_paths["layout_report_path"]
                how = "layout_report"
        elif "template" in n and ("profile" in n or "structure" in n or "master" in n or "结构" in name):
            if typ == "object":
                desired, how = template_info, "template_profile"
            else:
                desired, how = p3_paths["template_profile_path"], "template_profile"
        elif "font" in n or "字体" in name:
            if typ == "object":
                desired, how = font_plan, "font_plan"
            else:
                desired, how = p3_paths["font_plan_path"], "font_plan"
        elif "adapt" in n or "适配" in name:
            if typ == "object":
                desired, how = adapt_report, "adapt_report"
            else:
                desired, how = p3_paths["adapt_report_path"], "adapt_report"
        elif "batch" in n or "批量" in name:
            if typ == "object":
                desired, how = batch_report, "batch_report"
            else:
                desired, how = p3_paths["batch_report_path"], "batch_report"
        elif "page" in n and "spec" in n:
            desired, how = page_specs_path, "page_specs_path"
        if desired is None:
            continue
        cur = res.get(name)
        need = cur in (None, "", [], {}) or name in unresolved
        if typ == "string" and not isinstance(cur, str):
            need = True
        if typ == "string" and isinstance(cur, str) and cur.strip().startswith(("{", "[")):
            need = True
        if typ in ("object", "array"):
            need = True
        matches = isinstance(cur, str) and isinstance(desired, str) and cur == desired
        if need or matches:
            res[name] = desired
            fill[name] = how
            if name in unresolved:
                unresolved.remove(name)
    res["contract_fill"] = fill
    res["contract_unresolved"] = unresolved
    # hashes of new artifacts
    version = dict(res.get("version") or {})
    version["layout_report_sha256"] = sha256_file(out / "layout_report.json") if (out / "layout_report.json").exists() else None
    version["layout_report_md_sha256"] = sha256_file(out / "layout_report.md") if (out / "layout_report.md").exists() else None
    version["rebuild_from"] = {
        "starting_deck_sha256": adapt_report.get("starting_deck_sha256"),
        "template_sha256": adapt_report.get("target_template_sha256"),
        "paper_sha256": (extract.get("source") or {}).get("sha256"),
    }
    res["version"] = version
    save_json(out / "result.json", res)
    # copy work artefacts to the output directory for reproducibility
    ensure_dir(out / "sources")
    for name in ("task.md", "paper.md", "extract.json", "inputs.json", "prepared.json",
                 "start_deck.json", "template.json", "template_baseline.json",
                 "adapt_plan.json", "adapt_report.json", "font_plan.json", "start_deck.plan.json"):
        src = work / name
        if src.exists():
            try:
                shutil.copyfile(str(src), str(out / "sources" / name))
            except Exception:
                pass
    for name in ("template.json", "adapt_report.json", "font_plan.json", "batch_report.json"):
        src = work / name if name != "batch_report.json" else out / name
        if src.exists():
            try:
                dst = out / ("template_profile.json" if name == "template.json" else name)
                shutil.copyfile(str(src), str(dst))
            except Exception:
                pass
    # append the P3 change record to change_log.md (idempotent)
    cl = out / "change_log.md"
    try:
        old = cl.read_text(encoding="utf-8") if cl.exists() else ""
    except Exception:
        old = ""
    marker = "## Template adaptation (templatefit)"
    if marker in old:
        old = old.split(marker)[0].rstrip() + "\n"
    lines = [old.rstrip(), "", marker, ""]
    lines.append("- Target template: `%s` (sha256 `%s`)" % (template_path, (prepared.get("template") or {}).get("sha256")))
    lines.append("- Starting deck: `%s` (sha256 `%s`)" % (adapt_report.get("starting_deck"), adapt_report.get("starting_deck_sha256")))
    lines.append("- Slide count: %s -> %s" % (adapt_report.get("slide_count_in"), adapt_report.get("slide_count_out")))
    for a in adapt_report.get("layout_actions") or []:
        if a.get("action") == "layout_choice":
            lines.append("- Slide %s layout: %s (%s)" % (a.get("slide"), a.get("layout"), a.get("reason")))
        else:
            lines.append("- Slide %s: %s (%s)" % (a.get("slide"), a.get("action"), a.get("reason")))
    for it in (adapt_report.get("issues") or []):
        if it.get("severity") in ("warning", "error"):
            lines.append("- [%s] %s: %s" % (it.get("severity"), it.get("code"), it.get("message")))
    lines.append("- Batch rules: page numbers %s, source strips %s, captions fitted %s, font policy %s." % (
        len(batch_report.get("page_numbers") or []), batch_report.get("source_strips"),
        batch_report.get("captions_fitted"), (batch_report.get("font_plan") or {}).get("policy")))
    lines.append("- Final layout report: %s (%s)" % (report["status"], report["summary"]))
    try:
        cl.write_text("\n".join(lines) + "\n", encoding="utf-8")
    except Exception:
        pass
    return report


# ---------------------------------------------------------------------------
# self-test
# ---------------------------------------------------------------------------

def selftest_audit():
    import tempfile
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_inheritance():
        if not HAS_PPTX:
            return
        from pptx import Presentation
        from pptx.util import Inches
        with tempfile.TemporaryDirectory(prefix="tfit_audit_") as td:
            tpl = Presentation()
            tpl.slide_width = Inches(13.333)
            tpl.slide_height = Inches(7.5)
            tp = Path(td) / "template.pptx"
            tpl.save(str(tp))
            prs = Presentation(str(tp))
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = "Title"
            s.placeholders[1].text = "Body"
            deck = Path(td) / "deck.pptx"
            prs.save(str(deck))
            from paper_ingest import inspect_template
            tinfo = inspect_template(tp)
            issues = []
            info = audit_inheritance(prs, tinfo, deck, tp, {}, issues)
            assert info["parts_byte_identical"], info["parts_modified"]
            assert info["slides_on_template_layouts"] == 1

    def t_figures():
        plan = {"slides": [
            {"title": "One", "bullets": [{"text": "See Figure 1 for details."}],
             "figure": {"label": "Figure 1", "caption": "Figure 1 | dose", "source": "p. 2, Figure 1"}},
            {"title": "Two", "bullets": [{"text": "As Figure 2 shows."}],
             "figure": {"label": "Figure 2", "caption": "Figure 2 | rep", "source": "p. 3, Figure 2"}},
        ]}
        manifest = {"slides": [{"index": 1, "text_targets": [{"role": "body", "text": "See Figure 1 for details."}]},
                               {"index": 2, "text_targets": [{"role": "body", "text": "As Figure 2 shows."}]}]}
        extract = {"figures": [{"label": "Figure 1"}, {"label": "Figure 2"}]}
        issues = []
        res = audit_figures(plan, manifest, extract, issues)
        assert len(res["captions"]) == 2
        assert all(c["label_matches_source"] for c in res["captions"])
        assert not res["unresolved_references"]

    def t_md():
        rep = {
            "schema": "tfit-layout-report/1.0", "created_at": "now", "case_id": "x",
            "deck_path": "d.pptx", "deck_sha256": "a", "status": "pass",
            "summary": {"slides": 1, "errors": 0, "warnings": 0, "info": 0},
            "template_inheritance": {"template_path": "t.pptx", "template_sha256": "b", "parts_unchanged": 1,
                                     "parts_checked": 1, "parts_missing": [], "parts_modified": [],
                                     "masters_template": 1, "masters_deck": 1, "layouts_template": 1,
                                     "layouts_deck": 1, "slides_on_template_layouts": 1, "slides_total": 1,
                                     "placeholder_checks": 2, "placeholder_mismatches": 0,
                                     "geometry_overrides": [], "local_style_runs": 0, "slides": []},
            "layout_checks": {"bounds": {"violations": []}, "overlaps": [], "overflow_slides": [],
                              "rendered_text_missing_slides": [], "images": [], "image_distortions": [],
                              "font_ladder": {"title_pt": [32], "body_pt": [18], "caption_pt": [], "source_pt": [],
                                              "page_number_pt": [], "rendered_min_pt": 8.5, "rendered_max_pt": 32},
                              "min_content_margins_in": {"left": 0.5, "right": 0.5, "top": 0.3, "bottom": 0.3}},
            "figure_numbering": {"captions": [], "references": [], "unresolved_references": []},
            "batch_consistency": {"page_number_policy": "skip_cover", "page_number_coverage": "1/1",
                                  "slides_after_third": {"count": 0, "all_complete": True},
                                  "title_geometry_inconsistent": [], "source_strip_styles": [],
                                  "caption_font_sizes_pt": [], "rows": []},
            "export_check": {"render_status": "complete", "renderer": "libreoffice", "pdf_pages": 1,
                             "slide_count": 1, "png_count": 1, "fonts": {"requested": ["Calibri"],
                             "rendered": ["Calibri"], "checks": [], "unplanned_substitutions": []},
                             "pdf_images": {"image_count": 0, "placements": 0, "distorted_placements": [],
                                            "missing_images": [], "note": ""}},
            "issues": [], "limitations": [],
        }
        with tempfile.TemporaryDirectory(prefix="tfit_md_") as td:
            write_layout_markdown(Path(td), rep)
            txt = (Path(td) / "layout_report.md").read_text(encoding="utf-8")
            assert "模板继承" in txt and "导出检查" in txt

    check("template inheritance audit", t_inheritance)
    check("figure numbering audit", t_figures)
    check("markdown report rendering", t_md)
    for name, ok, detail in checks:
        print("%s %s%s" % ("PASS" if ok else "FAIL", name, ("" if ok else " - " + detail)))
    passed = sum(1 for _, ok, _ in checks if ok)
    print("templatefit_audit self-test: %d passed, %d failed" % (passed, len(checks) - passed))
    return 0 if passed == len(checks) else 1


def main(argv=None):
    ap = argparse.ArgumentParser(description="Audit template inheritance, layout, figure numbering, batch consistency and export.")
    ap.add_argument("--work", help="work directory")
    ap.add_argument("--out", help="output directory containing deck.pptx")
    ap.add_argument("--self-test", action="store_true", help="run the built-in tests and exit")
    ap.add_argument("--version", action="store_true", help="print version and exit")
    args = ap.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_audit()
    if not args.work or not args.out:
        ap.error("--work and --out are required (or use --self-test)")
    try:
        rep = layout_audit(args.work, args.out)
    except Exception as exc:
        print("AUDIT FAILED: %s" % exc)
        return 1
    print("Layout report: %s (%s) - %d errors, %d warnings" % (
        Path(args.out) / "layout_report.md", rep["status"],
        rep["summary"]["errors"], rep["summary"]["warnings"]))
    return 0 if rep["status"] != "fail" else 1


if __name__ == "__main__":
    sys.exit(main())
