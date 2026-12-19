#!/usr/bin/env python3
"""Template-preserving editing, versioning, rollback and per-slide diff for tfit.

The editor is deliberately conservative:

* only the slide parts touched by an operation are allowed to change;
* every other slide, the slide masters, slide layouts, themes and notes
  masters are copied byte-for-byte from the base deck (ZIP-level merge);
* every edit round is committed as a new immutable version with a manifest,
  a per-slide diff and an isolation report;
* a failed edit never replaces the current deck.

Missing optional libraries produce explicit errors and a non-zero exit code
instead of a traceback; no fabricated deck is written.
"""
from __future__ import annotations

import argparse
import copy
import difflib
import hashlib
import io
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path

from skill_common import (
    TOOL_NAME,
    VERSION,
    ensure_dir,
    load_json,
    make_issue,
    norm_space,
    now_iso,
    resolve_path,
    save_json,
    sha256_file,
    write_text,
)

from chart_util import (
    _apply_chart_style,
    add_native_chart,
    chart_caption_text,
    chart_shape_to_dict,
    extract_deck_charts,
    normalize_chart_spec,
)

try:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.enum.shapes import PP_PLACEHOLDER  # type: ignore
    from pptx.enum.text import MSO_ANCHOR  # type: ignore
    from pptx.oxml.ns import qn  # type: ignore
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT  # type: ignore
    from pptx.chart.data import CategoryChartData, XyChartData  # type: ignore
    from pptx.enum.chart import XL_CHART_TYPE  # type: ignore
    HAS_PPTX = True
except Exception:  # pragma: no cover
    HAS_PPTX = False
    RT = None

# Imported lazily-safe helpers from the builder.  They are pure functions that
# only need python-pptx when actually called.
try:
    from deck_build import (
        _add_picture_fitted,
        _add_source_line,
        _add_table_fitted,
        _add_textbox,
        _collect_template_static_text,
        _fit_placeholder,
        _layout_geom,
        _ph_kind,
        _resolve_layout,
        _set_paragraphs,
        _shape_bbox,
        _source_text,
        _write_notes_and_map,
    )
except Exception:  # pragma: no cover
    pass

_INCH = 914400.0
_SCHEMA_DECK = "tfit-deck/1.0"
_SCHEMA_DIFF = "tfit-diff/1.0"
_SCHEMA_VERSIONS = "tfit-versions/1.0"
_SLIDE_RE = re.compile(r"^ppt/slides/slide\d+\.xml$")
_TEMPLATE_PREFIXES = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/notesMasters/")
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


class EditError(Exception):
    pass


# ---------------------------------------------------------------------------
# small shape / text helpers
# ---------------------------------------------------------------------------

def _inches(value):
    return None if value is None else round(float(value) / _INCH, 3)


def _bbox(shape, slide=None):
    try:
        if shape.left is not None and shape.top is not None and shape.width is not None and shape.height is not None:
            return {"x": _inches(shape.left), "y": _inches(shape.top), "w": _inches(shape.width), "h": _inches(shape.height)}
    except Exception:
        pass
    if slide is not None and getattr(shape, "is_placeholder", False):
        try:
            idx = int(shape.placeholder_format.idx)
            for lph in slide.slide_layout.placeholders:
                if int(lph.placeholder_format.idx) == idx and lph.left is not None:
                    return {"x": _inches(lph.left), "y": _inches(lph.top), "w": _inches(lph.width), "h": _inches(lph.height)}
        except Exception:
            pass
    return None


def _bbox_tuple(b):
    return (b["x"], b["y"], b["w"], b["h"]) if b else None


def _iter_shapes(shapes):
    for shape in shapes:
        yield shape
        try:
            if shape.shape_type is not None and "GROUP" in str(shape.shape_type):
                for sub in _iter_shapes(shape.shapes):
                    yield sub
        except Exception:
            continue


def _shape_texts(shape):
    try:
        if getattr(shape, "has_text_frame", False):
            return shape.text_frame.text
    except Exception:
        pass
    return ""


def _frames_text(shape):
    out = []
    try:
        if getattr(shape, "has_text_frame", False):
            out.append(("text", shape.text_frame))
    except Exception:
        pass
    return out


def _is_title_shape(shape):
    try:
        if getattr(shape, "is_placeholder", False):
            t = _ph_kind(shape)
            if t in ("TITLE", "CENTER_TITLE"):
                return True
    except Exception:
        pass
    name = (getattr(shape, "name", "") or "").lower()
    return "title" in name and "subtitle" not in name


def _is_body_shape(shape):
    try:
        if getattr(shape, "is_placeholder", False):
            if _ph_kind(shape) in ("BODY", "OBJECT", "VERTICAL_BODY"):
                return True
    except Exception:
        pass
    name = (getattr(shape, "name", "") or "").lower()
    return any(k in name for k in ("body", "content", "outline")) and not any(k in name for k in ("caption", "footer", "source"))


def _is_subtitle_shape(shape):
    try:
        if getattr(shape, "is_placeholder", False) and _ph_kind(shape) == "SUBTITLE":
            return True
    except Exception:
        pass
    name = (getattr(shape, "name", "") or "").lower()
    return "subtitle" in name


def _is_footer_shape(shape):
    try:
        if getattr(shape, "is_placeholder", False) and _ph_kind(shape) in ("FOOTER", "SLIDE_NUMBER", "DATE"):
            return True
    except Exception:
        pass
    name = (getattr(shape, "name", "") or "").lower()
    return any(k in name for k in ("footer", "slide number", "slidenum", "date placeholder"))


def _looks_like_source(text, name=""):
    n = (name or "").lower()
    if any(k in n for k in ("source", "来源", "citation", "locator")):
        return True
    t = norm_space(text)
    if re.match(r"^(source|sources|来源|资料来源|数据来源|引用)\s*[:：]", t, re.I):
        return True
    if len(t) <= 240 and re.match(r"^(?:pp?\.?\s*\d|第\s*\d+\s*页|p\.\s*\d)", t, re.I):
        return True
    if len(t) <= 160 and re.search(r"(?:pp?\.?\s*\d+|第\s*\d+\s*页)", t, re.I) and re.search(
        r"(Figure|Fig\.?|Table|Sec(?:tion)?|Abstract|Results|Methods|Discussion|Conclusion|图|表|结果|方法|讨论|结论|引言|摘要)", t, re.I
    ):
        return True
    return False


def _looks_like_caption(text, name=""):
    n = (name or "").lower()
    if any(k in n for k in ("caption", "图注", "表注")):
        return True
    t = norm_space(text)
    return bool(re.match(r"^(?:(?:Extended\s+Data|Supplementary)\s+)?(?:Figure|Fig\.?|Table|图|表)\s*[A-Z]?\d+[a-z]?\s*[.:|｜—–\-]", t, re.I))


def _role_of_shape(shape):
    if _is_title_shape(shape):
        return "title"
    if _is_subtitle_shape(shape):
        return "subtitle"
    if _is_footer_shape(shape):
        return "footer"
    if _is_body_shape(shape):
        return "body"
    text = _shape_texts(shape)
    if _looks_like_source(text, getattr(shape, "name", "")):
        return "source_locator"
    if _looks_like_caption(text, getattr(shape, "name", "")):
        return "caption"
    return "text"


def _paragraphs(tf):
    out = []
    try:
        for p in tf.paragraphs:
            text = norm_space("".join(r.text for r in p.runs) or p.text)
            if text:
                out.append({"text": text, "level": int(getattr(p, "level", 0) or 0)})
    except Exception:
        pass
    return out


def _title_of_slide(slide):
    try:
        t = slide.shapes.title
    except Exception:
        t = None
    if t is not None and _shape_texts(t).strip():
        return norm_space(_shape_texts(t))
    for shape in _iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and _is_title_shape(shape) and shape.text.strip():
            return norm_space(shape.text)
    return ""


def _body_paragraphs(slide):
    for shape in _iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and _is_body_shape(shape) and shape.text.strip():
            return _paragraphs(shape.text_frame)
    # fall back to the largest non-title text shape
    candidates = []
    for shape in _iter_shapes(slide.shapes):
        if not getattr(shape, "has_text_frame", False) or not shape.text.strip():
            continue
        role = _role_of_shape(shape)
        if role in ("title", "subtitle", "source_locator", "caption", "footer"):
            continue
        b = _bbox(shape, slide)
        area = (b["w"] * b["h"]) if b else 0
        candidates.append((area, shape))
    if candidates:
        candidates.sort(key=lambda x: -x[0])
        return _paragraphs(candidates[0][1].text_frame)
    return []


def _source_of_slide(slide):
    shapes = list(_iter_shapes(slide.shapes))
    for shape in shapes:
        if not getattr(shape, "has_text_frame", False) or not shape.text.strip():
            continue
        if _role_of_shape(shape) == "source_locator":
            return norm_space(shape.text)
    return ""


def _subtitle_of_slide(slide):
    for shape in _iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and _is_subtitle_shape(shape) and shape.text.strip():
            return norm_space(shape.text)
    return ""


def _caption_of_slide(slide):
    for shape in _iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and _looks_like_caption(shape.text, getattr(shape, "name", "")):
            return norm_space(shape.text)
    return ""


def _notes_text(slide):
    try:
        if slide.has_notes_slide:
            tf = slide.notes_slide.notes_text_frame
            if tf is not None:
                return tf.text
    except Exception:
        pass
    return ""


def _footer_state(slide):
    state = []
    for shape in _iter_shapes(slide.shapes):
        if _is_footer_shape(shape):
            state.append({"name": getattr(shape, "name", ""), "text": _shape_texts(shape)})
    return state


def _image_record(shape, slide):
    try:
        if not ("PICTURE" in str(shape.shape_type) or hasattr(shape, "image")):
            return None
        blob = shape.image.blob
        sha = hashlib.sha256(blob).hexdigest()
        native = None
        try:
            from PIL import Image  # type: ignore
            with Image.open(io.BytesIO(blob)) as im:
                native = [int(im.size[0]), int(im.size[1])]
        except Exception:
            native = None
        crop = {}
        for k in ("left", "right", "top", "bottom"):
            try:
                crop[k] = float(getattr(shape, "crop_" + k))
            except Exception:
                crop[k] = 0.0
        return {
            "name": getattr(shape, "name", "Picture"),
            "sha256": sha,
            "bbox": _bbox(shape, slide),
            "crop": crop,
            "native_px": native,
            "alt": "",
        }
    except Exception:
        return None


def _table_record(shape, slide):
    if not getattr(shape, "has_table", False):
        return None
    try:
        table = shape.table
        rows = []
        for r in table.rows:
            rows.append([norm_space(c.text) for c in r.cells])
        return {"name": getattr(shape, "name", "Table"), "bbox": _bbox(shape, slide), "rows": rows}
    except Exception:
        return None


def _chart_records(slide, index):
    out = []
    for shape in _iter_shapes(slide.shapes):
        try:
            if getattr(shape, "has_chart", False):
                rec = chart_shape_to_dict(shape, index)
                rec["shape_kind"] = "chart"
                out.append(rec)
        except Exception:
            continue
    return out


def _text_shapes(slide):
    out = []
    for shape in _iter_shapes(slide.shapes):
        if not getattr(shape, "has_text_frame", False):
            continue
        text = norm_space(shape.text)
        if not text:
            continue
        out.append({
            "name": getattr(shape, "name", ""),
            "role": _role_of_shape(shape),
            "placeholder_type": _ph_kind(shape) if getattr(shape, "is_placeholder", False) else None,
            "idx": int(shape.placeholder_format.idx) if getattr(shape, "is_placeholder", False) else None,
            "text": text,
            "paragraphs": _paragraphs(shape.text_frame),
            "bbox": _bbox(shape, slide),
        })
    return out


# ---------------------------------------------------------------------------
# deck inspection
# ---------------------------------------------------------------------------

def _template_part_hashes(path, prefixes=_TEMPLATE_PREFIXES):
    out = {}
    try:
        with zipfile.ZipFile(path) as zf:
            for name in sorted(zf.namelist()):
                if any(name.startswith(p) for p in prefixes) and name.endswith(".xml"):
                    out[name] = hashlib.sha256(zf.read(name)).hexdigest()
    except Exception:
        pass
    return out


def _theme_info(pptx_path):
    try:
        from paper_ingest import _theme_info as ti
        return ti(pptx_path)
    except Exception:
        return {"file": None, "major_font": None, "minor_font": None, "ea_font": None, "colors": {}, "fonts": {}}


def inspect_deck(pptx_path, work=None, include_state=True):
    pptx_path = Path(pptx_path)
    out = {
        "schema": _SCHEMA_DECK,
        "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "path": str(pptx_path.resolve()),
        "filename": pptx_path.name,
        "sha256": sha256_file(pptx_path) if pptx_path.exists() else None,
        "bytes": pptx_path.stat().st_size if pptx_path.exists() else None,
        "slide_count": 0,
        "slides": [],
        "template_part_hashes": {},
        "theme": {},
        "status": "failed",
    }
    if not HAS_PPTX:
        out["error"] = "python-pptx is not available; the .pptx cannot be inspected."
        return out
    try:
        prs = Presentation(str(pptx_path))
    except Exception as exc:
        out["error"] = "The .pptx cannot be opened: %s" % exc
        return out
    out["status"] = "complete"
    out["slide_width_in"] = round(float(prs.slide_width) / _INCH, 3) if prs.slide_width else None
    out["slide_height_in"] = round(float(prs.slide_height) / _INCH, 3) if prs.slide_height else None
    out["slide_count"] = len(prs.slides)
    out["template_part_hashes"] = _template_part_hashes(pptx_path)
    out["theme"] = _theme_info(pptx_path)
    for i, slide in enumerate(prs.slides, 1):
        rec = inspect_slide(slide, i)
        rec["slide_id"] = str(slide.part.partname).lstrip("/")
        rec["layout"] = slide.slide_layout.name if slide.slide_layout is not None else None
        rec["footer"] = _footer_state(slide)
        rec["notes"] = _notes_text(slide)
        rec["notes_present"] = bool(rec["notes"].strip())
        rec["title"] = _title_of_slide(slide)
        rec["subtitle"] = _subtitle_of_slide(slide)
        rec["bullets"] = _body_paragraphs(slide)
        rec["source"] = _source_of_slide(slide)
        rec["caption"] = _caption_of_slide(slide)
        rec["text_shapes"] = _text_shapes(slide)
        rec["charts"] = _chart_records(slide, i)
        rec["images"] = [x for x in (_image_record(s, slide) for s in _iter_shapes(slide.shapes)) if x]
        rec["tables"] = [x for x in (_table_record(s, slide) for s in _iter_shapes(slide.shapes)) if x]
        rec["has_notes"] = bool(slide.has_notes_slide)
        out["slides"].append(rec)
    return out


def inspect_slide(slide, index):
    placeholders = []
    filled = []
    for ph in slide.placeholders:
        try:
            typ = _ph_kind(ph)
            text = norm_space(ph.text) if ph.has_text_frame else ""
            rec = {"idx": int(ph.placeholder_format.idx), "type": typ, "name": ph.name, "text": text[:400], "filled": bool(text)}
            placeholders.append(rec)
            if text:
                filled.append({"idx": rec["idx"], "role": _role_of_shape(ph), "text": text})
        except Exception:
            continue
    return {
        "index": index,
        "placeholders": placeholders,
        "filled_placeholders": filled,
        "has_chart_shape": any(getattr(s, "has_chart", False) for s in _iter_shapes(slide.shapes)),
        "has_figure_shape": any(getattr(s, "has_text_frame", False) is False and hasattr(s, "image") for s in _iter_shapes(slide.shapes)),
        "has_table_shape": any(getattr(s, "has_table", False) for s in _iter_shapes(slide.shapes)),
    }


# ---------------------------------------------------------------------------
# plan / manifest reconstruction from an existing deck
# ---------------------------------------------------------------------------

def _meta_for_edit(work):
    work = Path(work)
    prepared = load_json(work / "prepared.json", {}) or {}
    extract = load_json(work / "extract.json", {}) or {}
    inputs = load_json(work / "inputs.json", {}) or {}
    constraints = prepared.get("constraints") or inputs.get("constraints") or {}
    lang = constraints.get("language") or extract.get("language") or "en"
    if lang not in ("en", "zh"):
        lang = "zh" if re.search(r"[\u3400-\u9fff]", str(extract.get("title", "")) + str(extract.get("abstract", ""))) else "en"
    meta = {
        "language": lang,
        "title": extract.get("title") or "",
        "audience": constraints.get("audience") or "",
        "duration_min": constraints.get("duration_min"),
        "case_id": prepared.get("case_id") or inputs.get("case_id") or "unspecified",
        "template": (prepared.get("template") or {}).get("path") or "",
        "paper": (prepared.get("paper") or {}).get("path") or "",
    }
    return meta


def _chart_bindings(work, out=None):
    work = Path(work)
    data = load_json(work / "chart_bindings.json", {}) or {}
    out_map = {}
    items = []
    if isinstance(data, list):
        items = data
    elif isinstance(data, dict):
        items = data.get("bindings") or data.get("charts") or []
        if not items and data:
            for k, v in data.items():
                if isinstance(v, dict):
                    v = dict(v)
                    v.setdefault("key", k)
                    items.append(v)
    for item in items:
        if not isinstance(item, dict):
            continue
        key = item.get("key")
        if key is None:
            key = "%s:%s" % (item.get("slide"), item.get("chart", 0))
        out_map[str(key)] = item
    return out_map


def _parse_label_and_caption(caption, label=""):
    caption = norm_space(caption)
    if not label:
        m = re.match(r"^((?:(?:Extended\s+Data|Supplementary)\s+)?(?:Figure|Fig\.?|Table|图|表)\s*[A-Z]?\d+[a-z]?)", caption, re.I)
        if m:
            label = m.group(1)
    return label, caption


def plan_from_deck(pptx_path, work, out=None, chart_bindings=None):
    """Create a plan-shaped view of an existing deck for independent audit."""
    work = Path(work)
    extract = load_json(work / "extract.json", {}) or {}
    meta0 = _meta_for_edit(work)
    state = inspect_deck(pptx_path)
    bindings = chart_bindings if chart_bindings is not None else _chart_bindings(work)
    slides = []
    for i, s in enumerate(state.get("slides", []), 1):
        title = s.get("title") or ("Slide %d" % i)
        figure = None
        if s.get("images"):
            im = s["images"][0]
            label, caption = _parse_label_and_caption(s.get("caption", ""))
            figure = {
                "label": label,
                "caption": caption or s.get("caption", ""),
                "source": s.get("source", ""),
                "type": "data",
                "provenance": "",
                "path": None,
            }
        table = None
        if s.get("tables"):
            t = s["tables"][0]
            rows = t.get("rows") or []
            headers = rows[0] if rows else []
            label, caption = _parse_label_and_caption(s.get("caption", ""))
            table = {
                "label": label if not label or "table" in label.lower() or "表" in label else "",
                "caption": caption or s.get("caption", ""),
                "source": s.get("source", ""),
                "headers": headers,
                "rows": rows[1:],
            }
        chart = None
        for ci, ch in enumerate(s.get("charts", [])):
            binding = bindings.get("%d:%d" % (i, ci)) or bindings.get("%d" % i) or {}
            label = norm_space(binding.get("label") or "")
            caption = norm_space(binding.get("caption") or s.get("caption") or "")
            if label and caption and label.lower() not in caption.lower():
                caption = label + " | " + caption
            source = norm_space(binding.get("source") or s.get("source") or "")
            spec = {
                "type": binding.get("type") or ch.get("chart_type") or "column",
                "label": label,
                "caption": caption,
                "source": source,
                "unit": binding.get("unit") or ch.get("axis_title") or "",
                "title": binding.get("title") or ch.get("title") or "",
                "categories": ch.get("categories") or [],
                "series": ch.get("series") or [],
                "show_values": ch.get("show_values"),
                "number_format": ch.get("number_format"),
            }
            if binding.get("data_file"):
                spec["data_file"] = binding["data_file"]
                if binding.get("x") is not None:
                    spec["x"] = binding["x"]
                if binding.get("y") is not None:
                    spec["y"] = binding["y"]
            if not chart:
                chart = spec
        bullets = []
        for b in s.get("bullets", []):
            item = dict(b) if isinstance(b, dict) else {"text": str(b), "level": 0}
            if not item.get("evidence") and s.get("source"):
                item["evidence"] = s.get("source", "")
            bullets.append(item)
        slides.append({
            "id": "s%d" % i,
            "kind": "title" if i == 1 else ("figure" if figure else ("table" if table else ("chart" if chart else "content"))),
            "layout": s.get("layout"),
            "title": title,
            "claim": title,
            "subtitle": s.get("subtitle", ""),
            "bullets": bullets,
            "figure": figure,
            "table": table,
            "chart": chart,
            "source": s.get("source", ""),
            "notes": s.get("notes", ""),
            "placeholder_issue": None,
        })
    meta = dict(meta0)
    meta["title"] = meta.get("title") or (slides[0]["title"] if slides else "Academic presentation")
    meta["slide_count"] = len(slides)
    return {"schema": "tfit-plan/1.0", "meta": meta, "slides": slides}


def manifest_from_deck(pptx_path, work, plan=None, baseline=None, output_hashes=None, edit_mode=False):
    """Build a P1/tfit-compatible build manifest for an existing deck."""
    work = Path(work)
    prepared = load_json(work / "prepared.json", {}) or {}
    extract = load_json(work / "extract.json", {}) or {}
    inputs = load_json(work / "inputs.json", {}) or {}
    state = inspect_deck(pptx_path)
    plan = plan or plan_from_deck(pptx_path, work)
    baseline = baseline or {}
    template_info = load_json(work / "template.json", {}) or {}
    base_hashes = baseline.get("hashes") or {}
    static_by_slide = {}
    try:
        _prs = Presentation(str(pptx_path))
        for _i, _sl in enumerate(_prs.slides):
            static_by_slide[_i] = _collect_template_static_text(_sl.slide_layout)
    except Exception:
        static_by_slide = {}
    out_hashes = output_hashes if output_hashes is not None else _template_part_hashes(pptx_path)
    slides = []
    for i, s in enumerate(state.get("slides", []), 1):
        p = plan.get("slides", [])[i - 1] if i - 1 < len(plan.get("slides", [])) else {}
        targets = []
        for t in s.get("text_shapes", []):
            if not t.get("bbox"):
                continue
            targets.append({
                "role": t.get("role", "text"),
                "text": t.get("text", ""),
                "bbox": t["bbox"],
                "is_placeholder": t.get("placeholder_type") is not None,
                "shape_id": None,
                "name": t.get("name", ""),
            })
        for t in s.get("tables", []):
            if t.get("bbox"):
                targets.append({
                    "role": "table",
                    "text": " ".join(" ".join(r) for r in t.get("rows", [])),
                    "bbox": t["bbox"],
                    "is_placeholder": False,
                    "shape_id": None,
                    "name": t.get("name", "Table"),
                })
        for ch in s.get("charts", []):
            if ch.get("bbox"):
                targets.append({
                    "role": "chart",
                    "text": "",
                    "bbox": ch["bbox"],
                    "is_placeholder": False,
                    "shape_id": None,
                    "name": ch.get("name", "Chart"),
                })
        images = []
        for im in s.get("images", []):
            if not im.get("bbox"):
                continue
            images.append({
                "bbox": im["bbox"],
                "crop": im.get("crop", {}),
                "native_px": im.get("native_px"),
                "name": im.get("name", "Picture"),
                "alt": "",
                "sha256": im.get("sha256"),
            })
        chart = None
        if s.get("charts"):
            chart = p.get("chart") or {}
            ch0 = s["charts"][0]
            chart = dict(chart)
            chart.setdefault("label", "")
            chart.setdefault("caption", s.get("caption", ""))
            chart.setdefault("source", s.get("source", ""))
            chart["shape_name"] = ch0.get("name")
            chart["chart_type"] = ch0.get("chart_type")
            chart["categories"] = ch0.get("categories") or []
            chart["series"] = ch0.get("series") or []
            chart["axis_title"] = ch0.get("axis_title")
            chart["show_values"] = ch0.get("show_values")
        table = None
        if s.get("tables"):
            t = s["tables"][0]
            rows = t.get("rows") or []
            table = {
                "label": (p.get("table") or {}).get("label", ""),
                "caption": (p.get("table") or {}).get("caption", s.get("caption", "")),
                "source": (p.get("table") or {}).get("source", s.get("source", "")),
                "rows": max(0, len(rows) - 1),
                "cols": len(rows[0]) if rows else 0,
            }
        figure = p.get("figure")
        slides.append({
            "index": i,
            "slide_id": s.get("slide_id"),
            "id": p.get("id") or ("s%d" % i),
            "kind": p.get("kind") or "content",
            "title": s.get("title", ""),
            "claim": (p.get("claim") or s.get("title", "")),
            "source": s.get("source", ""),
            "layout": s.get("layout"),
            "master_index": 0,
            "layout_index": 0,
            "requested_layout": p.get("layout"),
            "layout_was_fallback": False,
            "notes": s.get("notes", ""),
            "notes_was_auto": False,
            "bullets": s.get("bullets", []),
            "figure": ({"label": (figure or {}).get("label", ""), "caption": (figure or {}).get("caption", ""), "path": None, "type": (figure or {}).get("type", ""), "provenance": (figure or {}).get("provenance", ""), "source": (figure or {}).get("source", "")} if figure else None),
            "table": table,
            "chart": chart,
            "source_shape_id": None,
            "placeholder_inventory": s.get("placeholders", []),
            "filled_placeholders": s.get("filled_placeholders", []),
            "text_targets": targets,
            "images": images,
            "template_static_text": static_by_slide.get(i - 1, []),
            "fit_adjustments": [],
            "has_figure_shape": bool(s.get("images")),
            "has_table_shape": bool(s.get("tables")),
            "has_chart_shape": bool(s.get("charts")),
        })
    manifest = {
        "schema": "tfit-build/1.0",
        "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "case_id": plan.get("meta", {}).get("case_id") or prepared.get("case_id") or "unspecified",
        "deck_path": str(Path(pptx_path).resolve()),
        "deck_filename": Path(pptx_path).name,
        "slide_width_in": state.get("slide_width_in") or 13.333,
        "slide_height_in": state.get("slide_height_in") or 7.5,
        "slide_count": len(slides),
        "edit_mode": bool(edit_mode),
        "template": {
            "path": baseline.get("path") or (prepared.get("template") or {}).get("path"),
            "original_path": Path(baseline.get("path")).name if baseline.get("path") else None,
            "origin": "baseline",
            "used": bool(base_hashes),
            "fallback": not bool(base_hashes),
            "sha256": baseline.get("sha256"),
            "existing_slide_count": 0,
            "removed_existing_slides": 0,
            "kept_existing_slides": True,
            "layout_count": 0,
            "master_count": 0,
            "input_part_hashes": base_hashes,
            "output_part_hashes": out_hashes,
            "capabilities": template_info.get("capabilities", {}),
        },
        "paper": {
            "path": (plan.get("meta") or {}).get("paper"),
            "sha256": (extract.get("source") or {}).get("sha256"),
            "page_count": extract.get("page_count"),
            "title": extract.get("title"),
        },
        "meta": plan.get("meta") or {},
        "slides": slides,
        "issues": [],
        "normalized_plan": plan,
        "statistics": {
            "slides": len(slides),
            "slides_with_source": sum(1 for x in slides if x["source"]),
            "slides_with_notes": sum(1 for x in slides if x["notes"]),
            "slides_with_figure": sum(1 for x in slides if x["has_figure_shape"]),
            "slides_with_table": sum(1 for x in slides if x["has_table_shape"]),
            "slides_with_chart": sum(1 for x in slides if x["has_chart_shape"]),
        },
    }
    return manifest


def _template_static_text(slide_state):
    # Static design text (not placeholders) inherited from the layout.  Used by
    # the render audit to avoid reporting template artwork as orphan text.
    out = []
    try:
        # slide_state does not retain the python-pptx layout object; callers
        # that need static text pass it separately.  Empty is safe (adds only
        # "orphan_rendered_text" warnings, never errors).
        return out
    except Exception:
        return out


# ---------------------------------------------------------------------------
# version store
# ---------------------------------------------------------------------------

def _versions_dir(out):
    return ensure_dir(Path(out) / "versions")


def _load_index(out):
    p = Path(out) / "versions" / "index.json"
    data = load_json(p)
    if not isinstance(data, dict):
        data = {"schema": _SCHEMA_VERSIONS, "current": None, "deliverable": None, "versions": []}
    data.setdefault("schema", _SCHEMA_VERSIONS)
    data.setdefault("versions", [])
    data.setdefault("current", None)
    data.setdefault("deliverable", None)
    return data


def _save_index(out, index):
    out = ensure_dir(out)
    _versions_dir(out)
    save_json(Path(out) / "versions" / "index.json", index)
    save_json(Path(out) / "version_history.json", index)


def load_index(out):
    return _load_index(out)


def _version_num(v):
    m = re.search(r"(\d+)$", str(v or ""))
    return int(m.group(1)) if m else -1


def _next_version(index):
    nums = [_version_num(v.get("version")) for v in index.get("versions", [])]
    return "v%d" % ((max(nums) if nums else -1) + 1)


def _version_dir(out, version):
    return Path(out) / "versions" / version


def version_deck_path(out, version):
    return _version_dir(out, version) / "deck.pptx"


def current_deck_path(out):
    return Path(out) / "deck.pptx"


def _find_version(index, version):
    for v in index.get("versions", []):
        if v.get("version") == version:
            return v
    return None


def commit_version(out, deck_path, action, message="", parent=None, ops=None, isolation=None, extra=None, artifacts=None):
    """Copy deck into a new immutable version and update the index."""
    out = ensure_dir(out)
    deck_path = Path(deck_path)
    index = _load_index(out)
    if not index.get("versions"):
        version = "v0" if action == "base" else "v1"
    else:
        version = _next_version(index)
    vdir = ensure_dir(_version_dir(out, version))
    target = vdir / "deck.pptx"
    shutil.copyfile(str(deck_path), str(target))
    sha = sha256_file(target)
    state = inspect_deck(target)
    save_json(vdir / "slide_state.json", state)
    meta = {
        "schema": "tfit-version/1.0",
        "version": version,
        "parent": parent,
        "action": action,
        "message": message or "",
        "created_at": now_iso(),
        "deck_sha256": sha,
        "slide_count": state.get("slide_count"),
        "pptx": "versions/%s/deck.pptx" % version,
        "ops": ops or [],
        "isolation": isolation or {},
    }
    if extra:
        for k, v in extra.items():
            if k not in ("ops", "isolation"):
                meta[k] = v
    # diff against parent
    diff = None
    if parent:
        parent_deck = version_deck_path(out, parent)
        if parent_deck.exists():
            try:
                diff = diff_decks(parent_deck, target)
                save_json(vdir / "diff.json", diff)
                write_text(vdir / "diff.md", diff_markdown(diff))
                meta["diff_summary"] = diff.get("summary", {})
            except Exception as exc:
                meta["diff_error"] = str(exc)
    # artifacts (e.g. the applied ops file)
    if artifacts:
        for name, path in artifacts.items():
            try:
                if path and Path(path).exists():
                    shutil.copyfile(str(path), str(vdir / name))
            except Exception:
                pass
    save_json(vdir / "meta.json", meta)
    # update index
    index["versions"].append({
        "version": version,
        "parent": parent,
        "action": action,
        "message": message or "",
        "created_at": meta["created_at"],
        "deck_sha256": sha,
        "slide_count": state.get("slide_count"),
        "deliverable": False,
        "pptx": "versions/%s/deck.pptx" % version,
        "meta": "versions/%s/meta.json" % version,
        "diff": ("versions/%s/diff.json" % version) if diff else None,
    })
    index["current"] = version
    _save_index(out, index)
    # current root deck = latest
    root = ensure_dir(out) / "deck.pptx"
    tmp = root.with_suffix(".pptx.tmp")
    shutil.copyfile(str(target), str(tmp))
    os.replace(str(tmp), str(root))
    write_change_log(out, index)
    return {"version": version, "meta": meta, "diff": diff}


def rollback_to(out, target_version, message=""):
    out = ensure_dir(out)
    index = _load_index(out)
    target = _find_version(index, target_version)
    if target is None:
        raise EditError("Version %s does not exist." % target_version)
    deck = version_deck_path(out, target_version)
    if not deck.exists():
        raise EditError("Snapshot for %s is missing." % target_version)
    parent = index.get("current")
    res = commit_version(out, deck, action="rollback", message=message or ("rollback to %s" % target_version), parent=parent,
                         extra={"rollback_to": target_version, "restored_from": target_version},
                         isolation={"status": "not_applicable", "note": "rollback copies an immutable snapshot"})
    return res


def set_deliverable(out, version=None):
    out = ensure_dir(out)
    index = _load_index(out)
    if version is None:
        version = index.get("current")
    if version is None:
        raise EditError("No version is available to designate as deliverable.")
    entry = _find_version(index, version)
    if entry is None:
        raise EditError("Version %s does not exist." % version)
    deck = version_deck_path(out, version)
    if not deck.exists():
        raise EditError("Snapshot for %s is missing." % version)
    for v in index.get("versions", []):
        v["deliverable"] = (v.get("version") == version)
    index["deliverable"] = version
    _save_index(out, index)
    root = Path(out) / "deck.pptx"
    shutil.copyfile(str(deck), str(root))
    save_json(Path(out) / "deliverable.json", {
        "version": version,
        "deck": "deck.pptx",
        "sha256": sha256_file(root),
        "designated_at": now_iso(),
        "action": entry.get("action"),
        "message": entry.get("message", ""),
    })
    write_change_log(out, index)
    return entry


def write_change_log(out, index=None):
    out = ensure_dir(out)
    index = index or _load_index(out)
    lines = [
        "# Change log and version record",
        "",
        "- Deck: `deck.pptx` (root copy = deliverable after `finalize`)",
        "- Current version: %s" % (index.get("current") or "none"),
        "- Deliverable version: %s" % (index.get("deliverable") or "not designated yet"),
        "- Versions are immutable snapshots under `versions/<version>/deck.pptx`.",
        "",
    ]
    for v in index.get("versions", []):
        meta = load_json(_version_dir(out, v["version"]) / "meta.json", {}) or {}
        mark = " **[DELIVERABLE]**" if v.get("deliverable") else ""
        lines.append("## %s - %s%s" % (v["version"], v.get("action"), mark))
        lines.append("")
        lines.append("- Created: %s" % v.get("created_at"))
        lines.append("- Parent: %s" % (v.get("parent") or "none (base)"))
        lines.append("- Slides: %s" % v.get("slide_count"))
        lines.append("- Deck SHA-256: `%s`" % v.get("deck_sha256"))
        if v.get("message"):
            lines.append("- Message: %s" % v["message"])
        if meta.get("rollback_to"):
            lines.append("- Rolled back to: %s" % meta["rollback_to"])
        iso = meta.get("isolation") or {}
        if iso.get("status"):
            lines.append("- Isolation: %s (untouched slides unchanged: %s; template parts unchanged: %s)" % (
                iso.get("status"), iso.get("untouched_slides_unchanged"), iso.get("template_parts_unchanged")))
        ops = meta.get("ops") or []
        if ops:
            lines.append("")
            lines.append("### Operations")
            lines.append("")
            for i, op in enumerate(ops, 1):
                reason = op.get("reason") or "(no reason recorded)"
                slide_ref = op.get("slide") if op.get("slide") is not None else op.get("slide_id")
                lines.append("%d. `%s` - slide %s - %s" % (i, op.get("op"), slide_ref if slide_ref is not None else "-", reason))
                if op.get("result"):
                    lines.append("   - result: %s" % op["result"])
                if op.get("detail"):
                    lines.append("   - detail: %s" % op["detail"])
            lines.append("")
        ds = meta.get("diff_summary") or {}
        if ds:
            lines.append("")
            lines.append("### Diff summary")
            lines.append("")
            lines.append("- Slides before/after: %s -> %s" % (ds.get("slides_before"), ds.get("slides_after")))
            lines.append("- Changed slides: %s; unchanged: %s; added: %s; removed: %s; moved: %s" % (
                ds.get("changed"), ds.get("unchanged"), ds.get("added"), ds.get("removed"), ds.get("moved")))
            lines.append("")
            lines.append("Per-slide detail: `versions/%s/diff.md`." % v["version"])
        lines.append("")
    write_text(Path(out) / "change_log.md", "\n".join(lines))


# ---------------------------------------------------------------------------
# diff
# ---------------------------------------------------------------------------

def _part_hashes(path):
    out = {}
    try:
        with zipfile.ZipFile(path) as zf:
            for name in sorted(zf.namelist()):
                out[name] = hashlib.sha256(zf.read(name)).hexdigest()
    except Exception:
        pass
    return out


def _slide_components(slide_state):
    return {
        "title": slide_state.get("title", ""),
        "subtitle": slide_state.get("subtitle", ""),
        "bullets": slide_state.get("bullets", []),
        "text_shapes": [(t.get("name"), t.get("text")) for t in slide_state.get("text_shapes", [])],
        "caption": slide_state.get("caption", ""),
        "source": slide_state.get("source", ""),
        "notes": slide_state.get("notes", ""),
        "charts": slide_state.get("charts", []),
        "images": [i.get("sha256") for i in slide_state.get("images", [])],
        "tables": slide_state.get("tables", []),
    }


def _slide_changes(old_s, new_s):
    a = _slide_components(old_s)
    b = _slide_components(new_s)
    changes = {}
    for key in ("title", "subtitle", "caption", "source", "notes"):
        if a[key] != b[key]:
            changes[key] = {"old": a[key], "new": b[key]}
    if a["bullets"] != b["bullets"]:
        old_lines = [x.get("text", "") for x in a["bullets"]]
        new_lines = [x.get("text", "") for x in b["bullets"]]
        changes["bullets"] = {
            "old": old_lines,
            "new": new_lines,
            "diff": list(difflib.unified_diff(old_lines, new_lines, lineterm="", n=0)),
        }
    if a["text_shapes"] != b["text_shapes"]:
        changed = []
        old_map = {n: t for n, t in a["text_shapes"]}
        new_map = {n: t for n, t in b["text_shapes"]}
        for name in sorted(set(old_map) | set(new_map)):
            if old_map.get(name) != new_map.get(name):
                changed.append({"name": name, "old": old_map.get(name, ""), "new": new_map.get(name, "")})
        changes["text_shapes"] = changed
    if a["charts"] != b["charts"]:
        changes["charts"] = {"old": a["charts"], "new": b["charts"]}
    if a["images"] != b["images"]:
        changes["images"] = {"old": a["images"], "new": b["images"]}
    if a["tables"] != b["tables"]:
        changes["tables"] = {"old": a["tables"], "new": b["tables"]}
    return changes


def diff_decks(old_path, new_path):
    old = inspect_deck(old_path)
    new = inspect_deck(new_path)
    old_slides = old.get("slides", [])
    new_slides = new.get("slides", [])
    used_old = set()
    used_new = set()
    matches = []
    # Pass 1: exact component match (detects moves and unchanged pages even
    # when python-pptx renumbers slide parts by position on save).
    old_comps = [_slide_components(s) for s in old_slides]
    for ni, ns in enumerate(new_slides):
        if ni in used_new:
            continue
        comp = _slide_components(ns)
        candidates = [oi for oi in range(len(old_slides)) if oi not in used_old and old_comps[oi] == comp]
        if not candidates:
            continue
        oi = ni if ni in candidates else candidates[0]
        matches.append((oi, ni, "exact"))
        used_old.add(oi)
        used_new.add(ni)
    # Pass 2: pair remaining slides by position so changed pages are detected.
    for ni in range(len(new_slides)):
        if ni in used_new:
            continue
        if ni < len(old_slides) and ni not in used_old:
            matches.append((ni, ni, "position"))
            used_old.add(ni)
            used_new.add(ni)
    summary = {"slides_before": len(old_slides), "slides_after": len(new_slides),
               "changed": 0, "unchanged": 0, "added": 0, "removed": 0, "moved": 0}
    by_new = {ni: (oi, kind) for oi, ni, kind in matches}
    per_slide = []
    for ni, s in enumerate(new_slides):
        sid = s["slide_id"]
        if ni in by_new:
            oi, kind = by_new[ni]
            old_s = old_slides[oi]
            changes = _slide_changes(old_s, s)
            moved = oi != ni
            if kind == "exact":
                status = "moved" if moved else "unchanged"
                if moved:
                    summary["moved"] += 1
                else:
                    summary["unchanged"] += 1
            else:
                status = "changed"
                summary["changed"] += 1
                if moved:
                    summary["moved"] += 1
            per_slide.append({
                "slide": ni + 1,
                "slide_id": sid,
                "old_index": oi + 1,
                "new_index": ni + 1,
                "status": status,
                "moved": moved,
                "changes": changes,
                "title": s.get("title", ""),
            })
        else:
            summary["added"] += 1
            per_slide.append({
                "slide": ni + 1,
                "slide_id": sid,
                "old_index": None,
                "new_index": ni + 1,
                "status": "added",
                "moved": False,
                "changes": {"added_slide": {"title": s.get("title", ""), "notes": s.get("notes", "")}},
                "title": s.get("title", ""),
            })
    for oi, old_s in enumerate(old_slides):
        if oi in used_old:
            continue
        summary["removed"] += 1
        per_slide.append({
            "slide": oi + 1,
            "slide_id": old_s["slide_id"],
            "old_index": oi + 1,
            "new_index": None,
            "status": "removed",
            "moved": False,
            "changes": {"removed_slide": {"title": old_s.get("title", "")}},
            "title": old_s.get("title", ""),
        })
    old_parts = _part_hashes(old_path)
    new_parts = _part_hashes(new_path)
    changed_parts = sorted(p for p in set(old_parts) & set(new_parts) if old_parts[p] != new_parts[p])
    added_parts = sorted(p for p in new_parts if p not in old_parts)
    removed_parts = sorted(p for p in old_parts if p not in new_parts)
    template_parts = [p for p in changed_parts + removed_parts if p.startswith(_TEMPLATE_PREFIXES)]
    unchanged_slide_parts = [r["slide_id"] for r in per_slide if r["status"] == "unchanged"]
    return {
        "schema": _SCHEMA_DIFF,
        "created_at": now_iso(),
        "old": {"path": str(Path(old_path).resolve()), "sha256": old.get("sha256"), "slides": old.get("slide_count")},
        "new": {"path": str(Path(new_path).resolve()), "sha256": new.get("sha256"), "slides": new.get("slide_count")},
        "summary": summary,
        "per_slide": per_slide,
        "parts": {
            "changed": changed_parts,
            "added": added_parts,
            "removed": removed_parts,
            "template_parts_changed": template_parts,
            "unchanged_slides": unchanged_slide_parts,
        },
        "template_parts_unchanged": not template_parts,
    }


def diff_markdown(diff):
    s = diff.get("summary", {})
    lines = [
        "# Per-slide diff",
        "",
        "- Before: `%s` (%s slides, sha256 `%s`)" % (diff["old"]["path"], diff["old"]["slides"], str(diff["old"].get("sha256"))[:16]),
        "- After: `%s` (%s slides, sha256 `%s`)" % (diff["new"]["path"], diff["new"]["slides"], str(diff["new"].get("sha256"))[:16]),
        "- Summary: %s changed, %s unchanged, %s added, %s removed, %s moved" % (
            s.get("changed"), s.get("unchanged"), s.get("added"), s.get("removed"), s.get("moved")),
        "- Template parts unchanged: %s" % diff.get("template_parts_unchanged"),
        "",
        "| Slide | Slide id | Status | Title |",
        "|---:|---|---|---|",
    ]
    for r in diff.get("per_slide", []):
        lines.append("| %s | %s | %s | %s |" % (r.get("new_index") if r.get("new_index") is not None else r.get("old_index"),
                                               r.get("slide_id", "").split("/")[-1], r.get("status"), (r.get("title") or "").replace("|", "\\|")[:80]))
    lines.append("")
    for r in diff.get("per_slide", []):
        if r.get("status") == "unchanged":
            continue
        lines.append("## Slide %s (%s)" % (r.get("new_index") if r.get("new_index") is not None else r.get("old_index"), r.get("status")))
        lines.append("")
        if r.get("moved") and r.get("old_index") != r.get("new_index"):
            lines.append("- moved from slide %s to slide %s" % (r.get("old_index"), r.get("new_index")))
            lines.append("")
        ch = r.get("changes", {})
        for key in ("title", "subtitle", "caption", "source", "notes"):
            if key in ch:
                lines.append("- **%s**" % key)
                lines.append("  - before: %s" % (ch[key].get("old") or "_(empty)_"))
                lines.append("  - after: %s" % (ch[key].get("new") or "_(empty)_"))
        if "bullets" in ch:
            lines.append("- **bullets**")
            lines.append("  - before: %s" % " / ".join(ch["bullets"].get("old") or []))
            lines.append("  - after: %s" % " / ".join(ch["bullets"].get("new") or []))
        if "text_shapes" in ch:
            lines.append("- **text shapes**")
            for it in ch["text_shapes"]:
                lines.append("  - %s: %r -> %r" % (it.get("name"), (it.get("old") or "")[:120], (it.get("new") or "")[:120]))
        if "charts" in ch:
            lines.append("- **charts**")
            lines.append("  - before: %s" % json.dumps(ch["charts"].get("old"), ensure_ascii=False)[:600])
            lines.append("  - after: %s" % json.dumps(ch["charts"].get("new"), ensure_ascii=False)[:600])
        if "images" in ch:
            lines.append("- **images** changed")
        if "tables" in ch:
            lines.append("- **tables** changed")
        if "added_slide" in ch:
            lines.append("- added slide: %s" % json.dumps(ch["added_slide"], ensure_ascii=False)[:400])
        if "removed_slide" in ch:
            lines.append("- removed slide: %s" % json.dumps(ch["removed_slide"], ensure_ascii=False)[:400])
        lines.append("")
    if diff["parts"].get("template_parts_changed"):
        lines.append("## Template parts changed")
        lines.append("")
        for p in diff["parts"]["template_parts_changed"]:
            lines.append("- `%s`" % p)
        lines.append("")
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------------------
# ZIP-level part-preserving merge
# ---------------------------------------------------------------------------

def _rels_map(zf, part):
    rel_name = part.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
    if part.startswith("ppt/charts/"):
        rel_name = part.replace("ppt/charts/", "ppt/charts/_rels/") + ".rels"
    if part.startswith("ppt/notesSlides/"):
        rel_name = part.replace("ppt/notesSlides/", "ppt/notesSlides/_rels/") + ".rels"
    out = {}
    if rel_name not in zf.namelist():
        return out, rel_name
    try:
        import xml.etree.ElementTree as ET
        root = ET.fromstring(zf.read(rel_name))
        for rel in root:
            rid = rel.get("Id")
            target = rel.get("Target") or ""
            rtype = rel.get("Type") or ""
            if target.startswith("/"):
                part_target = target.lstrip("/")
            else:
                base = part.rsplit("/", 1)[0]
                parts = (base + "/" + target).split("/")
                stack = []
                for seg in parts:
                    if seg == "..":
                        if stack:
                            stack.pop()
                    elif seg and seg != ".":
                        stack.append(seg)
                part_target = "/".join(stack)
            out[rid] = {"target": target, "part": part_target, "type": rtype, "external": bool(rel.get("TargetMode") == "External")}
    except Exception:
        pass
    return out, rel_name


def _slide_related_parts(zf, slide_part, rel_type_suffix):
    rels, _ = _rels_map(zf, slide_part)
    out = []
    for rid, rel in rels.items():
        if rel["type"].endswith(rel_type_suffix) and not rel["external"]:
            out.append(rel["part"])
    return out


def _notes_slides(zf, slide_part):
    return _slide_related_parts(zf, slide_part, "/notesSlide")


def _chart_parts(zf, slide_part):
    return _slide_related_parts(zf, slide_part, "/chart")


def merge_preserving(base_path, edited_path, content_slides, notes_slides, structural=False, notes_created=False):
    """Merge only allowed parts from the edited package onto the base package.

    content_slides: slide part names (e.g. ppt/slides/slide3.xml) whose shapes
    changed.  notes_slides: slide part names whose speaker notes changed.
    Everything else is restored from base bytes.
    """
    base_path = Path(base_path)
    edited_path = Path(edited_path)
    with zipfile.ZipFile(base_path) as zbase, zipfile.ZipFile(edited_path) as zedit:
        base_names = set(zbase.namelist())
        edit_names = zedit.namelist()
        base_parts = {n: zbase.read(n) for n in base_names}
        edit_parts = {n: zedit.read(n) for n in edit_names}
        allow_changed = set()
        allow_new_prefixes = (
            "ppt/slides/", "ppt/notesSlides/", "ppt/notesMasters/", "ppt/charts/",
            "ppt/embeddings/", "ppt/media/", "ppt/theme/",
        )
        # changed slide XML + rels for content slides and for slides whose
        # notes relationship was added (notes-only edits touch the rels part)
        for sp in set(content_slides) | set(notes_slides):
            allow_changed.add(sp)
            rel_name = sp.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            allow_changed.add(rel_name)
        # notes slides for note-changed slides (and content slides, whose notes
        # may be re-serialized by the writer)
        note_targets = set()
        for sp in set(notes_slides) | set(content_slides):
            for np in _notes_slides(zbase, sp):
                allow_changed.add(np)
                note_targets.add(np)
                nrel = np.replace("ppt/notesSlides/", "ppt/notesSlides/_rels/") + ".rels"
                allow_changed.add(nrel)
        # chart parts + embeddings for changed slides
        for sp in content_slides:
            for cp in _chart_parts(zbase, sp):
                allow_changed.add(cp)
                crel = cp.replace("ppt/charts/", "ppt/charts/_rels/") + ".rels"
                allow_changed.add(crel)
                rels, _ = _rels_map(zbase, cp)
                for rid, rel in rels.items():
                    if not rel["external"] and rel["part"].startswith("ppt/embeddings/"):
                        allow_changed.add(rel["part"])
        if structural or notes_created:
            allow_changed.update({"ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"})
        allow_changed.update({"[Content_Types].xml", "docProps/app.xml"})
        # never allow the template parts to change
        allow_changed = {p for p in allow_changed if not p.startswith(_TEMPLATE_PREFIXES)}
        out_parts = {}
        restored = []
        new_parts = []
        for name in edit_names:
            if name not in base_parts:
                new_parts.append(name)
                # New parts created by python-pptx for notes/charts/media/theme
                # are part of the edited artifact; include them so the package
                # stays consistent.
                out_parts[name] = edit_parts[name]
            elif name in allow_changed:
                if edit_parts[name] != base_parts[name]:
                    out_parts[name] = edit_parts[name]
                else:
                    out_parts[name] = base_parts[name]
            else:
                out_parts[name] = base_parts[name]
                if edit_parts[name] != base_parts[name]:
                    restored.append(name)
        missing_from_edit = sorted(p for p in base_parts if p not in edit_parts)
        excluded_missing = set()
        # Parts removed by python-pptx are intended deletions (slides + their
        # private notes/charts/media).  Template parts must never disappear.
        for p in missing_from_edit:
            if p.startswith(_TEMPLATE_PREFIXES):
                raise EditError("The editor removed a template part: %s" % p)
            excluded_missing.add(p)
        # write deterministic zip
        tmp_out = edited_path.with_suffix(".merged.pptx")
        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
            for name in edit_names:
                if name in out_parts:
                    zout.writestr(name, out_parts[name])
        return {
            "output_path": tmp_out,
            "restored_parts": restored,
            "new_parts": new_parts,
            "removed_parts": missing_from_edit,
            "allowed_changed": sorted(p for p in allow_changed if p in base_parts and edit_parts.get(p) != base_parts.get(p)),
        }


def verify_isolation(base_path, final_path, edited_path, content_slides, notes_slides, base_state, final_state):
    issues = []
    base_parts = _part_hashes(base_path)
    final_parts = _part_hashes(final_path)
    checks = {
        "template_parts_checked": 0,
        "template_parts_unchanged": True,
        "template_parts_changed": [],
        "untouched_slides_checked": 0,
        "untouched_slides_unchanged": True,
        "untouched_slides_changed": [],
        "untouched_notes_checked": 0,
        "untouched_notes_unchanged": True,
        "untouched_notes_changed": [],
        "footer_preserved": True,
        "footer_changes": [],
        "restored_parts": [],
        "new_parts": [],
        "removed_parts": [],
    }
    # template parts: every baseline template part that still exists must match.
    # New notes master files are additive and allowed.
    with zipfile.ZipFile(base_path) as zb:
        base_template = sorted(n for n in zb.namelist() if n.startswith(_TEMPLATE_PREFIXES) and n.endswith(".xml"))
    for part in base_template:
        checks["template_parts_checked"] += 1
        if final_parts.get(part) != base_parts.get(part):
            checks["template_parts_unchanged"] = False
            checks["template_parts_changed"].append(part)
            issues.append(make_issue("template_parts_modified", "error", "Template part changed during edit: %s" % part))
    if base_state.get("slide_width_in") and final_state.get("slide_width_in"):
        if abs(float(base_state["slide_width_in"]) - float(final_state["slide_width_in"])) > 0.01 or abs(float(base_state.get("slide_height_in") or 0) - float(final_state.get("slide_height_in") or 0)) > 0.01:
            checks["slide_size_preserved"] = False
            issues.append(make_issue("slide_size_modified", "error", "Slide size changed during edit."))
        else:
            checks["slide_size_preserved"] = True
    # untouched slides: slide XML, rels, and notes must be byte-identical
    with zipfile.ZipFile(base_path) as zbase, zipfile.ZipFile(final_path) as zfinal:
        base_slides = [s["slide_id"] for s in base_state.get("slides", [])]
        final_slide_ids = {s["slide_id"] for s in final_state.get("slides", [])}
        for sid in base_slides:
            rel = sid.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            if sid not in final_slide_ids:
                continue
            if sid in content_slides or sid in notes_slides:
                continue
            checks["untouched_slides_checked"] += 1
            if base_parts.get(sid) != final_parts.get(sid) or base_parts.get(rel) != final_parts.get(rel):
                checks["untouched_slides_unchanged"] = False
                checks["untouched_slides_changed"].append(sid)
                issues.append(make_issue("untouched_slide_modified", "error", "Untouched slide changed: %s" % sid))
            if sid not in notes_slides:
                for np in _notes_slides(zbase, sid):
                    checks["untouched_notes_checked"] += 1
                    if base_parts.get(np) != final_parts.get(np):
                        checks["untouched_notes_unchanged"] = False
                        checks["untouched_notes_changed"].append(np)
                        issues.append(make_issue("untouched_notes_modified", "error", "Speaker notes of an untouched slide changed: %s" % np))
        # footer state for touched slides
        old_by_id = {s["slide_id"]: s for s in base_state.get("slides", [])}
        new_by_id = {s["slide_id"]: s for s in final_state.get("slides", [])}
        for sid in content_slides:
            if sid in old_by_id and sid in new_by_id:
                if old_by_id[sid].get("footer") != new_by_id[sid].get("footer"):
                    checks["footer_preserved"] = False
                    checks["footer_changes"].append({"slide_id": sid, "old": old_by_id[sid].get("footer"), "new": new_by_id[sid].get("footer")})
                    issues.append(make_issue("footer_modified", "error", "Footer/slide-number text changed on edited slide %s." % sid))
    return checks, issues


# ---------------------------------------------------------------------------
# edit operations
# ---------------------------------------------------------------------------

def _resolve_slide(prs, op):
    if op.get("slide_id"):
        want = str(op["slide_id"]).lstrip("/")
        for i, s in enumerate(prs.slides, 1):
            name = str(s.part.partname).lstrip("/")
            if name == want or name.endswith(want) or ("slide" + want) == name:
                return s, i
    val = op.get("slide")
    if isinstance(val, bool):
        raise EditError("slide must be a 1-based index or a slide id")
    if isinstance(val, (int, float)):
        n = int(val)
        if 1 <= n <= len(prs.slides):
            return prs.slides[n - 1], n
        raise EditError("slide index %s is out of range (deck has %d slides)" % (n, len(prs.slides)))
    if isinstance(val, str):
        s = val.strip()
        if s.isdigit():
            n = int(s)
            if 1 <= n <= len(prs.slides):
                return prs.slides[n - 1], n
            raise EditError("slide index %s is out of range" % s)
        for i, sl in enumerate(prs.slides, 1):
            name = str(sl.part.partname).lstrip("/")
            if name == s.lstrip("/") or name.endswith(s) or s == "slide%d" % i or s == "s%d" % i:
                return sl, i
    raise EditError("slide reference %r could not be resolved" % op.get("slide"))


def _find_title_shape(slide):
    try:
        t = slide.shapes.title
    except Exception:
        t = None
    if t is not None:
        return t
    for shape in _iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and _is_title_shape(shape):
            return shape
    return None


def _find_body_shape(slide):
    for shape in _iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and _is_body_shape(shape):
            return shape
    return None


def _find_subtitle_shape(slide):
    for shape in _iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and _is_subtitle_shape(shape):
            return shape
    return None


def _find_source_shape(slide):
    cands = []
    for shape in _iter_shapes(slide.shapes):
        if not getattr(shape, "has_text_frame", False) or not shape.text.strip():
            continue
        if _role_of_shape(shape) == "source_locator":
            cands.append(shape)
    if not cands:
        return None
    cands.sort(key=lambda s: (0 if "source" in (getattr(s, "name", "") or "").lower() else 1, len(s.text)))
    return cands[0]


def _find_caption_shape(slide):
    for shape in _iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and _looks_like_caption(shape.text, getattr(shape, "name", "")):
            return shape
    return None


def _find_shape(slide, spec):
    if spec is None:
        return _find_body_shape(slide)
    if isinstance(spec, (int, float)) and not isinstance(spec, bool):
        target = int(spec)
        for shape in _iter_shapes(slide.shapes):
            try:
                if int(shape.shape_id) == target:
                    return shape
            except Exception:
                continue
        return None
    s = str(spec).strip()
    low = s.lower()
    if low in ("title", "t"):
        return _find_title_shape(slide)
    if low in ("body", "content", "outline", "b"):
        return _find_body_shape(slide)
    if low in ("subtitle", "sub"):
        return _find_subtitle_shape(slide)
    if low in ("caption", "图注", "表注"):
        return _find_caption_shape(slide)
    if low in ("source", "source_locator", "来源"):
        return _find_source_shape(slide)
    if s.isdigit():
        target = int(s)
        for shape in _iter_shapes(slide.shapes):
            try:
                if int(shape.shape_id) == target:
                    return shape
            except Exception:
                continue
    want = re.sub(r"\s+", "", low)
    for shape in _iter_shapes(slide.shapes):
        name = re.sub(r"\s+", "", (getattr(shape, "name", "") or "").lower())
        if name == want or want in name:
            return shape
    return None


def _default_content_rect(slide):
    """Content rectangle that avoids the title and existing body text.

    If the layout has a second content placeholder, it is used directly.  If a
    single body placeholder holds bullets, it is narrowed to the left half and
    the right half is returned for the visual.
    """
    sw = float(slide.part.package.presentation_part.presentation.slide_width) / _INCH
    sh = float(slide.part.package.presentation_part.presentation.slide_height) / _INCH
    title = _find_title_shape(slide)
    tb = _bbox(title, slide) if title is not None else None
    top = (tb["y"] + tb["h"] + 0.15) if tb else 1.5
    bottom = sh - 0.85
    content = []
    try:
        for ph in slide.placeholders:
            if _ph_kind(ph) in ("BODY", "OBJECT", "VERTICAL_BODY"):
                content.append(ph)
    except Exception:
        content = []
    filled = [ph for ph in content if getattr(ph, "has_text_frame", False) and ph.text.strip()]
    empty = [ph for ph in content if ph not in filled]
    if filled and empty:
        bb = _bbox(empty[-1], slide)
        if bb:
            return (bb["x"], bb["y"], bb["w"], bb["h"])
    body = filled[0] if filled else _find_body_shape(slide)
    bb = _bbox(body, slide) if body is not None and getattr(body, "has_text_frame", False) and body.text.strip() else None
    if bb:
        half = bb["w"] * 0.5
        try:
            body.width = Inches(max(1.0, half - 0.06))
        except Exception:
            pass
        left = bb["x"] + half + 0.12
        width = max(1.5, half - 0.12)
        return (left, bb["y"], width, max(1.2, bb["h"]))
    return (0.6, top, max(2.0, sw - 1.2), max(1.5, bottom - top))


def _capture_style(tf):
    pPr = None
    rPr = None
    try:
        p0 = tf.paragraphs[0]
        if p0._p.pPr is not None:
            pPr = copy.deepcopy(p0._p.pPr)
        for run in p0.runs:
            if run.text and run._r.rPr is not None:
                rPr = copy.deepcopy(run._r.rPr)
                break
    except Exception:
        pass
    return pPr, rPr


def _write_paragraphs(tf, items, bullets=True, preserve_style=True):
    """Replace paragraphs while keeping the existing direct run/paragraph style."""
    lines = []
    for item in items:
        if isinstance(item, str):
            text, level = item, 0
        elif isinstance(item, dict):
            text, level = norm_space(item.get("text", item.get("bullet", ""))), int(item.get("level", 0) or 0)
        else:
            continue
        if text:
            lines.append((text, max(0, min(level, 4))))
    pPr, rPr = _capture_style(tf) if preserve_style else (None, None)
    tf.clear()
    first = True
    for text, level in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.text = text
        try:
            if pPr is not None:
                p._p.pPr = copy.deepcopy(pPr)
                if not bullets:
                    p._p.pPr.set("lvl", "0")
                else:
                    p._p.pPr.set("lvl", str(level))
            else:
                if bullets:
                    p.level = level
        except Exception:
            pass
        if rPr is not None:
            for run in p.runs:
                try:
                    run._r.rPr = copy.deepcopy(rPr)
                except Exception:
                    pass


def _set_shape_text(shape, text, bullets=None):
    if shape is None:
        raise EditError("target shape was not found")
    if not getattr(shape, "has_text_frame", False):
        raise EditError("shape %r has no text frame" % getattr(shape, "name", ""))
    role = _role_of_shape(shape)
    if bullets is None:
        bullets = role == "body"
    text = str(text or "")
    items = [line for line in text.splitlines()] if "\n" in text else [text]
    _write_paragraphs(shape.text_frame, items, bullets=bullets)


def _fit_shape(shape, slide, ctx, role):
    try:
        adj = _fit_placeholder(shape, role, slide, ctx.get("template_info") or {})
        if adj:
            ctx.setdefault("fit_adjustments", []).append(adj)
            return adj
    except Exception:
        pass
    return None


def _set_title(slide, op, meta, ctx=None):
    text = op.get("text")
    if text is None:
        raise EditError("set_title requires 'text'")
    shape = _find_title_shape(slide)
    if shape is not None:
        _set_shape_text(shape, text, bullets=False)
        if ctx is not None:
            _fit_shape(shape, slide, ctx, "title")
        return "title placeholder set"
    sw = float(slide.part.package.presentation_part.presentation.slide_width) / _INCH
    color = _source_text(slide, load_json(Path(meta.get("_work", ".")) / "template.json", {}) or {}) if meta.get("_work") else RGBColor(0x22, 0x22, 0x22)
    tb = _add_textbox(slide, str(text), (0.6, 0.35, max(2.0, sw - 1.2), 0.9), 28, color, name="TitleFallback", bold=True)
    return "no title shape; added TitleFallback text box"


def _apply_theme_font(shape, template_info):
    minor = ((template_info or {}).get("theme") or {}).get("minor_font")
    if not minor or shape is None or not getattr(shape, "has_text_frame", False):
        return
    try:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                if r.font.name is None:
                    r.font.name = minor
    except Exception:
        pass


def _add_caption(slide, text, work, near_shape=None):
    template_info = load_json(Path(work) / "template.json", {}) or {}
    color = _source_text(slide, template_info)
    sw = float(slide.part.package.presentation_part.presentation.slide_width) / _INCH
    sh = float(slide.part.package.presentation_part.presentation.slide_height) / _INCH
    cap = norm_space(text)
    x, y, w, h = 0.6, sh - 0.85, sw - 1.2, 0.32
    if near_shape is not None:
        b = _bbox(near_shape, slide)
        if b:
            x, y, w = b["x"], min(sh - 0.62, b["y"] + b["h"] + 0.04), b["w"]
    name = "ChartCaption" if re.search(r"chart|图", cap, re.I) and not re.search(r"figure|table", cap, re.I) else "FigureCaption"
    if re.match(r"^Table\b", cap, re.I):
        name = "TableCaption"
    shape = _add_textbox(slide, cap, (x, y, w, h), 9.5, color, name=name)
    _apply_theme_font(shape, template_info)
    return shape


def _apply_op(prs, op, ctx):
    if not isinstance(op, dict):
        raise EditError("every operation must be an object")
    name = norm_space(op.get("op", "")).lower()
    if not name:
        raise EditError("operation is missing 'op'")
    work = ctx["work"]
    meta = ctx["meta"]
    template_info = ctx["template_info"]
    res = {"op": name, "slide": op.get("slide"), "slide_id": op.get("slide_id"), "reason": op.get("reason", "")}

    def slide_and_index():
        return _resolve_slide(prs, op)

    if name == "set_title":
        slide, idx = slide_and_index()
        res["result"] = _set_title(slide, op, {"_work": str(work)}, ctx)
        res["detail"] = norm_space(op.get("text", ""))[:160]
        return res

    if name in ("set_bullets", "set_body"):
        slide, idx = slide_and_index()
        items = op.get("items")
        if items is None:
            items = op.get("bullets")
        if items is None and op.get("text") is not None:
            items = [line for line in str(op["text"]).splitlines()]
        if items is None:
            raise EditError("%s requires 'items' (list) or 'text'" % name)
        if isinstance(items, str):
            items = [x for x in items.splitlines() if x.strip()]
        shape = None
        if op.get("shape") is not None:
            shape = _find_shape(slide, op.get("shape"))
        if shape is None:
            shape = _find_body_shape(slide)
        if shape is not None:
            _write_paragraphs(shape.text_frame, items, bullets=True)
            _fit_shape(shape, slide, ctx, "body")
            res["result"] = "bullets written to %r" % getattr(shape, "name", "body")
        else:
            title = _find_title_shape(slide)
            b = _bbox(title, slide) if title is not None else None
            sw = float(slide.part.package.presentation_part.presentation.slide_width) / _INCH
            sh = float(slide.part.package.presentation_part.presentation.slide_height) / _INCH
            top = (b["y"] + b["h"] + 0.15) if b else 1.5
            color = _source_text(slide, template_info)
            _add_textbox(slide, "\n".join(("- " + (x.get("text") if isinstance(x, dict) else str(x))) for x in items), (0.7, top, max(2.0, sw - 1.4), max(1.0, sh - top - 0.8)), 16, color, name="BodyFallback")
            res["result"] = "no body shape; added BodyFallback text box"
        res["detail"] = " / ".join((x.get("text") if isinstance(x, dict) else str(x)) for x in items)[:200]
        return res

    if name == "set_text":
        slide, idx = slide_and_index()
        shape = _find_shape(slide, op.get("shape"))
        if shape is None:
            raise EditError("shape %r was not found on slide %s" % (op.get("shape"), idx))
        if op.get("paragraphs") is not None:
            _write_paragraphs(shape.text_frame, op["paragraphs"], bullets=bool(op.get("bullets", False)))
        else:
            _set_shape_text(shape, op.get("text", ""), bullets=op.get("bullets"))
        _role = _role_of_shape(shape)
        if _role in ("title", "body", "subtitle"):
            _fit_shape(shape, slide, ctx, "title" if _role == "title" else "body")
        res["result"] = "text set on %r" % getattr(shape, "name", "")
        res["detail"] = norm_space(op.get("text", ""))[:160]
        return res

    if name == "set_notes":
        slide, idx = slide_and_index()
        text = str(op.get("text", "") or "")
        if not text.strip():
            raise EditError("set_notes requires non-empty 'text'")
        ns = slide.notes_slide
        tf = ns.notes_text_frame
        if tf is None:
            raise EditError("slide %s has no notes text frame" % idx)
        tf.text = text
        res["result"] = "speaker notes set (%d chars)" % len(text)
        return res

    if name == "set_source":
        slide, idx = slide_and_index()
        text = norm_space(op.get("text", ""))
        if not text:
            raise EditError("set_source requires non-empty 'text'")
        shape = _find_source_shape(slide)
        if shape is not None:
            _set_shape_text(shape, text, bullets=False)
            res["result"] = "source locator replaced"
        else:
            shape = _add_source_line(slide, text, meta, template_info)
            res["result"] = "source locator added" if shape is not None else "source locator could not be added"
            if shape is None:
                raise EditError("source locator could not be added")
        res["detail"] = text
        return res

    if name == "set_caption":
        slide, idx = slide_and_index()
        text = norm_space(op.get("text", ""))
        if not text:
            raise EditError("set_caption requires non-empty 'text'")
        shape = _find_caption_shape(slide)
        if shape is not None:
            _set_shape_text(shape, text, bullets=False)
            res["result"] = "caption replaced"
        else:
            near = None
            for s in _iter_shapes(slide.shapes):
                if getattr(s, "has_chart", False) or getattr(s, "has_table", False) or hasattr(s, "image"):
                    near = s
                    break
            _add_caption(slide, text, work, near)
            res["result"] = "caption added"
        res["detail"] = text
        return res

    if name == "replace_text":
        find = str(op.get("find", ""))
        repl = str(op.get("replace", ""))
        if not find:
            raise EditError("replace_text requires 'find'")
        target = op.get("slide")
        if target in ("all", "*", None):
            slides = [(s, i) for i, s in enumerate(prs.slides, 1)]
        else:
            slide, idx = slide_and_index()
            slides = [(slide, idx)]
        count = 0
        for sl, si in slides:
            for shape in _iter_shapes(sl.shapes):
                tfs = []
                if getattr(shape, "has_text_frame", False):
                    tfs.append(shape.text_frame)
                for tf in tfs:
                    for p in list(tf.paragraphs):
                        for run in p.runs:
                            if find in run.text:
                                run.text = run.text.replace(find, repl)
                                count += 1
                        if find in p.text:
                            # occurrence spans multiple runs; rebuild this paragraph's text
                            old = p.text
                            p.text = old.replace(find, repl)
                            count += 1
        if count == 0 and not op.get("optional"):
            raise EditError("replace_text: %r was not found" % find)
        res["result"] = "replaced %d occurrence(s)" % count
        res["detail"] = "%s -> %s" % (find, repl)
        return res

    if name == "move_slide":
        src = op.get("from", op.get("slide"))
        to = op.get("to")
        if src is None or to is None:
            raise EditError("move_slide requires 'from' and 'to'")
        src_i = int(src)
        to_i = int(to)
        n = len(prs.slides)
        if not (1 <= src_i <= n and 1 <= to_i <= n):
            raise EditError("move_slide indices out of range")
        sldIdLst = prs.slides._sldIdLst
        elements = list(sldIdLst)
        el = elements[src_i - 1]
        sldIdLst.remove(el)
        sldIdLst.insert(to_i - 1, el)
        ctx["structural"] = True
        res["result"] = "moved slide %d to position %d" % (src_i, to_i)
        return res

    if name == "delete_slide":
        slide, idx = slide_and_index()
        if len(prs.slides) <= 1:
            raise EditError("delete_slide would leave an empty deck")
        sldIdLst = prs.slides._sldIdLst
        elements = list(sldIdLst)
        el = elements[idx - 1]
        rId = el.get(qn("r:id"))
        sldIdLst.remove(el)
        try:
            prs.part.drop_rel(rId)
        except Exception:
            pass
        ctx["structural"] = True
        res["result"] = "deleted slide %d" % idx
        return res

    if name == "add_slide":
        layout = op.get("layout")
        kind = op.get("kind", "content")
        bullets = op.get("bullets") or []
        rec = _resolve_layout(prs, layout, kind, None, None, bullets)
        if rec is None:
            raise EditError("no usable layout for add_slide")
        slide = prs.slides.add_slide(rec["layout"])
        title = op.get("title")
        if title:
            _set_title(slide, {"text": title}, {"_work": str(work)})
        subtitle = op.get("subtitle")
        if subtitle:
            target = _find_subtitle_shape(slide) or _find_body_shape(slide)
            if target is not None:
                _set_shape_text(target, subtitle, bullets=False)
        if bullets:
            target = _find_body_shape(slide)
            if target is not None:
                _write_paragraphs(target.text_frame, bullets, bullets=True)
            else:
                sw = float(prs.slide_width) / _INCH
                color = _source_text(slide, template_info)
                _add_textbox(slide, "\n".join(("- " + (x.get("text") if isinstance(x, dict) else str(x))) for x in bullets), (0.7, 1.5, max(2.0, sw - 1.4), 4.5), 16, color, name="BodyFallback")
        if op.get("source"):
            _add_source_line(slide, op["source"], meta, template_info)
        if op.get("notes"):
            ns = slide.notes_slide
            ns.notes_text_frame.text = str(op["notes"])
        # move to requested position
        sldIdLst = prs.slides._sldIdLst
        elements = list(sldIdLst)
        new_el = elements[-1]
        sldIdLst.remove(new_el)
        n_after = len(elements) - 1
        if op.get("to") is not None:
            pos = max(1, min(int(op["to"]), n_after + 1))
        elif op.get("after") is not None:
            pos = max(1, min(int(op["after"]) + 1, n_after + 1))
        else:
            pos = n_after + 1
        sldIdLst.insert(pos - 1, new_el)
        ctx["structural"] = True
        res["slide"] = pos
        res["result"] = "added slide at position %d (layout %s)" % (pos, rec["name"])
        return res

    if name == "duplicate_slide":
        slide, idx = slide_and_index()
        src = slide
        new = prs.slides.add_slide(src.slide_layout)
        # clear the layout-cloned shapes
        spTree = new.shapes._spTree
        for el in list(spTree):
            tag = str(el.tag).split("}")[-1]
            if tag in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp", "contentPart"):
                spTree.remove(el)
        # map relationships (media, charts) from source to the new slide
        id_map = {}
        try:
            for rId, rel in list(src.part.rels.items()):
                if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
                    continue
                if rel.is_external:
                    new_rId = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                    new_rId = new.part.relate_to(rel.target_part, rel.reltype)
                id_map[rId] = new_rId
        except Exception:
            pass
        for shape in list(src.shapes):
            el = copy.deepcopy(shape._element)
            for node in el.iter():
                for attr, val in list(node.attrib.items()):
                    if attr.startswith("{" + _R_NS + "}") and val in id_map:
                        node.set(attr, id_map[val])
            spTree.append(el)
        notes = _notes_text(src)
        if notes:
            new.notes_slide.notes_text_frame.text = notes
        # move into place
        sldIdLst = prs.slides._sldIdLst
        elements = list(sldIdLst)
        new_el = elements[-1]
        sldIdLst.remove(new_el)
        n_after = len(elements) - 1
        if op.get("to") is not None:
            pos = max(1, min(int(op["to"]), n_after + 1))
        elif op.get("after") is not None:
            pos = max(1, min(int(op["after"]) + 1, n_after + 1))
        else:
            pos = idx + 1
        sldIdLst.insert(pos - 1, new_el)
        ctx["structural"] = True
        res["slide"] = pos
        res["result"] = "duplicated slide %d to position %d" % (idx, pos)
        if any(rel.reltype == RT.CHART for rel in src.part.rels.values() if not rel.is_external):
            res["detail"] = "chart parts are shared with the source slide; change data with care"
        return res

    if name == "add_picture":
        slide, idx = slide_and_index()
        path_value = op.get("path")
        if not path_value:
            raise EditError("add_picture requires 'path'")
        bases = [Path(work), Path(work) / "figures"]
        prepared = load_json(Path(work) / "prepared.json", {}) or {}
        if prepared.get("input_dir"):
            bases.append(Path(prepared["input_dir"]))
        p = resolve_path(path_value, bases)
        if p is None:
            raise EditError("image file not found: %s" % path_value)
        rect = None
        replace_shape = None
        if op.get("replace") is not None:
            replace_shape = _find_shape(slide, op.get("replace"))
            if replace_shape is not None:
                rect = _bbox_tuple(_bbox(replace_shape, slide))
        raw_rect = op.get("rect")
        if isinstance(raw_rect, (list, tuple)) and len(raw_rect) == 4 and rect is None:
            try:
                rect = tuple(float(x) for x in raw_rect)
            except Exception:
                rect = None
        if rect is None:
            rect = _default_content_rect(slide)
        if replace_shape is not None:
            try:
                replace_shape._element.getparent().remove(replace_shape._element)
            except Exception:
                pass
        caption = norm_space(op.get("caption", ""))
        color = _source_text(slide, template_info)
        pic, cap_shape = _add_picture_fitted(slide, str(p), rect, caption, meta, color, caption_height=0.32 if caption else 0.0, use_caption_textbox=True)
        if pic is None:
            raise EditError("image could not be fitted into the target area")
        _apply_theme_font(cap_shape, template_info)
        if op.get("label"):
            try:
                pic._element.nvPicPr.cNvPr.set("descr", (norm_space(op["label"]) + " " + caption)[:900])
            except Exception:
                pass
        res["result"] = "picture inserted (%s)" % p.name
        res["detail"] = caption[:160]
        return res

    if name == "add_table":
        slide, idx = slide_and_index()
        table = op.get("table") if isinstance(op.get("table"), dict) else op
        headers = [norm_space(h) for h in (table.get("headers") or [])]
        rows = []
        for row in (table.get("rows") or []):
            if isinstance(row, dict):
                row = list(row.values())
            if isinstance(row, (list, tuple)):
                rows.append([norm_space(c) for c in row])
        if not headers or not rows:
            raise EditError("add_table requires headers and rows")
        caption = norm_space(op.get("caption", ""))
        raw_rect = op.get("rect")
        sw = float(slide.part.package.presentation_part.presentation.slide_width) / _INCH
        sh = float(slide.part.package.presentation_part.presentation.slide_height) / _INCH
        if isinstance(raw_rect, (list, tuple)) and len(raw_rect) == 4:
            rect = tuple(float(x) for x in raw_rect)
        else:
            rect = _default_content_rect(slide)
        color = _source_text(slide, template_info)
        ts, tcs = _add_table_fitted(slide, {"headers": headers, "rows": rows}, rect, caption, color, meta)
        if ts is None:
            raise EditError("table could not be fitted")
        _apply_theme_font(tcs, template_info)
        res["result"] = "native table inserted (%d rows x %d cols)" % (len(rows) + 1, len(headers))
        return res

    if name in ("add_chart", "set_chart_data"):
        slide, idx = slide_and_index()
        local_issues = []
        if name == "add_chart":
            spec_raw = op.get("chart") if isinstance(op.get("chart"), dict) else op
            spec_raw = dict(spec_raw)
            spec_raw.setdefault("type", op.get("type", "column"))
            spec = normalize_chart_spec(spec_raw, work=work, input_dir=ctx.get("input_dir"), issues=local_issues, slide=idx)
            if spec is None:
                raise EditError("chart specification invalid: %s" % "; ".join(i.get("message", "") for i in local_issues[:2]))
            raw_rect = op.get("rect")
            sw = float(slide.part.package.presentation_part.presentation.slide_width) / _INCH
            sh = float(slide.part.package.presentation_part.presentation.slide_height) / _INCH
            if isinstance(raw_rect, (list, tuple)) and len(raw_rect) == 4:
                rect = tuple(float(x) for x in raw_rect)
            else:
                rect = _default_content_rect(slide)
            cap = chart_caption_text(spec)
            ch_rect = (rect[0], rect[1], rect[2], max(1.2, rect[3] - (0.32 if cap else 0.0)))
            gf = add_native_chart(slide, spec, ch_rect, template_info)
            if cap:
                _add_caption(slide, cap, work, gf)
            res["result"] = "native chart added (%s)" % spec.get("type")
            res["detail"] = cap[:160]
            return res
        # update an existing chart
        charts = [s for s in _iter_shapes(slide.shapes) if getattr(s, "has_chart", False)]
        cidx = int(op.get("chart", 0) or 0)
        if cidx < 0 or cidx >= len(charts):
            raise EditError("chart index %d not found on slide %s (found %d)" % (cidx, idx, len(charts)))
        chart_shape = charts[cidx]
        chart = chart_shape.chart
        existing_type = str(chart.chart_type).split()[0].strip().lower()
        kind_map = {
            "column_clustered": "column", "bar_clustered": "bar_horizontal", "line_markers": "line",
            "line": "line", "pie": "pie", "doughnut": "doughnut", "area": "area", "xy_scatter": "scatter",
        }
        spec_raw = dict(op)
        spec_raw["type"] = op.get("type") or kind_map.get(existing_type, "column")
        spec = normalize_chart_spec(spec_raw, work=work, input_dir=ctx.get("input_dir"), issues=local_issues, slide=idx)
        if spec is None:
            raise EditError("chart data invalid: %s" % "; ".join(i.get("message", "") for i in local_issues[:2]))
        if spec["type"] == "scatter":
            chart_data = XyChartData()
            xs = spec.get("x_values") or []
            for s in spec.get("series", []):
                ser = chart_data.add_series(s.get("name") or "series")
                for xv, yv in zip(xs, s.get("values", [])):
                    ser.add_data_point(xv, yv)
        else:
            chart_data = CategoryChartData()
            chart_data.categories = spec.get("categories") or []
            for s in spec.get("series", []):
                chart_data.add_series(s.get("name") or "series", s.get("values") or [])
        chart.replace_data(chart_data)
        try:
            _apply_chart_style(chart, spec)
        except Exception:
            pass
        res["result"] = "chart data replaced (%d series x %d categories)" % (len(spec.get("series", [])), len(spec.get("categories", [])))
        res["detail"] = "categories: %s" % ", ".join(str(x) for x in spec.get("categories", [])[:8])
        return res

    raise EditError("unsupported operation: %r" % name)


def edit_deck(ops_path, work, out, base_version=None, message=None):
    work = Path(work)
    out = ensure_dir(out)
    if not HAS_PPTX:
        raise EditError("python-pptx is not available; the deck cannot be edited.")
    ops_doc = load_json(ops_path)
    if ops_doc is None:
        raise EditError("ops JSON could not be read: %s" % ops_path)
    if isinstance(ops_doc, list):
        ops = ops_doc
        file_message = ""
    elif isinstance(ops_doc, dict):
        ops = ops_doc.get("ops")
        file_message = ops_doc.get("message", "")
    else:
        raise EditError("ops JSON must be an object with 'ops' or a list")
    if not isinstance(ops, list) or not ops:
        raise EditError("ops list is empty; an edit round must change at least one thing")
    index = _load_index(out)
    parent = base_version or index.get("current")
    if parent is None:
        root = out / "deck.pptx"
        if not root.exists():
            raise EditError("No current deck and no base version. Run build first, or prepare a starting deck.")
        res0 = commit_version(out, root, action="base", message="base deck registered before editing", parent=None,
                              isolation={"status": "not_applicable"})
        parent = res0["version"]
        index = _load_index(out)
    if base_version:
        deck = version_deck_path(out, base_version)
        if not deck.exists():
            raise EditError("base version %s does not exist" % base_version)
    else:
        deck = out / "deck.pptx"
        if not deck.exists():
            deck = version_deck_path(out, parent)
        if not deck.exists():
            raise EditError("current deck is missing")
    base_state = inspect_deck(deck)
    if base_state.get("status") != "complete":
        raise EditError("base deck could not be opened: %s" % base_state.get("error"))
    meta = _meta_for_edit(work)
    template_info = load_json(work / "template.json", {}) or {}
    prepared = load_json(work / "prepared.json", {}) or {}
    ctx = {
        "work": work,
        "meta": meta,
        "template_info": template_info,
        "input_dir": prepared.get("input_dir"),
        "structural": False,
    }
    tmpdir = Path(tempfile.mkdtemp(prefix="tfit_edit_"))
    try:
        work_copy = tmpdir / "base.pptx"
        shutil.copyfile(str(deck), str(work_copy))
        prs = Presentation(str(work_copy))
        applied = []
        for i, op in enumerate(ops, 1):
            try:
                rec = _apply_op(prs, op, ctx)
            except EditError as exc:
                raise EditError("operation %d (%s) failed: %s" % (i, op.get("op") if isinstance(op, dict) else "?", exc))
            rec["index"] = i
            applied.append(rec)
        edited = tmpdir / "edited.pptx"
        prs.save(str(edited))
        # semantic diff of the writer output against the base
        sem = diff_decks(deck, edited)
        # Slides whose part may be taken from the edited package: any slide
        # that changed, was added, was moved (python-pptx renumbers slide parts
        # by position on save), or had notes changed.  Slides that stayed at
        # the same position with identical content are restored byte-for-byte.
        content_slides = set()
        notes_changed = set()
        for row in sem.get("per_slide", []):
            if row["status"] == "removed":
                continue
            ch = row.get("changes") or {}
            if row["status"] in ("added", "changed", "moved") or row.get("moved"):
                content_slides.add(row["slide_id"])
            if "notes" in ch:
                notes_changed.add(row["slide_id"])
                content_slides.add(row["slide_id"])
        structural = bool(ctx.get("structural")) or sem["summary"].get("added", 0) > 0 or sem["summary"].get("removed", 0) > 0 or sem["summary"].get("moved", 0) > 0
        if not content_slides and not notes_changed and not structural:
            raise EditError("the operations produced no visible change")
        merged = merge_preserving(deck, edited, content_slides, notes_changed, structural=structural, notes_created=bool(notes_changed))
        final_tmp = merged["output_path"]
        # open the merged package to validate the ZIP and read the final state
        try:
            Presentation(str(final_tmp))
        except Exception as exc:
            raise EditError("merged deck does not open: %s" % exc)
        final_state = inspect_deck(final_tmp)
        checks, check_issues = verify_isolation(deck, final_tmp, edited, content_slides, notes_changed, base_state, final_state)
        errors = [x for x in check_issues if x.get("severity") == "error"]
        if errors:
            raise EditError("isolation check failed: %s" % "; ".join(x.get("message", "") for x in errors[:3]))
        checks["restored_parts"] = merged.get("restored_parts", [])
        checks["new_parts"] = merged.get("new_parts", [])
        checks["removed_parts"] = merged.get("removed_parts", [])
        checks["changed_parts"] = merged.get("allowed_changed", [])
        checks["status"] = "verified"
        checks["touched_slides"] = sorted(content_slides)
        checks["notes_slides"] = sorted(notes_changed)
        checks["edited_slides"] = sorted(content_slides)
        msg = message or file_message or ("edit round: %d operation(s)" % len(ops))
        res = commit_version(
            out, final_tmp, action="edit", message=msg, parent=parent,
            ops=applied, isolation=checks,
            artifacts={"ops.json": Path(ops_path)},
            extra={"diff_summary": sem.get("summary", {}), "ops_file": Path(ops_path).name,
                   "fit_adjustments": ctx.get("fit_adjustments", [])},
        )
        return {"ok": True, "version": res["version"], "meta": res["meta"], "diff": res["diff"], "isolation": checks}
    finally:
        shutil.rmtree(str(tmpdir), ignore_errors=True)


# ---------------------------------------------------------------------------
# self-test
# ---------------------------------------------------------------------------

def _make_test_deck(path, slides=3, with_notes=True):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    title_layout = prs.slide_layouts[0] if len(prs.slide_layouts) else None
    content_layout = prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else title_layout
    s1 = prs.slides.add_slide(title_layout)
    s1.shapes.title.text = "Synthetic deck"
    if len(s1.placeholders) > 1:
        s1.placeholders[1].text = "Author | 2026"
    for i in range(2, slides + 1):
        s = prs.slides.add_slide(content_layout)
        s.shapes.title.text = "Slide %d title" % i
        body = None
        for ph in s.placeholders:
            try:
                if _ph_kind(ph) in ("BODY", "OBJECT"):
                    body = ph
                    break
            except Exception:
                pass
        if body is not None:
            body.text = "Point %d A\nPoint %d B" % (i, i)
        try:
            tb = s.shapes.add_textbox(Inches(0.5), Inches(7.0), Inches(12.0), Inches(0.3))
            tb.name = "SourceLocator"
            tb.text_frame.text = "Source: p. %d" % i
        except Exception:
            pass
        if with_notes:
            s.notes_slide.notes_text_frame.text = "Notes for slide %d. Point to the evidence and explain the number." % i
    prs.save(str(path))


def selftest_edit() -> int:
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_inspect():
        if not HAS_PPTX:
            return
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            deck = d / "base.pptx"
            _make_test_deck(deck)
            st = inspect_deck(deck)
            assert st["status"] == "complete", st
            assert st["slide_count"] == 3
            assert st["slides"][1]["title"] == "Slide 2 title"
            assert any(b["text"] for b in st["slides"][1]["bullets"])

    def t_edit_isolation():
        if not HAS_PPTX:
            return
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            work = ensure_dir(d / "work")
            out = ensure_dir(d / "out")
            _make_test_deck(d / "start.pptx")
            shutil.copyfile(str(d / "start.pptx"), str(out / "deck.pptx"))
            base = commit_version(out, out / "deck.pptx", action="base", message="starting deck", parent=None)
            ops = {"message": "Fix slide 2 title only", "ops": [
                {"op": "set_title", "slide": 2, "text": "Revised slide 2 title", "reason": "test"},
                {"op": "set_notes", "slide": 2, "text": "Revised notes for slide 2 with a specific evidence pointer.", "reason": "test"},
            ]}
            save_json(d / "ops.json", ops)
            res = edit_deck(d / "ops.json", work, out)
            assert res["version"] == "v1", res
            assert res["isolation"]["status"] == "verified"
            assert res["isolation"]["untouched_slides_unchanged"] is True
            # slide 3 part must be byte-identical to the base
            with zipfile.ZipFile(base["meta"]["pptx"] if Path(base["meta"]["pptx"]).is_absolute() else out / "versions" / "v0" / "deck.pptx") as zb, zipfile.ZipFile(out / "versions" / "v1" / "deck.pptx") as zf:
                assert zb.read("ppt/slides/slide3.xml") == zf.read("ppt/slides/slide3.xml")
            st = inspect_deck(out / "deck.pptx")
            assert st["slides"][1]["title"] == "Revised slide 2 title"
            assert "Revised notes" in st["slides"][1]["notes"]
            # rollback restores the base content as a new version
            rb = rollback_to(out, "v0", message="undo the edit")
            assert rb["version"] == "v2"
            st2 = inspect_deck(out / "deck.pptx")
            assert st2["slides"][1]["title"] == "Slide 2 title"

    def t_diff_and_fail():
        if not HAS_PPTX:
            return
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            work = ensure_dir(d / "work")
            out = ensure_dir(d / "out")
            _make_test_deck(d / "start.pptx")
            shutil.copyfile(str(d / "start.pptx"), str(out / "deck.pptx"))
            commit_version(out, out / "deck.pptx", action="base", message="base", parent=None)
            bad = {"ops": [{"op": "set_title", "slide": 99, "text": "x"}]}
            save_json(d / "bad.json", bad)
            failed = False
            try:
                edit_deck(d / "bad.json", work, out)
            except EditError:
                failed = True
            assert failed
            idx = load_index(out)
            assert idx["current"] == "v0", idx
            ops = {"ops": [{"op": "replace_text", "slide": "all", "find": "Slide 2 title", "replace": "Changed title"}]}
            save_json(d / "ops.json", ops)
            res = edit_deck(d / "ops.json", work, out)
            diff = res["diff"]
            assert diff["summary"]["changed"] == 1
            changed = [r for r in diff["per_slide"] if r["status"] == "changed"]
            assert changed and "title" in changed[0]["changes"]

    def t_notes_only_and_reorder():
        if not HAS_PPTX:
            return
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            work = ensure_dir(d / "work")
            out = ensure_dir(d / "out")
            _make_test_deck(d / "start.pptx", slides=3, with_notes=False)
            shutil.copyfile(str(d / "start.pptx"), str(out / "deck.pptx"))
            commit_version(out, out / "deck.pptx", action="base", message="base", parent=None)
            save_json(d / "notes.json", {"ops": [{"op": "set_notes", "slide": 1, "text": "New notes on a slide that previously had none.", "reason": "test"}]})
            edit_deck(d / "notes.json", work, out)
            st = inspect_deck(out / "deck.pptx")
            assert st["slides"][0]["notes"].startswith("New notes"), st["slides"][0]["notes"]
            save_json(d / "reorder.json", {"ops": [{"op": "move_slide", "from": 3, "to": 1, "reason": "test"}]})
            res2 = edit_deck(d / "reorder.json", work, out)
            st2 = inspect_deck(out / "deck.pptx")
            assert st2["slides"][0]["title"] == "Slide 3 title", st2["slides"][0]["title"]
            assert st2["slides"][1]["title"] == "Synthetic deck", st2["slides"][1]["title"]
            assert st2["slides"][2]["title"] == "Slide 2 title", st2["slides"][2]["title"]
            assert res2["diff"]["summary"]["moved"] == 3, res2["diff"]["summary"]
            assert res2["isolation"]["template_parts_unchanged"] is True

    def t_chart_edit():
        if not HAS_PPTX:
            return
        from chart_util import add_native_chart, normalize_chart_spec
        from pptx import Presentation
        from pptx.util import Inches
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            deck = d / "start.pptx"
            prs = Presentation()
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            spec = normalize_chart_spec({"type": "column", "label": "Figure 1", "caption": "Figure 1 | Synthetic", "source": "p. 1", "categories": ["A", "B"], "series": [{"name": "S", "values": [1.0, 2.0]}]})
            add_native_chart(slide, spec, (1, 1, 6, 4))
            prs.save(str(deck))
            work = ensure_dir(d / "work")
            out = ensure_dir(d / "out")
            shutil.copyfile(str(deck), str(out / "deck.pptx"))
            commit_version(out, out / "deck.pptx", action="base", message="base", parent=None)
            save_json(d / "chart.json", {"ops": [{"op": "set_chart_data", "slide": 1, "chart": 0, "categories": ["A", "B"], "series": [{"name": "S", "values": [3.0, 4.0]}], "source": "p. 1", "reason": "test"}]})
            res = edit_deck(d / "chart.json", work, out)
            st = inspect_deck(out / "deck.pptx")
            assert st["slides"][0]["charts"][0]["series"][0]["values"] == [3.0, 4.0], st["slides"][0]["charts"]
            changed = [r for r in res["diff"]["per_slide"] if r["status"] == "changed"]
            assert changed and "charts" in changed[0]["changes"]

    for name, fn in [
        ("deck inspection", t_inspect),
        ("local edit isolation and rollback", t_edit_isolation),
        ("failed edit and per-slide diff", t_diff_and_fail),
        ("notes-only edit and reorder", t_notes_only_and_reorder),
        ("native chart data edit", t_chart_edit),
    ]:
        check(name, fn)
    failed = [c for c in checks if not c[1]]
    for name, ok, detail in checks:
        print(("PASS " if ok else "FAIL ") + name + ((" :: " + detail) if detail else ""))
    print("deck_edit self-test: %d passed, %d failed" % (len(checks) - len(failed), len(failed)))
    return 1 if failed else 0


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Template-preserving deck editing, versions, rollback and per-slide diff.")
    parser.add_argument("--self-test", action="store_true", help="run built-in checks and exit")
    parser.add_argument("--version", action="store_true", help="print version and exit")
    args = parser.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_edit()
    parser.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
