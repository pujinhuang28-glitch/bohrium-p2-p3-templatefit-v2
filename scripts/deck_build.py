#!/usr/bin/env python3
"""Build an editable academic deck from a page-level plan.

The builder opens the supplied template, keeps its masters/layouts/theme,
creates slides from those layouts, fills inherited placeholders, inserts
figure images without cropping, adds native editable tables and speaker notes,
and records every target rectangle for the independent render check.
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from functools import lru_cache
from pathlib import Path

from chart_util import add_native_chart, chart_caption_text, chart_shape_to_dict, normalize_chart_spec

from skill_common import (
    SCHEMA_PLAN,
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
    relpath,
    resolve_path,
    save_json,
    sha256_file,
    write_text,
)

try:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.enum.shapes import PP_PLACEHOLDER  # type: ignore
    from pptx.enum.dml import MSO_FILL  # type: ignore
    from pptx.enum.text import MSO_ANCHOR  # type: ignore
    from pptx.oxml.ns import qn  # type: ignore
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT  # type: ignore
    HAS_PPTX = True
except Exception:  # pragma: no cover - exercised by capability tests
    HAS_PPTX = False

    class PP_PLACEHOLDER:  # type: ignore
        TITLE = None
        CENTER_TITLE = None
        SUBTITLE = None
        BODY = None
        OBJECT = None
        PICTURE = None
        TABLE = None
        CHART = None
        VERTICAL_BODY = None
        VERTICAL_TITLE = None

    class MSO_FILL:  # type: ignore
        SOLID = None

    class RGBColor:  # type: ignore
        def __init__(self, *args, **kwargs):
            self.args = args

    class MSO_ANCHOR:  # type: ignore
        TOP = None
        MIDDLE = None
        BOTTOM = None

    def Inches(value):  # type: ignore
        return value

    def Pt(value):  # type: ignore
        return value

    def qn(tag):  # type: ignore
        return tag


_INCH = 914400.0
DEFAULT_SOURCE_COLOR = RGBColor(0x59, 0x59, 0x59)
LIGHT_SOURCE_COLOR = RGBColor(0xDC, 0xDC, 0xDC)
DARK_TEXT = RGBColor(0x22, 0x22, 0x22)
LIGHT_TEXT = RGBColor(0xEE, 0xEE, 0xEE)


# ---------------------------------------------------------------------------
# geometry and colour helpers
# ---------------------------------------------------------------------------

def _box(shape):
    return (float(shape.left) / _INCH, float(shape.top) / _INCH, float(shape.width) / _INCH, float(shape.height) / _INCH)


def _box_dict(box):
    x, y, w, h = box
    return {"x": round(x, 3), "y": round(y, 3), "w": round(w, 3), "h": round(h, 3)}


def _luminance(hex_color):
    h = str(hex_color or "").strip().lstrip("#")
    if len(h) != 6:
        return None
    try:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    except Exception:
        return None
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0


def _ph_kind(ph):
    try:
        return str(ph.placeholder_format.type).split()[0].strip().upper()
    except Exception:
        return "UNKNOWN"


def _layout_geom(slide, ph):
    if ph.left is not None and ph.top is not None and ph.width is not None and ph.height is not None:
        return _box(ph)
    try:
        idx = ph.placeholder_format.idx
        for lph in slide.slide_layout.placeholders:
            if lph.placeholder_format.idx == idx and lph.width is not None:
                return _box(lph)
    except Exception:
        pass
    return None


def _shape_bbox(shape):
    try:
        return _box(shape)
    except Exception:
        return None


def _remove_shape(shape):
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _color_from_node(node, palette):
    for tag in ("srgbClr", "schemeClr", "sysClr"):
        el = node.find(".//a:" + tag, {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"})
        if el is not None:
            val = el.get("val") or el.get("lastClr")
            if tag == "schemeClr" and val in palette:
                return palette[val]
            if val and re.fullmatch(r"[0-9A-Fa-f]{6}", val):
                return val.upper()
    return None


def _theme_palette(template_info):
    colors = {}
    if isinstance(template_info, dict):
        colors = (template_info.get("theme") or {}).get("colors") or {}
    alias = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
    out = dict(colors)
    for k, v in list(colors.items()):
        if k in alias:
            out[k] = colors.get(alias[k], v)
    return out


def _title_color_hex(slide, template_info):
    palette = _theme_palette(template_info)
    # layout title placeholder first, then master title style, then theme dk1
    try:
        for ph in slide.slide_layout.placeholders:
            if _ph_kind(ph) in ("TITLE", "CENTER_TITLE"):
                for node in ph._element.iter():
                    if node.tag.endswith("}rPr") or node.tag.endswith("}defRPr") or node.tag.endswith("}endParaRPr"):
                        c = _color_from_node(node, palette)
                        if c:
                            return c
    except Exception:
        pass
    try:
        tx = slide.slide_layout.slide_master.element.find(qn("p:txStyles"))
        if tx is not None:
            title_style = tx.find(qn("p:titleStyle"))
            if title_style is not None:
                for node in title_style.iter():
                    if node.tag.endswith("}rPr") or node.tag.endswith("}defRPr"):
                        c = _color_from_node(node, palette)
                        if c:
                            return c
    except Exception:
        pass
    return palette.get("dk1") or palette.get("tx1") or "000000"


def _is_dark_slide(slide, template_info):
    # Do not call slide/layout/master .background here: python-pptx materializes
    # inherited background XML on read, which would modify the template parts.
    # The title colour is inherited from the layout/master and is the safer cue.
    title_c = _title_color_hex(slide, template_info)
    return (_luminance(title_c) or 0) > 0.62


def _source_text(slide, template_info):
    return LIGHT_SOURCE_COLOR if _is_dark_slide(slide, template_info) else DEFAULT_SOURCE_COLOR


# ---------------------------------------------------------------------------
# text fitting (size only; never font family or colour)
# ---------------------------------------------------------------------------

_FONT_HINTS = {
    "cambria": ["cambria.ttc", "cambria.ttf", "cambriab.ttf"],
    "calibri": ["calibri.ttf", "calibril.ttf", "calibrib.ttf"],
    "carlito": ["carlito-regular.ttf", "carlito-bold.ttf"],
    "caladea": ["caladea-regular.ttf", "caladea-bold.ttf"],
    "arial": ["arial.ttf", "arialbd.ttf"],
    "liberationsans": ["liberationsans-regular.ttf", "liberationsans-bold.ttf"],
    "timesnewroman": ["times.ttf", "timesbd.ttf"],
    "liberationserif": ["liberationserif-regular.ttf", "liberationserif-bold.ttf"],
    "georgia": ["georgia.ttf", "georgiab.ttf"],
    "microsoftyahei": ["msyh.ttc", "msyhbd.ttc", "msyh.ttf"],
    "simsun": ["simsun.ttc", "simsunb.ttf"],
    "simhei": ["simhei.ttf"],
    "notosanscjksc": ["NotoSansCJK-Regular.ttc", "NotoSansCJK-Bold.ttc"],
    "sourcehansans": ["SourceHanSansSC-Regular.otf", "SourceHanSansSC-Bold.otf"],
    "dejavusans": ["DejaVuSans.ttf", "DejaVuSans-Bold.ttf"],
}


def _font_dirs():
    dirs = [
        Path("C:/Windows/Fonts"),
        Path.home() / "AppData/Local/Microsoft/Windows/Fonts",
        Path("/usr/share/fonts"),
        Path("/usr/local/share/fonts"),
        Path.home() / ".fonts",
        Path.home() / ".local/share/fonts",
        Path("/System/Library/Fonts"),
        Path("/Library/Fonts"),
        Path.home() / "Library/Fonts",
    ]
    return [d for d in dirs if d.exists()]


@lru_cache(maxsize=64)
def _search_font_file(family, bold=False):
    key = re.sub(r"[^a-z0-9]+", "", str(family or "").lower())
    names = _FONT_HINTS.get(key)
    if not names:
        return None
    if bold:
        # prefer the bold variant when it is obvious in the hint list
        bold_names = [n for n in names if "bold" in n.lower() or "bd." in n.lower()]
        names = bold_names + [n for n in names if n not in bold_names]
    for d in _font_dirs():
        try:
            for p in d.rglob("*"):
                if p.is_file() and p.name.lower() in [n.lower() for n in names]:
                    return str(p)
        except Exception:
            continue
        for n in names:
            p = d / n
            if p.exists():
                return str(p)
    return None


@lru_cache(maxsize=128)
def _find_font_file(family, bold=False, cjk=False):
    fam = family or ("Microsoft YaHei" if cjk else "Calibri")
    try:
        from pptx.text.fonts import FontFiles  # type: ignore
        return FontFiles.find(fam, bold, False)
    except Exception:
        pass
    p = _search_font_file(fam, bold)
    if p:
        return p
    # ask fontconfig for the font that the renderer will actually use
    exe = shutil.which("fc-match")
    if exe:
        try:
            proc = subprocess.run([exe, "-f", "%{file}", "%s:style=%s" % (fam, "Bold" if bold else "Regular")], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=20, text=True, encoding="utf-8", errors="replace")
            if proc.returncode == 0 and proc.stdout.strip() and Path(proc.stdout.strip()).exists():
                return proc.stdout.strip()
        except Exception:
            pass
    if not cjk:
        try:
            from matplotlib import font_manager as fm  # type: ignore
            from matplotlib.font_manager import FontProperties, findfont  # type: ignore
            path = findfont(FontProperties(family=fam), fallback_to_default=False)
            if path and Path(path).exists():
                return path
        except Exception:
            pass
    return None


def _effective_font_size(shape, slide, template_info, role="body"):
    sizes = []
    try:
        for p in shape.text_frame.paragraphs:
            for run in p.runs:
                if run.font.size is not None:
                    sizes.append(float(run.font.size.pt))
    except Exception:
        pass
    if sizes:
        return max(sizes)
    # explicit placeholder-level list style
    try:
        for node in shape._element.iter(qn("a:defRPr")):
            if node.get("sz"):
                try:
                    return float(node.get("sz")) / 100.0
                except Exception:
                    pass
    except Exception:
        pass
    try:
        idx = shape.placeholder_format.idx
        for lph in slide.slide_layout.placeholders:
            if lph.placeholder_format.idx == idx:
                for node in lph._element.iter(qn("a:defRPr")):
                    if node.get("sz"):
                        try:
                            return float(node.get("sz")) / 100.0
                        except Exception:
                            pass
    except Exception:
        pass
    try:
        tx = slide.slide_layout.slide_master.element.find(qn("p:txStyles"))
        if tx is not None:
            style_tag = "p:titleStyle" if role == "title" else "p:bodyStyle"
            style = tx.find(qn(style_tag))
            if style is not None:
                lvl = style.find(qn("a:lvl1pPr"))
                if lvl is not None:
                    dr = lvl.find(qn("a:defRPr"))
                    if dr is not None and dr.get("sz"):
                        return float(dr.get("sz")) / 100.0
    except Exception:
        pass
    if role == "title":
        return 44.0
    if role == "subtitle":
        return 28.0
    if role in ("body", "figure_caption"):
        return 32.0
    return 18.0


def _wrap_tokens_pil(text, font, width):
    """Wrap mixed Latin/CJK text using measured glyph widths (points)."""
    import re as _re
    tokens = _re.findall(r"[\u3400-\u9fff]|[^\s\u3400-\u9fff]+", str(text))
    if not tokens:
        return [""]
    lines = []
    line = ""
    for tok in tokens:
        sep = ""
        if line and not (_re.search(r"[\u3400-\u9fff]", line[-1]) or _re.search(r"[\u3400-\u9fff]", tok)):
            sep = " "
        cand = line + sep + tok
        try:
            w = font.getlength(cand) / 10.0
        except Exception:
            w = len(cand) * 0.55 * (font.size / 10.0)
        if w <= width or not line:
            if w <= width or len(tok) <= 1:
                line = cand
                continue
        if line:
            lines.append(line)
            line = ""
        # a single token can still be wider than the box; split on characters
        if font.getlength(tok) / 10.0 > width:
            cur = ""
            for ch in tok:
                cand = cur + ch
                if font.getlength(cand) / 10.0 <= width or not cur:
                    cur = cand
                else:
                    lines.append(cur)
                    cur = ch
            line = cur
        else:
            line = tok
    if line:
        lines.append(line)
    return lines


def _pil_fit_size(tf, shape, role, max_size, floor, font_path):
    from PIL import ImageFont  # type: ignore
    try:
        avail_w = float(shape.width) / 12700.0  # EMU -> points
        avail_h = float(shape.height) / 12700.0
        for attr in ("margin_left", "margin_right"):
            v = getattr(tf, attr, None)
            if v is not None:
                avail_w -= float(v) / 12700.0
        for attr in ("margin_top", "margin_bottom"):
            v = getattr(tf, attr, None)
            if v is not None:
                avail_h -= float(v) / 12700.0
        if avail_w <= 4 or avail_h <= 4:
            return None
        paragraphs = []
        for p in tf.paragraphs:
            txt = "".join(r.text for r in p.runs)
            if not txt:
                continue
            paragraphs.append((txt, int(getattr(p, "level", 0) or 0)))
        if not paragraphs:
            return None
        for pt in range(int(round(max_size)), int(floor) - 1, -1):
            try:
                font = ImageFont.truetype(font_path, pt * 10)
            except Exception:
                return None
            ascent, descent = font.getmetrics()
            line_h = (ascent + descent) / 10.0
            total_h = 0.0
            ok = True
            for txt, level in paragraphs:
                width = avail_w
                if role == "body":
                    width -= (0.45 + 0.30 * level) * 72.0
                if width <= 10:
                    ok = False
                    break
                lines = _wrap_tokens_pil(txt, font, width)
                total_h += max(1, len(lines)) * line_h
                if role == "body":
                    total_h += 3.0  # approximate paragraph spacing
            if ok and total_h <= avail_h * 0.97:
                return pt
        return int(floor)
    except Exception:
        return None


def _fit_placeholder(shape, role, slide, template_info):
    """Reduce only the point size when inherited text would overflow.

    Font family, colour, bold/italic and the theme are untouched.  The minimum
    sizes keep the result readable; if the text still does not fit at the floor,
    the later render audit reports it rather than hiding the problem.
    """
    try:
        if not shape.has_text_frame or not shape.text.strip():
            return None
        text = shape.text
        tf = shape.text_frame
        max_size = _effective_font_size(shape, slide, template_info, role)
        if max_size <= 0:
            return None
        if role == "title":
            floor = 24.0
            family = ((template_info or {}).get("theme") or {}).get("major_font") or "Cambria"
        elif role == "subtitle":
            floor = 12.0
            family = ((template_info or {}).get("theme") or {}).get("minor_font") or "Calibri"
        elif role == "figure_caption":
            floor = 11.0
            family = ((template_info or {}).get("theme") or {}).get("minor_font") or "Calibri"
        elif role.startswith("custom:"):
            floor = 12.0
            family = ((template_info or {}).get("theme") or {}).get("minor_font") or "Calibri"
        else:
            floor = 14.0
            family = ((template_info or {}).get("theme") or {}).get("minor_font") or "Calibri"
        cjk = is_cjk(text)
        if cjk:
            family = ((template_info or {}).get("theme") or {}).get("ea_font") or family
            if not re.search(r"yahei|simsun|simhei|cjk|sourcehan|noto|wenquanyi|song|hei|pingfang|hiragino|kaiti|fangsong", family, re.I):
                family = "Microsoft YaHei" if os.name == "nt" else "Noto Sans CJK SC"
        ffile = _find_font_file(family, False, cjk)
        best = None
        if ffile:
            best = _pil_fit_size(tf, shape, role, max_size, floor, ffile)
        if best is None:
            try:
                best = int(tf._best_fit_font_size(family, int(round(max_size)), False, False, ffile))
            except Exception:
                return None
        if best >= int(round(max_size)):
            return None
        best = max(int(floor), int(best))
        for p in tf.paragraphs:
            for run in p.runs:
                run.font.size = Pt(best)
        return {
            "shape": getattr(shape, "name", ""),
            "role": role,
            "from_pt": round(max_size, 1),
            "to_pt": best,
            "floor_pt": floor,
            "font_family": family,
            "font_file": Path(ffile).name if ffile else None,
            "limited": best <= floor and best < int(round(max_size)),
        }
    except Exception:
        return None


# ---------------------------------------------------------------------------
# plan normalisation
# ---------------------------------------------------------------------------

def _norm_bullets(raw):
    out = []
    if isinstance(raw, str):
        for line in raw.splitlines():
            if line.strip():
                out.append({"text": line.strip(), "level": 0, "evidence": ""})
        return out
    if not isinstance(raw, list):
        return out
    for item in raw:
        if isinstance(item, str):
            if item.strip():
                out.append({"text": item.strip(), "level": 0, "evidence": ""})
        elif isinstance(item, dict):
            text = norm_space(item.get("text", item.get("bullet", "")))
            if not text:
                continue
            try:
                level = int(item.get("level", 0) or 0)
            except Exception:
                level = 0
            out.append({
                "text": text,
                "level": max(0, min(level, 4)),
                "evidence": norm_space(item.get("evidence", "")),
            })
    return out


def _normalize_slide(raw, index, work, issues, input_dir=None):
    if not isinstance(raw, dict):
        raw = {"title": str(raw)}
    sid = norm_space(raw.get("id", "s%d" % index)) or ("s%d" % index)
    title = norm_space(raw.get("title", ""))
    if not title:
        title = "Untitled slide %d" % index
        issues.append(make_issue("missing_title", "warning", "Slide %d has no title; a neutral title was used." % index, index))
    kind = norm_space(raw.get("kind", "")).lower()
    if not kind:
        if index == 1:
            kind = "title"
        elif raw.get("figure"):
            kind = "result"
        elif raw.get("table"):
            kind = "table"
        else:
            kind = "content"
    claim = norm_space(raw.get("claim", ""))
    if not claim:
        claim = title
        issues.append(make_issue("missing_claim", "warning", "Slide %d has no claim; the title was used as the claim." % index, index))
    bullets = _norm_bullets(raw.get("bullets"))
    # accept the common aliases body/points
    if not bullets:
        bullets = _norm_bullets(raw.get("body", raw.get("points", [])))
    figure = raw.get("figure") if isinstance(raw.get("figure"), dict) else None
    table = raw.get("table") if isinstance(raw.get("table"), dict) else None
    source = norm_space(raw.get("source", ""))
    if not source:
        derived = []
        for b in bullets:
            if b.get("evidence"):
                derived.append(b["evidence"])
        if figure and figure.get("source"):
            derived.append(norm_space(figure["source"]))
        if table and table.get("source"):
            derived.append(norm_space(table["source"]))
        source = "; ".join(dict.fromkeys(derived))
        if source:
            issues.append(make_issue("source_derived", "info", "Slide %d source was derived from bullet/figure evidence." % index, index))
        else:
            issues.append(make_issue("missing_source", "warning", "Slide %d has no source locator; the visible source line is empty." % index, index))
    notes = str(raw.get("notes", "") or "").strip()
    if not notes:
        notes = "State the page claim, point to the evidence, then bridge to the next slide."
        issues.append(make_issue("missing_notes", "warning", "Slide %d has no speaker notes; a generic note was inserted." % index, index))
    if figure:
        f = dict(figure)
        f["path"] = norm_space(f.get("path", ""))
        f["caption"] = norm_space(f.get("caption", ""))
        f["source"] = norm_space(f.get("source", ""))
        f["label"] = norm_space(f.get("label", ""))
        f["type"] = norm_space(f.get("type", f.get("kind", ""))).lower()
        f["provenance"] = norm_space(f.get("provenance", "")).lower()
        figure = f
    if table:
        t = dict(table)
        t["caption"] = norm_space(t.get("caption", ""))
        t["source"] = norm_space(t.get("source", ""))
        t["label"] = norm_space(t.get("label", ""))
        headers = [norm_space(h) for h in (t.get("headers") or [])]
        rows = []
        for row in (t.get("rows") or []):
            if isinstance(row, dict):
                row = list(row.values())
            if isinstance(row, (list, tuple)):
                rows.append([norm_space(c) for c in row])
        if headers and rows:
            width = max([len(headers)] + [len(r) for r in rows])
            headers = headers + [""] * (width - len(headers))
            rows = [r + [""] * (width - len(r)) for r in rows]
        t["headers"] = headers
        t["rows"] = rows
        table = t
    chart_raw = raw.get("chart")
    chart = None
    if isinstance(chart_raw, dict):
        chart = normalize_chart_spec(chart_raw, work=work, input_dir=input_dir, issues=issues, slide=index)
    layout = raw.get("layout")
    if isinstance(layout, (int, float)):
        layout = int(layout)
    elif layout is not None:
        layout = norm_space(layout)
    placeholders = raw.get("placeholders") if isinstance(raw.get("placeholders"), dict) else {}
    return {
        "id": sid,
        "kind": kind,
        "layout": layout,
        "title": title,
        "subtitle": norm_space(raw.get("subtitle", "")),
        "claim": claim,
        "bullets": bullets,
        "figure": figure,
        "table": table,
        "chart": chart,
        "source": source,
        "notes": notes,
        "placeholders": placeholders,
        "evidence": raw.get("evidence") if isinstance(raw.get("evidence"), list) else [],
        "font_sizes": raw.get("font_sizes") if isinstance(raw.get("font_sizes"), dict) else {},
    }


def normalize_plan(plan, work, prepared=None, issues=None):
    issues = issues if issues is not None else []
    prepared = prepared or {}
    if not isinstance(plan, dict):
        raise ValueError("plan must be a JSON object")
    meta_in = plan.get("meta") if isinstance(plan.get("meta"), dict) else {}
    meta = {
        "title": norm_space(meta_in.get("title", "")),
        "subtitle": norm_space(meta_in.get("subtitle", "")),
        "audience": meta_in.get("audience") or (prepared.get("constraints") or {}).get("audience") or "",
        "duration_min": meta_in.get("duration_min") or (prepared.get("constraints") or {}).get("duration_min"),
        "language": meta_in.get("language") or (prepared.get("constraints") or {}).get("language") or "",
        "slide_count": meta_in.get("slide_count") or (prepared.get("constraints") or {}).get("slide_count"),
        "case_id": meta_in.get("case_id") or prepared.get("case_id") or "unspecified",
        "template": meta_in.get("template") or (prepared.get("template") or {}).get("path") or "",
        "paper": meta_in.get("paper") or (prepared.get("paper") or {}).get("path") or "",
        "output_filename": meta_in.get("output_filename") or meta_in.get("deck_filename") or "",
        "keep_template_slides": bool(meta_in.get("keep_template_slides", False)),
        "uncertainty": meta_in.get("uncertainty") if isinstance(meta_in.get("uncertainty"), list) else [],
        "limitations": meta_in.get("limitations") if isinstance(meta_in.get("limitations"), list) else [],
    }
    if not meta["language"]:
        extract = load_json(Path(work) / "extract.json", {}) or {}
        meta["language"] = extract.get("language") or "en"
    raw_slides = plan.get("slides")
    if not isinstance(raw_slides, list) or not raw_slides:
        raise ValueError("plan.slides must be a non-empty list")
    slides = []
    for i, raw in enumerate(raw_slides, 1):
        slides.append(_normalize_slide(raw, i, work, issues, input_dir=(prepared or {}).get("input_dir")))
    meta["title"] = meta["title"] or ((load_json(Path(work) / "extract.json", {}) or {}).get("title") or "Academic presentation")
    return {"schema": SCHEMA_PLAN, "meta": meta, "slides": slides}


def _resolve_figure(plan, slide, work, input_dir=None):
    fig = slide.get("figure")
    if not fig or not fig.get("path"):
        return None
    value = fig["path"]
    bases = [work, Path(work) / "figures", Path(plan).parent if plan else None, Path(work).parent]
    if input_dir:
        bases.append(Path(input_dir))
    p = resolve_path(value, bases)
    if p is None:
        return None
    return p


def _extract_figure_meta(extract, label):
    if not isinstance(extract, dict):
        return None
    norm = norm_match(label)
    for f in extract.get("figures", []):
        if norm and norm_match(f.get("label", "")) == norm:
            return f
    return None


def _figure_caption(slide, extract, meta):
    fig = slide.get("figure") or {}
    label = fig.get("label", "")
    ex = _extract_figure_meta(extract, label)
    caption = fig.get("caption") or (ex or {}).get("caption") or label
    caption = norm_space(caption)
    additions = []
    ftype = (fig.get("type") or "").lower()
    if ex and ex.get("schematic") and ftype not in ("schematic", "diagram", "conceptual", "workflow"):
        # The caption itself identifies this as a schematic, workflow or block
        # diagram; never let an explicit "data" label override that signal.
        ftype = "schematic"
    if ftype in ("schematic", "diagram", "conceptual", "workflow"):
        if not re.search(r"schematic|示意|conceptual|workflow", caption, re.I):
            additions.append("示意图（非数据）" if str(meta.get("language", "")).startswith("zh") else "Schematic (not data)")
    prov = (fig.get("provenance") or "").lower()
    if not prov and ex:
        prov = (ex.get("provenance_hint") or "").lower()
    if prov == "cited":
        if not re.search(r"cited|adapted|reproduced|引自|转引", caption, re.I):
            additions.append("引自其他研究" if str(meta.get("language", "")).startswith("zh") else "Cited from another study")
    if label and norm_match(label) not in norm_match(caption):
        additions.insert(0, label)
    if additions:
        caption = " | ".join(additions) + " | " + caption
    return caption


# ---------------------------------------------------------------------------
# template acquisition and layout choice
# ---------------------------------------------------------------------------

def _scale_shapes(shapes, factor):
    for shape in shapes:
        # Layout placeholders without an explicit xfrm inherit geometry from the
        # master.  Writing back inherited values would double-scale and zero y/h.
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


def _fallback_presentation():
    prs = Presentation()
    old_w = prs.slide_width
    new_w = int(13.333 * _INCH)
    if old_w and abs(new_w - old_w) > 1000:
        factor = new_w / float(old_w)
        for master in prs.slide_masters:
            _scale_shapes(master.shapes, factor)
            for layout in master.slide_layouts:
                _scale_shapes(layout.shapes, factor)
        prs.slide_width = new_w
    return prs


def _layout_records(prs):
    out = []
    for mi, master in enumerate(prs.slide_masters):
        for li, layout in enumerate(master.slide_layouts):
            out.append({"master_index": mi, "local_index": li, "layout": layout, "name": layout.name})
    return out


def _layout_types(layout):
    return [_ph_kind(ph) for ph in layout.placeholders]


def _normalized_name(s):
    return re.sub(r"[^a-z0-9\u3400-\u9fff]+", "", str(s or "").lower())


def _resolve_layout(prs, requested, kind, figure, table, bullets=None):
    records = _layout_records(prs)
    if requested is not None:
        if isinstance(requested, int):
            all_layouts = [(mi, layout) for mi, master in enumerate(prs.slide_masters) for layout in master.slide_layouts]
            if 0 <= requested < len(all_layouts):
                mi, layout = all_layouts[requested]
                return {"master_index": mi, "local_index": 0, "layout": layout, "name": layout.name, "requested": requested}
        else:
            want = _normalized_name(requested)
            for rec in records:
                if _normalized_name(rec["name"]) == want:
                    return rec
            for rec in records:
                if want and want in _normalized_name(rec["name"]):
                    return rec
    want_kinds = []
    if kind in ("title", "cover", "closing"):
        want_kinds = ["title"]
    elif kind in ("section", "divider"):
        want_kinds = ["section"]
    elif table:
        want_kinds = ["two_content", "content"] if bullets else ["content", "two_content"]
    elif figure:
        # figure-only prefers a real picture placeholder; figure + bullets prefers two content
        want_kinds = ["two_content", "content", "figure_caption"] if bullets else ["figure_caption", "content", "two_content"]
    if kind in ("content", "question", "method", "limitation", "conclusion", "references", "agenda", "other", ""):
        want_kinds = ["content", "two_content"]
    if not want_kinds:
        want_kinds = ["content", "two_content", "title_only"]
    # kind signature helpers
    for wk in want_kinds:
        for rec in records:
            layout = rec["layout"]
            types = set(_layout_types(layout))
            name = rec["name"].lower()
            if wk == "title":
                if "CENTER_TITLE" in types and "SUBTITLE" in types:
                    return rec
            elif wk == "section":
                if "section" in name or "章节" in name:
                    return rec
            elif wk == "figure_caption":
                if "PICTURE" in types and "BODY" in types:
                    return rec
            elif wk == "two_content":
                if ("TITLE" in types or "CENTER_TITLE" in types) and len(types & {"BODY", "OBJECT"}) >= 2:
                    return rec
            elif wk in ("title_only", "content", "two_content"):
                has_title = bool(types & {"TITLE", "CENTER_TITLE"})
                n_content = len(types & {"BODY", "OBJECT"})
                if wk == "content" and has_title and n_content >= 1:
                    return rec
                if wk == "title_only" and has_title and n_content == 0:
                    return rec
                if wk == "two_content" and has_title and n_content >= 2:
                    return rec
    # last resort: any layout with a title placeholder, else first layout
    for rec in records:
        if set(_layout_types(rec["layout"])) & {"TITLE", "CENTER_TITLE"}:
            return rec
    return records[0] if records else None


# ---------------------------------------------------------------------------
# content insertion helpers
# ---------------------------------------------------------------------------

def _clear_text_frame(tf):
    tf.clear()
    # keep one empty paragraph; clear() guarantees it


def _set_paragraphs(tf, items, bullets=True):
    """Write paragraphs into an existing text frame without touching fonts.

    items may be strings or dicts with text/level/evidence.
    """
    _clear_text_frame(tf)
    first = True
    for item in items:
        if isinstance(item, str):
            text, level = item, 0
        else:
            text, level = str(item.get("text", "")), int(item.get("level", 0) or 0)
        if not text:
            continue
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.text = text
        if bullets:
            try:
                p.level = max(0, min(level, 4))
            except Exception:
                pass
    if first:
        # empty text frame: leave the inherited empty paragraph
        pass


def _set_plain_text(tf, text):
    _set_paragraphs(tf, [line for line in str(text or "").splitlines() if line.strip()], bullets=False)


def _set_shape_text_only(shape, text):
    """Set text via paragraph/run text to avoid collapsing inherited formatting."""
    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = str(text or "")


_PROMPT_TEXT_RE = re.compile(
    r"(?i)(click to (?:add|edit|insert)|单击此处|点击此处|单击以|添加文本|编辑母版|"
    r"type (?:text|a title)|text placeholder|‹#›)")


def _is_prompt_text(text):
    return bool(_PROMPT_TEXT_RE.search(str(text or "")))


def _placeholder_has_payload(ph):
    """True when a placeholder already holds a picture, chart or table."""
    try:
        xml = ph._element
        if xml.findall(".//" + qn("a:blip")):
            return True
        if getattr(ph, "has_chart", False) or getattr(ph, "has_table", False):
            return True
        if xml.findall(".//" + qn("a:tbl")) or xml.findall(".//" + qn("c:chart")):
            return True
    except Exception:
        pass
    return False


def _apply_plan_font_sizes(slide_obj, filled_placeholders, font_sizes):
    """Write the explicit sizes chosen by the measured fit step."""
    if not font_sizes:
        return 0
    applied = 0
    for item in filled_placeholders or []:
        idx = item.get("idx")
        role = item.get("role") or ""
        if idx is None:
            continue
        key = role
        pt = font_sizes.get(key)
        if pt is None and role.startswith("custom:"):
            pt = font_sizes.get("body")
        if pt is None:
            continue
        target = None
        try:
            for ph in slide_obj.placeholders:
                if int(ph.placeholder_format.idx) == int(idx):
                    target = ph
                    break
        except Exception:
            target = None
        if target is None or not getattr(target, "has_text_frame", False):
            continue
        for p in target.text_frame.paragraphs:
            for r in p.runs:
                if (r.text or "").strip():
                    try:
                        r.font.size = Pt(float(pt))
                        applied += 1
                    except Exception:
                        pass
    return applied


def _source_prefix(meta):
    return "来源：" if str(meta.get("language", "")).startswith("zh") else "Source: "


def _format_source(source, meta):
    s = norm_space(source)
    if not s:
        return ""
    if re.match(r"^(source|sources|来源|资料来源|数据来源|图源)\s*[:：]", s, re.I):
        return s
    return _source_prefix(meta) + s


def _footer_boundary(layout):
    ys = []
    for ph in layout.placeholders:
        t = _ph_kind(ph)
        if t in ("FOOTER", "SLIDE_NUMBER", "DATE") and ph.top is not None:
            ys.append(float(ph.top) / _INCH)
    for shape in layout.shapes:
        try:
            if shape.is_placeholder:
                continue
            if shape.has_text_frame and shape.text.strip() and shape.top is not None and float(shape.top) / _INCH > 0.86 * 7.5:
                ys.append(float(shape.top) / _INCH)
        except Exception:
            pass
    return min(ys) if ys else None


def _add_source_line(slide, source, meta, template_info):
    text = _format_source(source, meta)
    if not text:
        return None
    sw = float(slide.part.package.presentation_part.presentation.slide_width) / _INCH
    sh = float(slide.part.package.presentation_part.presentation.slide_height) / _INCH
    layout = slide.slide_layout
    footer_y = None
    for ph in layout.placeholders:
        if _ph_kind(ph) in ("FOOTER", "SLIDE_NUMBER", "DATE") and ph.top is not None:
            footer_y = min(footer_y or 999, float(ph.top) / _INCH)
    # ignore invisible placeholder footers; only reserve space for real static art
    bottom_static = []
    for shape in layout.shapes:
        try:
            if shape.is_placeholder or shape.top is None:
                continue
            if float(shape.top) / _INCH > sh - 0.7 and shape.width is not None:
                bottom_static.append(float(shape.top) / _INCH)
        except Exception:
            pass
    # Existing footer-like text on the slide itself (for example in a starting
    # deck) also needs to stay uncovered.
    try:
        for shape in slide.shapes:
            if shape.is_placeholder or shape.top is None or not getattr(shape, "has_text_frame", False):
                continue
            txt = shape.text.strip()
            name = (getattr(shape, "name", "") or "").lower()
            footerish = any(k in name for k in ("footer", "slide number", "slidenum", "date")) or bool(re.fullmatch(r"[\d\s/.-]+", txt))
            if footerish and float(shape.top) / _INCH > sh - 0.7:
                bottom_static.append(float(shape.top) / _INCH)
    except Exception:
        pass
    reserve = min(bottom_static) if bottom_static else None
    height = 0.24
    y = sh - 0.34
    if reserve is not None:
        y = min(y, reserve - height - 0.04)
    y = max(0.4, y)
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(y), Inches(max(1.0, sw - 1.0)), Inches(height))
    tb.name = "SourceLocator"
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.BOTTOM
    p = tf.paragraphs[0]
    p.text = text
    minor = ((template_info or {}).get("theme") or {}).get("minor_font") or ((template_info or {}).get("theme") or {}).get("major_font")
    for run in p.runs:
        run.font.size = Pt(8.5)
        run.font.color.rgb = _source_text(slide, template_info)
        if minor:
            try:
                run.font.name = minor
            except Exception:
                pass
    return tb


def _add_textbox(slide, text, box, font_pt, color, name="TextBox", bold=False):
    x, y, w, h = box
    if w <= 0.05 or h <= 0.05:
        return None
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP
    lines = [line.strip() for line in str(text or "").splitlines() if line.strip()]
    if not lines:
        return tb
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        for run in p.runs:
            run.font.size = Pt(font_pt)
            run.font.color.rgb = color
            if bold:
                run.font.bold = True
    return tb


def _image_size(path):
    try:
        from PIL import Image  # type: ignore
        with Image.open(str(path)) as im:
            w, h = im.size
            return int(w), int(h)
    except Exception:
        return None


def _target_for_new_picture(slide, body_phs, used_body, bullets, table):
    """Return (rect, removed_placeholder) for a non-placeholder picture"""
    # prefer an unused content placeholder
    remaining = [ph for ph in body_phs if ph not in used_body]
    if remaining:
        ph = remaining[-1]
        rect = _layout_geom(slide, ph)
        if rect:
            _remove_shape(ph)
            return rect, ph
    # otherwise use the content area below the title
    title = slide.shapes.title
    top = 1.7
    if title is not None:
        b = _shape_bbox(title)
        if b:
            top = b[1] + b[3] + 0.15
    sw = float(slide.part.package.presentation_part.presentation.slide_width) / _INCH
    sh = float(slide.part.package.presentation_part.presentation.slide_height) / _INCH
    return (0.6, top, sw - 1.2, max(1.5, sh - top - 0.7)), None


def _add_picture_fitted(slide, path, rect, caption, meta, color, caption_height=0.36, use_caption_textbox=True):
    x, y, w, h = rect
    cap_h = caption_height if caption else 0.0
    gap = 0.06 if caption else 0.0
    avail_h = h - cap_h - gap
    native = _image_size(path)
    if not native or avail_h <= 0.2:
        return None, None
    iw, ih = native
    scale = min((w - 0.02) / iw, avail_h / ih)
    if scale <= 0:
        return None, None
    dw, dh = iw * scale, ih * scale
    block_h = dh + gap + cap_h
    block_top = y + max(0.0, (h - block_h) / 2.0)
    dx = x + (w - dw) / 2.0
    dy = block_top
    pic = slide.shapes.add_picture(str(path), Inches(dx), Inches(dy), Inches(dw), Inches(dh))
    try:
        pic.crop_left = 0
        pic.crop_right = 0
        pic.crop_top = 0
        pic.crop_bottom = 0
    except Exception:
        pass
    try:
        pic._element.nvPicPr.cNvPr.set("descr", caption[:900])
    except Exception:
        pass
    cap_shape = None
    if caption and use_caption_textbox:
        cap_shape = _add_textbox(slide, caption, (x, dy + dh + gap, w, cap_h), 9.5, color, name="FigureCaption")
    return pic, cap_shape


def _text_weight(text):
    s = str(text or "")
    cjk = len(re.findall(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]", s))
    return cjk * 2.0 + (len(s) - cjk) * 1.0


def _table_column_widths(all_rows, total_w, min_w=0.55):
    """Column widths proportional to cell content, with a small minimum."""
    ncols = len(all_rows[0]) if all_rows else 0
    if not ncols:
        return []
    weights = []
    for ci in range(ncols):
        maxw = 0.0
        for row in all_rows:
            maxw = max(maxw, _text_weight(row[ci] if ci < len(row) else ""))
        weights.append(max(4.0, maxw + 2.0))
    widths = [total_w * wt / sum(weights) for wt in weights]
    floor = min(float(min_w), total_w / float(ncols) * 0.9)
    for _ in range(ncols):
        small = [i for i, w in enumerate(widths) if w < floor]
        if not small:
            break
        deficit = sum(floor - widths[i] for i in small)
        donors = [i for i in range(ncols) if i not in small and widths[i] > floor]
        if not donors:
            break
        pool = sum(widths[i] for i in donors)
        for i in small:
            widths[i] = floor
        for i in donors:
            widths[i] -= deficit * widths[i] / pool
    scale = total_w / sum(widths) if sum(widths) else 1.0
    return [w * scale for w in widths]


def _cell_lines(text, width_in, pt, font):
    text = str(text or "")
    if not text.strip():
        return 1
    try:
        lines = _wrap_tokens_pil(text, font, max(12.0, (width_in - 0.10) * 72.0))
        return max(1, len(lines))
    except Exception:
        cjk = len(re.findall(r"[\u3400-\u9fff]", text))
        latin = len(text) - cjk
        char_w = (cjk * 1.0 + latin * 0.54) * pt / 72.0
        return max(1, int(math.ceil(char_w / max(0.3, width_in - 0.10))))


def _add_table_fitted(slide, table_data, rect, caption, color, meta, template_info=None):
    headers = table_data.get("headers") or []
    rows = table_data.get("rows") or []
    if not headers or not rows:
        return None, None
    x, y, w, h = rect
    cap_h = 0.38 if caption else 0.0
    gap = 0.06 if caption else 0.0
    avail_h = max(0.8, h - cap_h - gap)
    all_rows = [headers] + rows
    nrows, ncols = len(all_rows), len(headers)
    col_widths = _table_column_widths(all_rows, w)
    # Font file for real wrapping measurements (minor theme font).
    theme = (template_info or {}).get("theme") or {}
    minor = theme.get("minor_font") or "Calibri"
    all_text = " ".join(str(c) for row in all_rows for c in row)
    font_file = None
    try:
        font_file = _find_font_file(minor, False, is_cjk(all_text))
    except Exception:
        font_file = None
    chosen = 9
    chosen_heights = None
    for pt in (14, 13, 12, 11, 10, 9):
        font = None
        if font_file:
            try:
                from PIL import ImageFont  # type: ignore
                font = ImageFont.truetype(str(font_file), pt * 10)
            except Exception:
                font = None
        heights = []
        total = 0.0
        for row in all_rows:
            max_lines = 1
            for ci in range(ncols):
                cell = row[ci] if ci < len(row) else ""
                if font is not None:
                    lines = _cell_lines(cell, col_widths[ci], pt, font)
                else:
                    cjk = len(re.findall(r"[\u3400-\u9fff]", str(cell or "")))
                    latin = len(str(cell or "")) - cjk
                    char_w = (cjk * 1.0 + latin * 0.54) * pt / 72.0
                    lines = max(1, int(math.ceil(char_w / max(0.3, col_widths[ci] - 0.10))))
                max_lines = max(max_lines, lines)
            row_h = max(0.28, (max_lines * pt * 1.22 + 5.0) / 72.0)
            heights.append(row_h)
            total += row_h
        chosen = pt
        chosen_heights = heights
        if total <= avail_h:
            break
    if chosen_heights and sum(chosen_heights) > avail_h and avail_h > 0:
        factor = avail_h / sum(chosen_heights)
        chosen_heights = [max(0.18, v * factor) for v in chosen_heights]
    table_h = min(avail_h, sum(chosen_heights)) if chosen_heights else avail_h
    # Top-aligned under the title: a small table does not float in the middle
    # of the content area with a large empty band above it.
    table_y = y + 0.04
    table_shape = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(table_y),
                                         Inches(w), Inches(max(0.5, table_h)))
    table = table_shape.table
    try:
        table.first_row = True
    except Exception:
        pass
    for ci in range(ncols):
        table.columns[ci].width = Inches(col_widths[ci])
    for ri in range(nrows):
        if ri < len(chosen_heights):
            table.rows[ri].height = Inches(max(0.2, chosen_heights[ri]))
        for ci in range(ncols):
            cell = table.cell(ri, ci)
            try:
                cell.margin_left = Inches(0.06)
                cell.margin_right = Inches(0.06)
                cell.margin_top = Inches(0.03)
                cell.margin_bottom = Inches(0.03)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            except Exception:
                pass
            text = all_rows[ri][ci] if ci < len(all_rows[ri]) else ""
            tf = cell.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            p.text = str(text or "")
            for run in p.runs:
                run.font.size = Pt(chosen)
                if ri == 0:
                    run.font.bold = True
    try:
        table_shape.name = "Table"
    except Exception:
        pass
    cap_shape = None
    if caption:
        cap_shape = _add_textbox(slide, caption, (x, table_y + table_h + gap, w, cap_h), 9.5, color,
                                 name="TableCaption")
    return table_shape, cap_shape


def _select_layout_for_slide(prs, slide, figure):
    requested = slide.get("layout")
    bullets = slide.get("bullets")
    if requested is not None:
        rec = _resolve_layout(prs, requested, slide["kind"], figure, slide.get("table"), bullets)
        if rec is not None:
            return rec, True
    rec = _resolve_layout(prs, None, slide["kind"], figure, slide.get("table"), bullets)
    return rec, False


# ---------------------------------------------------------------------------
# main build
# ---------------------------------------------------------------------------

def _resolve_template(plan_path, plan_data, work, explicit=None):
    candidates = []
    if explicit:
        candidates.append(Path(explicit))
    meta = plan_data.get("meta") if isinstance(plan_data, dict) else {}
    if isinstance(meta, dict) and meta.get("template"):
        candidates.append(Path(meta["template"]))
    prepared = load_json(Path(work) / "prepared.json", {}) or {}
    if (prepared.get("template") or {}).get("path"):
        candidates.append(Path(prepared["template"]["path"]))
    inputs = load_json(Path(work) / "inputs.json", {}) or {}
    if inputs.get("template"):
        candidates.append(Path(inputs["template"]))
    bases = [Path(plan_path).parent if plan_path else None, work, Path(work).parent]
    for cand in candidates:
        if not cand:
            continue
        p = cand if cand.is_absolute() else resolve_path(str(cand), bases)
        if p and Path(p).exists():
            return Path(p), "explicit" if explicit and p == Path(explicit) else "prepared"
    return None, "none"


def _clear_existing_slides(prs):
    removed = []
    try:
        xml_slides = prs.slides._sldIdLst
        for sld in list(xml_slides):
            rid = sld.get(qn("r:id"))
            removed.append(str(rid))
            try:
                prs.part.drop_rel(rid)
            except Exception:
                pass
            xml_slides.remove(sld)
    except Exception:
        pass
    return len(removed)


def _set_slide_notes(slide, notes):
    try:
        tf = slide.notes_slide.notes_text_frame
        tf.clear()
        lines = [line.rstrip() for line in str(notes or "").splitlines()]
        first = True
        for line in lines:
            if not line.strip():
                continue
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.text = line
    except Exception:
        pass


def _notes_text(slide, meta):
    notes = slide["notes"].strip()
    if slide["source"] and slide["source"] not in notes:
        notes += "\n\n" + ("证据定位：" if str(meta.get("language", "")).startswith("zh") else "Evidence: ") + slide["source"]
    return notes


def _collect_template_static_text(layout):
    out = []
    for source in (layout, layout.slide_master):
        try:
            for shape in source.shapes:
                if getattr(shape, "is_placeholder", False):
                    continue
                if shape.has_text_frame and shape.text.strip():
                    b = _shape_bbox(shape)
                    out.append({"text": shape.text, "bbox": b})
        except Exception:
            pass
    return out


def build_deck(plan_path, work, out_dir, template_path=None, keep_existing=False):
    out_dir = ensure_dir(out_dir)
    work = Path(work)
    issues = []
    plan_raw = load_json(plan_path)
    if plan_raw is None:
        raise ValueError("plan JSON could not be read: %s" % plan_path)
    prepared = load_json(work / "prepared.json", {}) or {}
    extract = load_json(work / "extract.json", {}) or {}
    plan = normalize_plan(plan_raw, work, prepared, issues)
    if plan["meta"].get("keep_template_slides"):
        keep_existing = True
    if not HAS_PPTX:
        raise RuntimeError("python-pptx is required to build an editable .pptx (not available in this Python environment)")

    template_file, template_origin = _resolve_template(plan_path, plan_raw, work, template_path)
    template_info = load_json(work / "template.json", {}) or {}
    template_used = False
    template_fallback = False
    removed_slides = 0
    template_existing_count = 0
    if template_file is not None:
        try:
            prs = Presentation(str(template_file))
            template_used = True
            template_existing_count = len(prs.slides)
            if not keep_existing:
                removed_slides = _clear_existing_slides(prs)
            if not template_info or template_info.get("sha256") != sha256_file(template_file):
                try:
                    from paper_ingest import inspect_template
                    template_info = inspect_template(template_file)
                except Exception:
                    template_info = {}
        except Exception as exc:
            issues.append(make_issue("template_open_failed", "warning", "Template could not be opened; fallback template used: %s" % exc))
            prs = _fallback_presentation()
            template_fallback = True
            template_used = False
    else:
        prs = _fallback_presentation()
        template_fallback = True

    sw = float(prs.slide_width) / _INCH
    sh = float(prs.slide_height) / _INCH
    layouts = _layout_records(prs)
    if not layouts:
        raise RuntimeError("template has no slide layouts")

    build_slides = []
    for idx, slide in enumerate(plan["slides"], 1):
        figure_path = _resolve_figure(plan_path, slide, work, input_dir=(prepared or {}).get("input_dir"))
        figure = slide.get("figure")
        table = slide.get("table")
        if figure and figure.get("path") and figure_path is None:
            issues.append(make_issue("missing_figure", "warning", "Slide %d references a figure file that does not exist: %s" % (idx, figure.get("path")), idx))
        rec, explicit_ok = _select_layout_for_slide(prs, slide, figure)
        if rec is None:
            raise RuntimeError("template has no usable slide layout")
        if slide.get("layout") is not None and not explicit_ok:
            issues.append(make_issue("layout_not_found", "warning", "Requested layout %r was not found; using %r." % (slide.get("layout"), rec["name"]), idx))
        slide_obj = prs.slides.add_slide(rec["layout"])
        layout = rec["layout"]
        placeholders = list(slide_obj.placeholders)
        by_kind = {}
        for ph in placeholders:
            by_kind.setdefault(_ph_kind(ph), []).append(ph)
        title_ph = None
        try:
            title_ph = slide_obj.shapes.title
        except Exception:
            title_ph = None
        if title_ph is None:
            for ph in placeholders:
                if _ph_kind(ph) in ("TITLE", "CENTER_TITLE"):
                    title_ph = ph
                    break
        subtitle_phs = by_kind.get("SUBTITLE", []) + by_kind.get("VERTICAL_TITLE", [])
        content_phs = []
        for kind_name in ("BODY", "OBJECT", "VERTICAL_BODY"):
            content_phs.extend(by_kind.get(kind_name, []))
        # preserve presentation order as much as possible
        order = {id(x): i for i, x in enumerate(placeholders)}
        content_phs = sorted(dict((id(p), p) for p in content_phs).values(), key=lambda p: order.get(id(p), 999))
        pic_phs = by_kind.get("PICTURE", [])
        table_phs = by_kind.get("TABLE", [])
        used_body = []
        filled_placeholders = []

        # title
        if title_ph is not None:
            _set_shape_text_only(title_ph, slide["title"])
            filled_placeholders.append({"idx": title_ph.placeholder_format.idx, "role": "title", "text": slide["title"]})
        else:
            # template without a title placeholder: still produce readable content, and record the limitation
            tb = _add_textbox(slide_obj, slide["title"], (0.6, 0.35, sw - 1.2, 0.9), 28, LIGHT_TEXT if _is_dark_slide(slide_obj, template_info) else DARK_TEXT, name="TitleFallback", bold=True)
            issues.append(make_issue("no_title_placeholder", "warning", "Layout %r has no title placeholder; a text box was used for slide %d." % (rec["name"], idx), idx))

        # subtitle / title-slide body
        used_subtitle = False
        if slide["subtitle"] or (slide["kind"] in ("title", "cover", "closing") and slide["bullets"]):
            target = subtitle_phs[0] if subtitle_phs else (content_phs[0] if content_phs else None)
            if target is not None:
                if slide["bullets"] and slide["kind"] in ("title", "cover", "closing"):
                    _set_paragraphs(target.text_frame, slide["bullets"], bullets=False)
                else:
                    _set_plain_text(target.text_frame, slide["subtitle"])
                used_subtitle = True
                if target in content_phs:
                    used_body.append(target)
                filled_placeholders.append({"idx": target.placeholder_format.idx, "role": "subtitle", "text": slide["subtitle"]})
            elif slide["subtitle"] or slide["bullets"]:
                # no subtitle placeholder: add a small textbox below title
                tbox = _shape_bbox(title_ph) if title_ph is not None else None
                y = (tbox[1] + tbox[3] + 0.15) if tbox else 1.4
                txt = slide["subtitle"] if not slide["bullets"] else "\n".join(b["text"] for b in slide["bullets"])
                _add_textbox(slide_obj, txt, (0.7, y, sw - 1.4, 0.9), 18, LIGHT_TEXT if _is_dark_slide(slide_obj, template_info) else DARK_TEXT, name="SubtitleFallback")
                issues.append(make_issue("no_subtitle_placeholder", "warning", "Layout %r has no subtitle placeholder; a text box was used for slide %d." % (rec["name"], idx), idx))

        # determine content strategy
        has_fig = bool(figure and figure_path)
        has_table = bool(table and table.get("headers") and table.get("rows"))
        bullets = slide["bullets"]
        caption = _figure_caption(slide, extract, plan["meta"]) if figure else ""
        table_caption = ""
        if table:
            table_caption = table.get("caption") or table.get("label") or ""
            if table.get("label") and norm_match(table["label"]) not in norm_match(table_caption):
                table_caption = table["label"] + " | " + table_caption
        color = _source_text(slide_obj, template_info)
        figure_shape = None
        figure_caption_shape = None
        table_shape = None
        table_caption_shape = None
        table_columns = []

        # figure-only into a picture placeholder plus caption body, when available
        if has_fig and not bullets and not has_table and pic_phs:
            try:
                pic_ph = pic_phs[0]
                rect = _layout_geom(slide_obj, pic_ph) or _shape_bbox(pic_ph)
                pic = pic_ph.insert_picture(str(figure_path))
            except Exception as exc:
                issues.append(make_issue("picture_insert_failed", "warning", "Picture placeholder insert failed on slide %d: %s" % (idx, exc), idx))
                pic = None
                rect = None
            if pic is not None:
                # keep the placeholder geometry but remove any crop introduced by insert_picture
                # and fit the image inside it without distortion
                if rect:
                    x, y, w, h = rect
                    caption_in_placeholder = bool(caption and content_phs)
                    cap_h = 0.36 if (caption and not caption_in_placeholder) else 0.0
                    avail_h = h - cap_h - (0.06 if cap_h else 0.0)
                    native = _image_size(figure_path)
                    if native:
                        iw, ih = native
                        scale = min((w - 0.02) / iw, avail_h / ih)
                        dw, dh = iw * scale, ih * scale
                        pic.left = Inches(x + (w - dw) / 2.0)
                        pic.top = Inches(y + (avail_h - dh) / 2.0)
                        pic.width = Inches(dw)
                        pic.height = Inches(dh)
                    try:
                        pic.crop_left = 0
                        pic.crop_right = 0
                        pic.crop_top = 0
                        pic.crop_bottom = 0
                    except Exception:
                        pass
                    try:
                        pic._element.nvPicPr.cNvPr.set("descr", caption[:900])
                    except Exception:
                        pass
                figure_shape = pic
                if caption:
                    if content_phs:
                        # caption body placeholder is the natural caption slot
                        body = content_phs[0]
                        _set_plain_text(body.text_frame, caption)
                        used_body.append(body)
                        figure_caption_shape = body
                        filled_placeholders.append({"idx": body.placeholder_format.idx, "role": "figure_caption", "text": caption})
                    else:
                        b = _shape_bbox(pic) or (0.7, 1.5, sw - 1.4, 0.5)
                        figure_caption_shape = _add_textbox(slide_obj, caption, (0.7, b[1] + b[3] + 0.05, sw - 1.4, 0.4), 9.5, color, name="FigureCaption")

        # tables
        if has_table:
            # choose a target body placeholder; with two content placeholders and bullets,
            # the table gets the first content area and bullets go into the second
            target_ph = None
            rect = None
            if bullets and len(content_phs) >= 2:
                target_ph = content_phs[0]
                used_body.append(content_phs[1])
            elif bullets and len(content_phs) == 1:
                # One body placeholder must host both: keep it for the text and
                # split its lower part for the table instead of deleting it.
                body = content_phs[0]
                br = _layout_geom(slide_obj, body)
                if br:
                    x, y, w, h = br
                    text_h = max(0.8, h * 0.36)
                    body.left = Inches(x)
                    body.top = Inches(y)
                    body.width = Inches(w)
                    body.height = Inches(text_h)
                    rect = (x, y + text_h + 0.12, w, max(1.0, h - text_h - 0.12))
                used_body.append(body)
            elif content_phs:
                target_ph = content_phs[0]
                used_body.append(target_ph)
            if target_ph is not None:
                rect = _layout_geom(slide_obj, target_ph)
                _remove_shape(target_ph)
            if rect is None:
                rect, _ = _target_for_new_picture(slide_obj, [], [], bullets, True)
            if rect:
                ts, tcs = _add_table_fitted(slide_obj, table, rect, table_caption, color, plan["meta"],
                                            template_info=template_info)
                table_shape, table_caption_shape = ts, tcs
                try:
                    table_columns = [round(float(c.width) / _INCH, 3) for c in ts.table.columns]
                except Exception:
                    table_columns = []
            if bullets and len(content_phs) >= 2:
                body = content_phs[1]
                _set_paragraphs(body.text_frame, bullets, bullets=True)
                filled_placeholders.append({"idx": body.placeholder_format.idx, "role": "body", "text": " | ".join(b["text"] for b in bullets)})

        # bullets and figures for normal content layouts
        if bullets and not (has_table and len(content_phs) >= 2):
            if content_phs:
                body = content_phs[0]
                _set_paragraphs(body.text_frame, bullets, bullets=True)
                used_body.append(body)
                filled_placeholders.append({"idx": body.placeholder_format.idx, "role": "body", "text": " | ".join(b["text"] for b in bullets)})
            elif slide["kind"] not in ("title", "cover", "closing") or not used_subtitle:
                tbox = _shape_bbox(title_ph) if title_ph is not None else None
                y = (tbox[1] + tbox[3] + 0.15) if tbox else 1.5
                lines = [b["text"] for b in bullets]
                _add_textbox(slide_obj, "\n".join(("• " + x) for x in lines), (0.7, y, sw - 1.4, max(1.0, sh - y - 1.0)), 17, LIGHT_TEXT if _is_dark_slide(slide_obj, template_info) else DARK_TEXT, name="BodyFallback")
                issues.append(make_issue("no_body_placeholder", "warning", "Layout %r has no body placeholder; a text box was used for slide %d." % (rec["name"], idx), idx))

        # figure insertion outside the picture-placeholder path
        if has_fig and figure_shape is None:
            # if a picture placeholder exists, use it (for figure + bullets or explicit layouts)
            target_rect = None
            removed_ph = None
            if pic_phs:
                ph = pic_phs[0]
                target_rect = _layout_geom(slide_obj, ph) or _shape_bbox(ph)
                try:
                    pic = ph.insert_picture(str(figure_path))
                    # fit into the placeholder and then use it as the shape
                    x, y, w, h = target_rect
                    cap_h = 0.36 if caption else 0.0
                    avail_h = h - cap_h - (0.06 if caption else 0.0)
                    native = _image_size(figure_path)
                    if native:
                        iw, ih = native
                        scale = min((w - 0.02) / iw, avail_h / ih)
                        dw, dh = iw * scale, ih * scale
                        pic.left = Inches(x + (w - dw) / 2.0)
                        pic.top = Inches(y + (avail_h - dh) / 2.0)
                        pic.width = Inches(dw)
                        pic.height = Inches(dh)
                    try:
                        pic.crop_left = 0
                        pic.crop_right = 0
                        pic.crop_top = 0
                        pic.crop_bottom = 0
                    except Exception:
                        pass
                    figure_shape = pic
                    if caption:
                        b = _shape_bbox(pic) or target_rect
                        figure_caption_shape = _add_textbox(slide_obj, caption, (x, b[1] + b[3] + 0.04, w, 0.36), 9.5, color, name="FigureCaption")
                except Exception as exc:
                    issues.append(make_issue("picture_insert_failed", "warning", "Picture placeholder insert failed on slide %d: %s" % (idx, exc), idx))
                    figure_shape = None
            if figure_shape is None:
                # allocate the last unused content placeholder or the content region
                remaining = [ph for ph in content_phs if ph not in used_body]
                if remaining:
                    ph = remaining[-1]
                    target_rect = _layout_geom(slide_obj, ph)
                    _remove_shape(ph)
                elif bullets and content_phs:
                    # one body placeholder must host both: shrink it to the top 38% and use the rest for the image
                    body = content_phs[0]
                    rect = _layout_geom(slide_obj, body)
                    if rect:
                        x, y, w, h = rect
                        split_h = max(0.8, h * 0.38)
                        body.left = Inches(x)
                        body.top = Inches(y)
                        body.width = Inches(w)
                        body.height = Inches(split_h)
                        target_rect = (x, y + split_h + 0.12, w, max(1.2, h - split_h - 0.12))
                if target_rect is None:
                    target_rect, _ = _target_for_new_picture(slide_obj, content_phs, used_body, bullets, False)
                if target_rect:
                    cap_h = 0.36 if caption else 0.0
                    pic, cap_shape = _add_picture_fitted(slide_obj, figure_path, target_rect, caption, plan["meta"], color, caption_height=cap_h, use_caption_textbox=True)
                    figure_shape, figure_caption_shape = pic, cap_shape
                    if pic is None:
                        issues.append(make_issue("figure_too_small", "warning", "Slide %d figure area is too small to fit the image." % idx, idx))

        # native chart: values already normalized and bound to a source
        chart = slide.get("chart")
        chart_shape = None
        chart_caption_shape = None
        chart_caption = ""
        if chart:
            chart_caption = chart_caption_text(chart)
            cap_h = 0.30 if chart_caption else 0.0
            chart_rect = None
            raw_rect = chart.get("rect")
            if isinstance(raw_rect, (list, tuple)) and len(raw_rect) == 4:
                try:
                    rx, ry, rw, rh = [float(v) for v in raw_rect]
                    chart_rect = (rx, ry, max(1.0, rw), max(0.8, rh - cap_h))
                except Exception:
                    chart_rect = None
            if chart_rect is None:
                remaining = [ph for ph in content_phs if ph not in used_body]
                if remaining:
                    target_ph = remaining[0]
                    chart_rect = _layout_geom(slide_obj, target_ph)
                    _remove_shape(target_ph)
                elif bullets and len(content_phs) == 1 and not has_fig and not has_table:
                    body = content_phs[0]
                    br = _layout_geom(slide_obj, body)
                    if br:
                        x, y, w, h = br
                        text_h = max(0.8, h * 0.36)
                        body.left = Inches(x)
                        body.top = Inches(y)
                        body.width = Inches(w)
                        body.height = Inches(text_h)
                        chart_rect = (x, y + text_h + 0.12, w, max(1.2, h - text_h - 0.12))
                        used_body.append(body)
                if chart_rect is None:
                    title_box = _shape_bbox(title_ph) if title_ph is not None else None
                    top = (title_box[1] + title_box[3] + 0.15) if title_box else 1.5
                    bottom = sh - 0.75
                    left = 0.6
                    width = sw - 1.2
                    if bullets and content_phs:
                        try:
                            br = _layout_geom(slide_obj, content_phs[0])
                        except Exception:
                            br = None
                        if br:
                            left = br[0] + br[2] / 2.0 + 0.15
                            width = max(1.5, br[2] / 2.0 - 0.15)
                            top = br[1]
                            bottom = br[1] + br[3]
                    chart_rect = (left, top, width, max(1.0, bottom - top))
            if chart_rect:
                cx, cy, cw, ch = chart_rect
                if cap_h:
                    ch = max(0.8, ch - cap_h - 0.04)
                try:
                    chart_shape = add_native_chart(slide_obj, chart, (cx, cy, cw, ch), template_info)
                    if chart_caption:
                        chart_caption_shape = _add_textbox(slide_obj, chart_caption, (cx, cy + ch + 0.03, cw, cap_h), 9.5, color, name="ChartCaption")
                except Exception as exc:
                    issues.append(make_issue("chart_insert_failed", "error", "Chart could not be inserted on slide %d: %s" % (idx, exc), idx))
                    chart_shape = None
            else:
                issues.append(make_issue("chart_area_unavailable", "error", "Slide %d has no usable area for its chart." % idx, idx))

        # custom placeholder fills (advanced template use)
        for key, value in (slide.get("placeholders") or {}).items():
            target = None
            try:
                k = int(key)
                for ph in slide_obj.placeholders:
                    if int(ph.placeholder_format.idx) == k:
                        target = ph
                        break
            except Exception:
                pass
            if target is None:
                want = _normalized_name(key)
                for ph in slide_obj.placeholders:
                    if want and (want in _normalized_name(ph.name) or want in _normalized_name(_ph_kind(ph))):
                        target = ph
                        break
            if target is None:
                issues.append(make_issue("placeholder_not_found", "warning", "Placeholder %r was not found on slide %d." % (key, idx), idx))
                continue
            if isinstance(value, list):
                is_text_kind = _ph_kind(target) in ("BODY", "OBJECT", "SUBTITLE", "VERTICAL_BODY")
                _set_paragraphs(target.text_frame, value, bullets=is_text_kind)
            else:
                _set_plain_text(target.text_frame, str(value))
            filled_placeholders.append({"idx": target.placeholder_format.idx, "role": "custom:" + str(key), "text": str(value)})

        # Remove template prompt text and empty placeholders so the rendered
        # page never shows "Click to add text" / "单击此处添加文本".
        removed_placeholders = []
        for ph in list(slide_obj.placeholders):
            try:
                txt = ph.text_frame.text.strip() if getattr(ph, "has_text_frame", False) else ""
                if txt and _is_prompt_text(txt):
                    ph.text_frame.clear()
                    txt = ""
                if not txt and not _placeholder_has_payload(ph):
                    removed_placeholders.append({
                        "idx": int(ph.placeholder_format.idx),
                        "type": _ph_kind(ph),
                        "name": ph.name,
                    })
                    _remove_shape(ph)
            except Exception:
                continue

        # Apply point sizes chosen by the measured fit step (size only; theme
        # font/colour stay inherited from the template).
        plan_font_sizes = slide.get("font_sizes") or {}
        _apply_plan_font_sizes(slide_obj, filled_placeholders, plan_font_sizes)

        # Added text boxes (captions, source line, fallbacks) inherit the
        # template's minor theme font when the writer did not set one.
        _minor = ((template_info or {}).get("theme") or {}).get("minor_font")
        if _minor:
            for _shape in slide_obj.shapes:
                try:
                    if _shape.is_placeholder or not getattr(_shape, "has_text_frame", False):
                        continue
                    for _p in _shape.text_frame.paragraphs:
                        for _r in _p.runs:
                            if _r.font.name is None:
                                _r.font.name = _minor
                except Exception:
                    pass

        # fit inherited text as a last, size-only step.  Template font family,
        # colour, theme and placeholder hierarchy stay untouched.
        role_by_idx = {}
        for item in filled_placeholders:
            try:
                role_by_idx[int(item.get("idx"))] = item.get("role", "body")
            except Exception:
                pass
        fit_adjustments = []
        for ph in slide_obj.placeholders:
            try:
                if not ph.has_text_frame or not ph.text.strip():
                    continue
                ph_idx = int(ph.placeholder_format.idx)
                role = role_by_idx.get(ph_idx)
                if role is None:
                    t = _ph_kind(ph)
                    role = "title" if t in ("TITLE", "CENTER_TITLE") else ("subtitle" if t == "SUBTITLE" else "body")
                adj = _fit_placeholder(ph, role, slide_obj, template_info)
                if adj:
                    fit_adjustments.append(adj)
            except Exception:
                pass

        # notes
        _set_slide_notes(slide_obj, _notes_text(slide, plan["meta"]))

        # source locator; always last so it sits above the bottom margin
        src_shape = _add_source_line(slide_obj, slide["source"], plan["meta"], template_info)

        # collect text targets for the independent render check
        targets = []
        role_for_shape = {}
        for item in filled_placeholders:
            role_for_shape[int(item["idx"])] = item.get("role", "placeholder")
        for shape in slide_obj.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            text = shape.text.strip()
            if not text:
                continue
            b = _shape_bbox(shape)
            if b is None:
                continue
            role = "text"
            if shape.is_placeholder:
                try:
                    role = role_for_shape.get(int(shape.placeholder_format.idx), "placeholder")
                except Exception:
                    role = "placeholder"
            if getattr(shape, "name", "") == "SourceLocator":
                role = "source_locator"
            elif getattr(shape, "name", "") in ("FigureCaption", "TableCaption", "ChartCaption"):
                role = "caption"
            elif getattr(shape, "name", "") in ("TitleFallback", "SubtitleFallback", "BodyFallback"):
                role = "fallback_text"
            targets.append({
                "role": role,
                "text": text,
                "bbox": _box_dict(b),
                "is_placeholder": bool(shape.is_placeholder),
                "shape_id": int(shape.shape_id) if getattr(shape, "shape_id", None) is not None else None,
                "name": getattr(shape, "name", ""),
            })
        if table_shape is not None:
            tb = _shape_bbox(table_shape)
            if tb:
                targets.append({
                    "role": "table",
                    "text": " ".join(" ".join(str(c) for c in row) for row in ([table.get("headers", [])] + list(table.get("rows", [])))) if table else "",
                    "bbox": _box_dict(tb),
                    "is_placeholder": False,
                    "shape_id": int(table_shape.shape_id) if getattr(table_shape, "shape_id", None) is not None else None,
                    "name": "Table",
                })
        if chart_shape is not None:
            cb = _shape_bbox(chart_shape)
            if cb:
                targets.append({
                    "role": "chart",
                    "text": "",
                    "bbox": _box_dict(cb),
                    "is_placeholder": False,
                    "shape_id": int(chart_shape.shape_id) if getattr(chart_shape, "shape_id", None) is not None else None,
                    "name": "Chart",
                })
        images = []
        for shape in slide_obj.shapes:
            if getattr(shape, "shape_type", None) is not None and (str(shape.shape_type).startswith("PICTURE") or hasattr(shape, "image")):
                try:
                    b = _shape_bbox(shape)
                    crop = {
                        "left": float(shape.crop_left), "right": float(shape.crop_right),
                        "top": float(shape.crop_top), "bottom": float(shape.crop_bottom),
                    }
                    native = None
                    try:
                        from PIL import Image  # type: ignore
                        with Image.open(shape.image.blob and __import__("io").BytesIO(shape.image.blob)) as im:
                            native = [int(im.size[0]), int(im.size[1])]
                    except Exception:
                        native = None
                    images.append({
                        "bbox": _box_dict(b),
                        "crop": crop,
                        "native_px": native,
                        "name": getattr(shape, "name", "Picture"),
                        "alt": "",
                    })
                except Exception:
                    pass

        # placeholder inventory before/after
        ph_inventory = []
        for ph in slide_obj.placeholders:
            try:
                ph_inventory.append({
                    "idx": int(ph.placeholder_format.idx),
                    "type": _ph_kind(ph),
                    "name": ph.name,
                    "text": (ph.text[:240] if ph.has_text_frame else ""),
                    "filled": bool(ph.has_text_frame and ph.text.strip()),
                })
            except Exception:
                pass

        build_slides.append({
            "index": idx,
            "id": slide["id"],
            "kind": slide["kind"],
            "title": slide["title"],
            "claim": slide["claim"],
            "source": slide["source"],
            "layout": rec["name"],
            "master_index": rec["master_index"],
            "layout_index": rec["local_index"],
            "requested_layout": slide.get("layout"),
            "layout_was_fallback": bool(slide.get("layout") is not None and not explicit_ok),
            "notes": _notes_text(slide, plan["meta"]),
            "notes_was_auto": any(x.get("code") == "missing_notes" and x.get("slide") == idx for x in issues),
            "bullets": slide["bullets"],
            "figure": ({"label": figure.get("label"), "caption": caption, "path": str(figure_path) if figure_path else None, "type": figure.get("type", ""), "provenance": figure.get("provenance", ""), "source": figure.get("source", "")} if figure else None),
            "table": ({"label": table.get("label"), "caption": table_caption, "source": table.get("source", ""), "rows": len(table.get("rows", [])), "cols": len(table.get("headers", [])), "col_widths_in": table_columns} if table else None),
            "chart": (dict(chart, shape_name=getattr(chart_shape, "name", ""), chart_type=(chart_shape_to_dict(chart_shape, idx).get("chart_type") if chart_shape is not None else None), caption_text=chart_caption) if chart else None),
            "source_shape_id": int(src_shape.shape_id) if src_shape is not None and getattr(src_shape, "shape_id", None) is not None else None,
            "placeholder_inventory": ph_inventory,
            "filled_placeholders": filled_placeholders,
            "text_targets": targets,
            "images": images,
            "template_static_text": _collect_template_static_text(layout),
            "fit_adjustments": fit_adjustments,
            "plan_font_sizes": plan_font_sizes,
            "removed_placeholders": removed_placeholders,
            "has_figure_shape": figure_shape is not None,
            "has_table_shape": table_shape is not None,
            "has_chart_shape": chart_shape is not None,
        })

    # deck title metadata
    try:
        prs.core_properties.title = plan["meta"]["title"]
        prs.core_properties.author = "tfit"
        prs.core_properties.comments = "Built from a page-level plan with the supplied template; see result.json."
    except Exception:
        pass

    filename = plan["meta"].get("output_filename") or "deck.pptx"
    if not re.fullmatch(r"[A-Za-z0-9._\-\u3400-\u9fff]+\.pptx", filename):
        filename = "deck.pptx"
        issues.append(make_issue("output_filename_rejected", "warning", "Unsafe output_filename; using deck.pptx."))
    deck_path = out_dir / filename
    prs.save(str(deck_path))

    # output part hashes to prove that template masters/layouts/theme stayed intact
    try:
        from paper_ingest import _template_part_hashes
        out_hashes = _template_part_hashes(deck_path)
    except Exception:
        out_hashes = {}

    manifest = {
        "schema": "tfit-build/1.0",
        "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "case_id": plan["meta"]["case_id"],
        "deck_path": str(deck_path.resolve()),
        "deck_filename": filename,
        "deck_sha256": sha256_file(deck_path) if deck_path.exists() else None,
        "slide_width_in": round(sw, 3),
        "slide_height_in": round(sh, 3),
        "slide_count": len(build_slides),
        "template": {
            "path": str(template_file.resolve()) if template_file else None,
            "original_path": template_file.name if template_file else None,
            "origin": template_origin,
            "used": bool(template_used),
            "fallback": bool(template_fallback),
            "sha256": sha256_file(template_file) if template_file and template_file.exists() else None,
            "existing_slide_count": template_existing_count,
            "removed_existing_slides": removed_slides,
            "kept_existing_slides": bool(keep_existing),
            "layout_count": len(layouts),
            "master_count": len(prs.slide_masters),
            "input_part_hashes": template_info.get("template_part_hashes", {}) if isinstance(template_info, dict) else {},
            "output_part_hashes": out_hashes,
            "capabilities": template_info.get("capabilities", {}) if isinstance(template_info, dict) else {},
        },
        "paper": {
            "path": plan["meta"].get("paper"),
            "sha256": (extract.get("source") or {}).get("sha256"),
            "page_count": extract.get("page_count"),
            "title": extract.get("title"),
        },
        "meta": plan["meta"],
        "slides": build_slides,
        "issues": issues,
        "normalized_plan": plan,
        "statistics": {
            "slides": len(build_slides),
            "slides_with_source": sum(1 for s in build_slides if s["source"]),
            "slides_with_notes": sum(1 for s in build_slides if s["notes"]),
            "slides_with_figure": sum(1 for s in build_slides if s["has_figure_shape"]),
            "slides_with_table": sum(1 for s in build_slides if s["has_table_shape"]),
            "slides_with_chart": sum(1 for s in build_slides if s["has_chart_shape"]),
        },
    }
    save_json(out_dir / "build_manifest.json", manifest)
    save_json(out_dir / "outline.json", plan)
    _write_notes_and_map(out_dir, manifest, plan)
    _write_change_log(out_dir, manifest)
    return manifest


def _write_notes_and_map(out_dir, manifest, plan):
    lines = ["# Speaker notes", "", "Page-by-page speaking script and evidence locator.", ""]
    for s in manifest["slides"]:
        lines.append("## Slide %d - %s" % (s["index"], s["title"]))
        lines.append("")
        lines.append("- **Layout:** %s" % s["layout"])
        if s.get("claim"):
            lines.append("- **Claim:** %s" % s["claim"])
        if s.get("source"):
            lines.append("- **Evidence locator:** %s" % s["source"])
        elif s.get("figure") and s["figure"].get("source"):
            lines.append("- **Evidence locator:** %s" % s["figure"]["source"])
        lines.append("")
        lines.append("### Speaker notes")
        lines.append("")
        lines.append(s.get("notes") or "_(none)_")
        lines.append("")
        if s.get("figure"):
            lines.append("### Figure")
            lines.append("")
            lines.append("- Label: %s" % (s["figure"].get("label") or "not supplied"))
            lines.append("- Caption: %s" % (s["figure"].get("caption") or ""))
            lines.append("- Path: `%s`" % (s["figure"].get("path") or "not available"))
            lines.append("")
        if s.get("table"):
            lines.append("### Table")
            lines.append("")
            lines.append("- Label: %s" % (s["table"].get("label") or "not supplied"))
            lines.append("- Caption: %s" % (s["table"].get("caption") or ""))
            lines.append("- Shape: %d rows x %d columns" % (s["table"].get("rows", 0) + 1, s["table"].get("cols", 0)))
            lines.append("")
        if s.get("chart"):
            ch = s["chart"]
            lines.append("### Chart")
            lines.append("")
            lines.append("- Type: %s (native editable chart)" % ch.get("type"))
            lines.append("- Label: %s" % (ch.get("label") or "not supplied"))
            lines.append("- Caption: %s" % (ch.get("caption_text") or ch.get("caption") or ""))
            lines.append("- Source: %s" % (ch.get("source") or ""))
            lines.append("- Unit: %s" % (ch.get("unit") or ""))
            for ser in ch.get("series", []):
                raws = ser.get("raw_values") or ser.get("values") or []
                lines.append("- Data: %s = [%s]" % (ser.get("name") or "series", ", ".join(str(x) for x in raws)))
            if ch.get("categories"):
                lines.append("- Categories: [%s]" % ", ".join(str(x) for x in ch["categories"]))
            lines.append("")
    write_text(out_dir / "speaker_notes.md", "\n".join(lines))

    rows = []
    for s in manifest["slides"]:
        ev = [b.get("evidence", "") for b in s.get("bullets", []) if b.get("evidence")]
        if s.get("figure") and s["figure"].get("source"):
            ev.append(s["figure"]["source"])
        if s.get("table") and s["table"].get("source"):
            ev.append(s["table"]["source"])
        if s.get("chart") and s["chart"].get("source"):
            ev.append(s["chart"]["source"])
        rows.append({
            "slide": s["index"],
            "id": s["id"],
            "title": s["title"],
            "claim": s["claim"],
            "source_locator": s["source"],
            "layout": s["layout"],
            "figure": (s.get("figure") or {}).get("label", ""),
            "table": (s.get("table") or {}).get("label", ""),
            "chart": (s.get("chart") or {}).get("label", ""),
            "bullet_evidence": " | ".join(ev),
            "notes": s.get("notes", "").replace("\n", " "),
        })
    with (out_dir / "evidence_map.csv").open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=["slide", "id", "title", "claim", "source_locator", "layout", "figure", "table", "chart", "bullet_evidence", "notes"])
        writer.writeheader()
        writer.writerows(rows)
    md = ["# Page-level evidence map", "", "| Slide | Title | Claim | Source locator | Figure | Table | Chart |", "|---:|---|---|---|---|---|---|"]
    for r in rows:
        def esc(x):
            return str(x or "").replace("|", "\\|").replace("\n", " ")
        md.append("| %d | %s | %s | %s | %s | %s | %s |" % (r["slide"], esc(r["title"]), esc(r["claim"]), esc(r["source_locator"]), esc(r["figure"]), esc(r["table"]), esc(r["chart"])))
    md.append("")
    md.append("The CSV beside this table also records bullet-level evidence and a notes excerpt.")
    write_text(out_dir / "evidence_map.md", "\n".join(md))
    save_json(out_dir / "evidence_map.json", {"tool": {"name": TOOL_NAME, "version": VERSION}, "case_id": manifest.get("case_id"), "slides": rows})


def _write_change_log(out_dir, manifest):
    lines = ["# Build and change record", ""]
    lines.append("- Generated: %s" % manifest["created_at"])
    lines.append("- Tool: %s %s" % (TOOL_NAME, VERSION))
    lines.append("- Deck: `%s` (%d slides)" % (manifest["deck_filename"], manifest["slide_count"]))
    tmpl = manifest.get("template", {})
    if tmpl.get("used"):
        lines.append("- Template used: `%s`" % (tmpl.get("original_path") or tmpl.get("path")))
        lines.append("- Template SHA-256: `%s`" % tmpl.get("sha256"))
        lines.append("- Existing slides in template: %d; removed for a clean build: %d" % (tmpl.get("existing_slide_count", 0), tmpl.get("removed_existing_slides", 0)))
    else:
        lines.append("- Template: **fallback built-in layout** (no template was available or it could not be opened).")
    paper = manifest.get("paper", {})
    if paper.get("path"):
        lines.append("- Paper source: `%s`" % paper.get("path"))
        lines.append("- Paper SHA-256: `%s`" % paper.get("sha256"))
    lines.append("")
    lines.append("## Slides")
    for s in manifest["slides"]:
        lines.append("- %d. %s (layout: %s, source: %s)" % (s["index"], s["title"], s["layout"], s["source"] or "none"))
    if manifest.get("issues"):
        lines.append("")
        lines.append("## Build issues")
        for issue in manifest["issues"]:
            lines.append("- [%s] %s: %s" % (issue.get("severity"), issue.get("code"), issue.get("message")))
    write_text(out_dir / "change_log.md", "\n".join(lines))


# ---------------------------------------------------------------------------
# self-test
# ---------------------------------------------------------------------------

def _selftest_make_template(path):
    from pptx import Presentation
    from pptx.util import Inches
    p = Presentation()
    p.slide_width = Inches(13.333)
    p.slide_height = Inches(7.5)
    p.save(str(path))


def _selftest_make_plan(path, figure):
    plan = {
        "schema": SCHEMA_PLAN,
        "meta": {"title": "A synthetic paper", "language": "en", "slide_count": 3, "audience": "test", "duration_min": 3},
        "slides": [
            {"id": "s1", "kind": "title", "layout": "Title Slide", "title": "A synthetic paper", "subtitle": "Test Author", "source": "p. 1", "notes": "Open with the question."},
            {"id": "s2", "kind": "content", "layout": "Title and Content", "title": "The main result is measurable", "claim": "The main result is measurable", "bullets": ["Value increased by 12.5%.", {"text": "Figure 1 supports the trend.", "evidence": "p. 2, Figure 1"}], "source": "p. 2, Figure 1; p. 2, Sec. 2", "notes": "Explain the change and the control."},
            {"id": "s3", "kind": "figure", "layout": "Title and Content", "title": "The response curve", "claim": "The response peaks at 12.5%.", "bullets": ["Peak at 12.5%."], "figure": {"path": str(figure), "label": "Figure 1", "caption": "Figure 1 | Synthetic response curve.", "source": "p. 2, Figure 1", "type": "data"}, "source": "p. 2, Figure 1", "notes": "Point to the peak; do not read the axis."},
        ],
    }
    save_json(path, plan)


def selftest_build() -> int:
    if not HAS_PPTX:
        print("SKIP build self-test: python-pptx is not available")
        return 0
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_box():
        x, y, w, h = 1, 2, 3, 4
        assert _box_dict((x, y, w, h))["w"] == 3

    def t_build():
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            work = ensure_dir(d / "work")
            out = ensure_dir(d / "out")
            # use the built-in 4:3 template for the self-test
            from pptx import Presentation
            tpl = Presentation()
            tpl.save(str(d / "template.pptx"))
            # an image made with Pillow
            from PIL import Image, ImageDraw
            im = Image.new("RGB", (640, 400), "white")
            dr = ImageDraw.Draw(im)
            dr.rectangle((20, 300, 620, 380), fill=(30, 80, 160))
            dr.line((20, 250, 620, 80), fill=(190, 40, 40), width=5)
            fig = d / "figure.png"
            im.save(str(fig))
            _selftest_make_plan(d / "plan.json", fig)
            manifest = build_deck(d / "plan.json", work, out, template_path=d / "template.pptx")
            assert manifest["slide_count"] == 3
            assert (out / "deck.pptx").exists()
            assert (out / "speaker_notes.md").exists()
            assert (out / "evidence_map.csv").exists()
            # the build must not modify the template master/layout/theme parts
            in_h = manifest["template"]["input_part_hashes"]
            out_h = manifest["template"]["output_part_hashes"]
            for part in ("ppt/slideMasters/slideMaster1.xml", "ppt/slideLayouts/slideLayout1.xml", "ppt/theme/theme1.xml"):
                assert part in out_h, part
                assert in_h.get(part) == out_h.get(part), part
            # title and bullets must be in placeholders rather than free text boxes
            titles = [s for s in manifest["slides"] if any(t["role"] == "title" for t in s["text_targets"])]
            assert len(titles) == 3, titles
            # source locator must be present on every slide
            assert all(any(t["role"] == "source_locator" for t in s["text_targets"]) for s in manifest["slides"])

    def t_layout_choice():
        from pptx import Presentation
        prs = Presentation()
        rec = _resolve_layout(prs, None, "title", None, None)
        assert rec and "title" in rec["name"].lower(), rec["name"] if rec else None
        rec = _resolve_layout(prs, "Title and Content", "content", None, None)
        assert rec and rec["name"] == "Title and Content"

    for name, fn in [("geometry", t_box), ("template build", t_build), ("layout selection", t_layout_choice)]:
        check(name, fn)
    failed = [c for c in checks if not c[1]]
    for name, ok, detail in checks:
        print(("PASS " if ok else "FAIL ") + name + ((" :: " + detail) if detail else ""))
    print("deck_build self-test: %d passed, %d failed" % (len(checks) - len(failed), len(failed)))
    return 1 if failed else 0


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Build an editable academic deck from a page-level plan.")
    parser.add_argument("--plan", required=False, help="path to deck plan JSON")
    parser.add_argument("--work", required=False, help="work directory from prepare")
    parser.add_argument("--out", required=False, help="output directory")
    parser.add_argument("--template", help="optional explicit template .pptx/.potx path")
    parser.add_argument("--keep-existing", action="store_true", help="keep slides already present in the template instead of removing them")
    parser.add_argument("--self-test", action="store_true", help="run built-in checks and exit")
    parser.add_argument("--version", action="store_true", help="print version and exit")
    args = parser.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_build()
    if not args.plan or not args.work or not args.out:
        parser.error("--self-test or --plan/--work/--out are required")
    try:
        manifest = build_deck(args.plan, args.work, args.out, template_path=args.template, keep_existing=args.keep_existing)
    except Exception as exc:
        print("BUILD FAILED: %s" % exc)
        return 1
    print("Built %s (%d slides); layout issues=%d" % (manifest["deck_path"], manifest["slide_count"], len(manifest["issues"])))
    return 0


if __name__ == "__main__":
    sys.exit(main())
