#!/usr/bin/env python3
"""Native editable charts bound to real data for tfit.

A chart is only allowed when its numbers come from an actual data file or from
numbers present in the paper text/tables.  The module creates native PowerPoint
charts (not pictures), records their source and values in a manifest, and
independently checks the numbers again during audit.  Missing data, malformed
tables and missing optional libraries never produce a fabricated curve: the
chart is skipped and an explicit issue is recorded.
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import re
import sys
import tempfile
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
)

try:
    from pptx import Presentation  # type: ignore
    from pptx.chart.data import CategoryChartData, XyChartData  # type: ignore
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore
    from pptx.dml.color import RGBColor  # type: ignore
    HAS_PPTX = True
except Exception:  # pragma: no cover
    HAS_PPTX = False


_NUM_RE = re.compile(r"(?<![A-Za-z0-9])(\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?([eE][-+]?\d+)?")
_FIG_RE = re.compile(r"((?:(?:Extended\s+Data|Supplementary)\s+)?(?:Figure|Fig\.?|图)\s*[A-Z]?\d+[a-z]?)", re.I)
_TAB_RE = re.compile(r"((?:(?:Extended\s+Data|Supplementary)\s+)?(?:Table|表)\s*[A-Z]?\d+[a-z]?)", re.I)

_CHART_KINDS = {
    "column": "COLUMN_CLUSTERED",
    "column_clustered": "COLUMN_CLUSTERED",
    "bar": "COLUMN_CLUSTERED",
    "bar_horizontal": "BAR_CLUSTERED",
    "hbar": "BAR_CLUSTERED",
    "line": "LINE_MARKERS",
    "line_markers": "LINE_MARKERS",
    "pie": "PIE",
    "doughnut": "DOUGHNUT",
    "area": "AREA",
    "scatter": "XY_SCATTER",
}
_BOUND_TYPES = {"bar_horizontal", "hbar"}


def number_tokens(text):
    out = []
    for m in _NUM_RE.finditer(str(text or "")):
        raw = (m.group(1) + (m.group(2) or "") + (m.group(3) or "")).replace(",", "")
        try:
            val = float(raw)
        except Exception:
            continue
        out.append({"raw": raw, "value": val})
    return out


def value_in_corpus(raw, value, corpus_numbers, corpus_raw):
    if raw in corpus_raw:
        return True
    for h in corpus_numbers:
        if abs(h - value) <= max(1e-12, abs(value) * 1e-6):
            return True
    return False


def _clean_raw(value):
    if value is None:
        return ""
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return ("%.12g" % value)
    return str(value).strip()


def infer_number_format(raw_values):
    texts = [_clean_raw(v) for v in raw_values if _clean_raw(v) != ""]
    if not texts:
        return "General"
    if any(re.search(r"[eE][-+]?\d+", t) for t in texts):
        return "0.00E+00"
    decimals = 0
    for t in texts:
        t = t.replace(",", "")
        if "." in t:
            decimals = max(decimals, len(t.split(".", 1)[1]))
    if decimals == 0:
        return "0"
    return "0." + "0" * min(decimals, 8)


def _parse_float(value):
    if isinstance(value, bool):
        raise ValueError("boolean is not numeric")
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            raise ValueError("non-finite number")
        return float(value)
    s = str(value).strip().replace(",", "").replace("\u2212", "-")
    if s in ("", "-", "na", "n/a", "nan", "null", "none"):
        raise ValueError("missing numeric value")
    return float(s)


def load_table_file(path):
    """Read a CSV/TSV/JSON/XLSX table into headers + string rows."""
    p = Path(path)
    suffix = p.suffix.lower()
    if suffix in (".csv", ".tsv", ".txt"):
        delim = "\t" if suffix == ".tsv" else ","
        text = p.read_text(encoding="utf-8-sig")
        rows = list(csv.reader(text.splitlines(), delimiter=delim))
        rows = [[c.strip() for c in r] for r in rows if any(c.strip() for c in r)]
        if not rows:
            raise ValueError("empty table file")
        return {"headers": rows[0], "rows": rows[1:], "sheet": None, "kind": "csv"}
    if suffix in (".json",):
        data = load_json(p)
        if isinstance(data, dict) and isinstance(data.get("categories"), list) and isinstance(data.get("series"), list):
            return {"inline": data, "headers": None, "rows": None, "sheet": None, "kind": "json-chart"}
        if isinstance(data, dict):
            for key in ("data", "rows", "records", "table"):
                if isinstance(data.get(key), list):
                    data = data[key]
                    break
        if isinstance(data, list) and data:
            if isinstance(data[0], dict):
                headers = list(dict.fromkeys(k for item in data if isinstance(item, dict) for k in item.keys()))
                rows = [[_clean_raw(item.get(h, "")) for h in headers] for item in data if isinstance(item, dict)]
                return {"headers": headers, "rows": rows, "sheet": None, "kind": "json-records"}
            if isinstance(data[0], (list, tuple)):
                rows = [[_clean_raw(c) for c in r] for r in data]
                return {"headers": rows[0], "rows": rows[1:], "sheet": None, "kind": "json-matrix"}
        raise ValueError("unsupported JSON table layout")
    if suffix in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook  # type: ignore
        except Exception as exc:
            raise ValueError("openpyxl is required to read %s: %s" % (suffix, exc))
        wb = load_workbook(str(p), data_only=True, read_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append([_clean_raw(c) for c in row])
        wb.close()
        rows = [r for r in rows if any(c != "" for c in r)]
        if not rows:
            raise ValueError("empty workbook")
        return {"headers": rows[0], "rows": rows[1:], "sheet": wb.sheetnames[0], "kind": "xlsx"}
    raise ValueError("unsupported data file type: %s" % suffix)


def _table_to_chart(table, chart, file_label=""):
    headers = [str(h).strip() for h in (table.get("headers") or [])]
    rows = table.get("rows") or []
    if not headers or not rows:
        raise ValueError("table has no header/data rows")
    x_col = chart.get("x")
    if x_col is None:
        x_idx = 0
    elif isinstance(x_col, int):
        x_idx = int(x_col)
    else:
        if x_col not in headers:
            raise ValueError("x column %r not found" % x_col)
        x_idx = headers.index(x_col)
    y_names = chart.get("y")
    if y_names is None:
        y_idx = [i for i in range(len(headers)) if i != x_idx]
    elif isinstance(y_names, str):
        y_idx = [headers.index(y_names)] if y_names in headers else (_ for _ in ()).throw(ValueError("y column %r not found" % y_names))
    else:
        y_idx = []
        for name in y_names:
            if isinstance(name, int):
                y_idx.append(int(name))
            elif name in headers:
                y_idx.append(headers.index(name))
            else:
                raise ValueError("y column %r not found" % name)
    categories = []
    raw_cols = [[] for _ in y_idx]
    for row in rows:
        if x_idx >= len(row):
            continue
        cat = _clean_raw(row[x_idx])
        if cat == "":
            continue
        categories.append(cat)
        for j, yi in enumerate(y_idx):
            raw_cols[j].append(_clean_raw(row[yi]) if yi < len(row) else "")
    series = []
    for j, yi in enumerate(y_idx):
        raw_values = raw_cols[j]
        values = []
        for rv in raw_values:
            values.append(_parse_float(rv))
        series.append({"name": headers[yi], "values": values, "raw_values": raw_values})
    if not categories or not series:
        raise ValueError("no usable categories/series")
    return categories, series


def load_data_file(path, chart):
    table = load_table_file(path)
    if table.get("inline"):
        inline = table["inline"]
        categories = [_clean_raw(x) for x in inline.get("categories", [])]
        series = []
        for s in inline.get("series", []):
            vals = [_parse_float(x) for x in s.get("values", [])]
            series.append({
                "name": _clean_raw(s.get("name", "")),
                "values": vals,
                "raw_values": [_clean_raw(x) for x in s.get("values", [])],
            })
        return categories, series, table
    return _table_to_chart(table, chart) + (table,)


def normalize_chart_spec(raw, work=None, input_dir=None, issues=None, slide=None):
    """Normalise a plan chart into a source-bound, numeric spec (or None)."""
    issues = issues if issues is not None else []
    if not isinstance(raw, dict):
        issues.append(make_issue("chart_invalid", "warning", "Chart specification is not an object; chart skipped.", slide))
        return None
    spec = dict(raw)
    kind = norm_space(spec.get("type", "column")).lower()
    if kind not in _CHART_KINDS:
        issues.append(make_issue("chart_type_unknown", "warning", "Chart type %r is not supported; chart skipped." % kind, slide))
        return None
    spec["type"] = kind
    spec["label"] = norm_space(spec.get("label", ""))
    spec["caption"] = norm_space(spec.get("caption", ""))
    spec["source"] = norm_space(spec.get("source", ""))
    spec["unit"] = norm_space(spec.get("unit", ""))
    spec["title"] = norm_space(spec.get("title", ""))
    spec["provenance"] = norm_space(spec.get("provenance", "")).lower()
    if spec["provenance"] in ("placeholder", "fabricated", "illustrative", "dummy"):
        issues.append(make_issue("chart_placeholder_rejected", "error", "Chart provenance %r is not allowed: charts must come from real data." % spec["provenance"], slide))
        return None
    categories = spec.get("categories")
    series_in = spec.get("series")
    data_source = spec.get("data_source") if isinstance(spec.get("data_source"), dict) else {}
    data_file = spec.get("data_file") or data_source.get("file")
    resolved = None
    if data_file:
        p = resolve_path(data_file, [work, input_dir, Path(work) / "data" if work else None, Path(work) / "materials" if work else None])
        if p is None:
            issues.append(make_issue("chart_data_file_missing", "warning", "Chart data file was not found: %s; chart skipped." % data_file, slide))
            return None
        try:
            categories, series, table = load_data_file(p, spec)
            resolved = {
                "file": str(p),
                "format": table.get("kind"),
                "sheet": table.get("sheet"),
                "x": spec.get("x") or (table.get("headers") or [None])[0],
                "y": spec.get("y") or [s["name"] for s in series],
                "rows": len(table.get("rows") or []),
            }
            spec["data_source"] = dict(data_source, file=str(p))
            if not spec["source"]:
                spec["source"] = "data: %s" % p.name
        except Exception as exc:
            issues.append(make_issue("chart_data_invalid", "warning", "Chart data file could not be used (%s); chart skipped." % exc, slide))
            return None
    else:
        if not isinstance(categories, list) or not categories:
            issues.append(make_issue("chart_categories_missing", "warning", "Chart has no categories; chart skipped.", slide))
            return None
        if not isinstance(series_in, list) or not series_in:
            issues.append(make_issue("chart_series_missing", "warning", "Chart has no series; chart skipped.", slide))
            return None
        categories = [_clean_raw(c) for c in categories]
        series = []
        try:
            for s in series_in:
                if not isinstance(s, dict):
                    raise ValueError("series entry is not an object")
                vals_raw = s.get("values")
                if not isinstance(vals_raw, list):
                    raise ValueError("series values must be a list")
                vals = [_parse_float(v) for v in vals_raw]
                raw_vals = s.get("raw_values") if isinstance(s.get("raw_values"), list) else [_clean_raw(v) for v in vals_raw]
                series.append({"name": norm_space(s.get("name", "")), "values": vals, "raw_values": [str(x) for x in raw_vals]})
        except Exception as exc:
            issues.append(make_issue("chart_values_invalid", "warning", "Chart values are not numeric (%s); chart skipped." % exc, slide))
            return None
    # consistency
    for i, s in enumerate(series):
        if len(s["values"]) != len(categories):
            issues.append(make_issue("chart_length_mismatch", "error", "Chart series %d has %d values for %d categories; chart skipped." % (i, len(s["values"]), len(categories)), slide))
            return None
    if kind == "scatter":
        xvals = []
        try:
            xvals = [_parse_float(c) for c in categories]
        except Exception:
            issues.append(make_issue("chart_scatter_x_invalid", "warning", "Scatter chart categories must be numeric x values.", slide))
            return None
        categories = [_clean_raw(c) for c in categories]
        spec["x_values"] = xvals
    spec["categories"] = categories
    spec["series"] = series
    if resolved:
        spec["resolved_data"] = resolved
    if not spec.get("number_format"):
        spec["number_format"] = infer_number_format([v for s in series for v in s.get("raw_values", [])])
    spec.setdefault("show_values", True)
    if not spec.get("source"):
        issues.append(make_issue("chart_source_missing", "warning", "Chart has no source locator; add one so the numbers are reviewable.", slide))
    return spec


def chart_caption_text(spec):
    label = spec.get("label") or ""
    caption = spec.get("caption") or ""
    if label and caption and norm_space(label).lower() not in norm_space(caption).lower():
        return "%s | %s" % (label, caption)
    return caption or label


def _apply_chart_style(chart, spec):
    try:
        chart.font.size = Pt(11)
        font_name = spec.get("font")
        if font_name:
            chart.font.name = font_name
    except Exception:
        pass
    title = spec.get("title")
    try:
        if title:
            chart.has_title = True
            chart.chart_title.text_frame.text = title
        else:
            chart.has_title = False
    except Exception:
        pass
    multi = len(spec.get("series") or []) > 1
    try:
        chart.has_legend = multi
        if multi:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
    except Exception:
        pass
    try:
        plot = chart.plots[0]
        if spec.get("show_values", True):
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.show_value = True
            try:
                dl.number_format = spec.get("number_format") or "General"
                dl.number_format_is_linked = False
            except Exception:
                pass
            kind = spec.get("type")
            if kind in ("pie", "doughnut"):
                pos = None
                try:
                    dl.show_category_name = False
                    dl.show_legend_key = False
                except Exception:
                    pass
            else:
                try:
                    dl.position = XL_LABEL_POSITION.OUTSIDE_END if kind not in ("area",) else XL_LABEL_POSITION.CENTER
                except Exception:
                    pass
        else:
            plot.has_data_labels = False
    except Exception:
        pass
    # Value axis title carries the unit, so the unit is visible next to the data.
    try:
        unit = spec.get("unit")
        if unit:
            axis = chart.value_axis
            axis.has_title = True
            axis.axis_title.text_frame.text = unit
            axis.has_major_gridlines = True
    except Exception:
        pass
    try:
        chart.category_axis.has_major_gridlines = False
    except Exception:
        pass
    if spec.get("type") in ("line", "line_markers"):
        try:
            for s in chart.series:
                s.smooth = False
        except Exception:
            pass


def add_native_chart(slide, spec, rect, template_info=None):
    """Add a native editable chart into slide at rect=(x,y,w,h) inches."""
    if not HAS_PPTX:
        raise RuntimeError("python-pptx is required to add a native chart")
    x, y, w, h = rect
    if w <= 0.2 or h <= 0.2:
        raise ValueError("chart rectangle is too small")
    kind = spec.get("type", "column")
    enum_name = _CHART_KINDS.get(kind, "COLUMN_CLUSTERED")
    chart_type = getattr(XL_CHART_TYPE, enum_name)
    if kind == "scatter":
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
    gf = slide.shapes.add_chart(chart_type, Inches(x), Inches(y), Inches(w), Inches(h), chart_data)
    try:
        gf.name = "Chart: %s" % (spec.get("label") or spec.get("title") or "chart")
    except Exception:
        pass
    chart = gf.chart
    _apply_chart_style(chart, spec)
    if template_info:
        minor = ((template_info.get("theme") or {}).get("minor_font") or "")
        if minor and not spec.get("font"):
            try:
                chart.font.name = minor
            except Exception:
                pass
    try:
        gf._element.nvGraphicFramePr.cNvPr.set("descr", chart_caption_text(spec)[:900])
    except Exception:
        pass
    return gf


def chart_shape_to_dict(shape, slide_index=0):
    """Read back a native chart from the saved deck into a JSON-safe dict."""
    chart = shape.chart
    plot = chart.plots[0]
    categories = []
    try:
        for c in plot.categories:
            categories.append(getattr(c, "label", None) if getattr(c, "label", None) is not None else _clean_raw(c))
    except Exception:
        try:
            categories = [str(c) for c in plot.categories]
        except Exception:
            categories = []
    series = []
    for s in plot.series:
        try:
            vals = [float(v) for v in s.values]
        except Exception:
            vals = []
        series.append({"name": norm_space(s.name or ""), "values": vals})
    title = ""
    try:
        if chart.has_title:
            title = norm_space(chart.chart_title.text_frame.text)
    except Exception:
        pass
    axis_title = ""
    try:
        if chart.value_axis.has_title:
            axis_title = norm_space(chart.value_axis.axis_title.text_frame.text)
    except Exception:
        pass
    show_values = None
    number_format = None
    try:
        if plot.has_data_labels:
            show_values = bool(plot.data_labels.show_value)
            number_format = getattr(plot.data_labels, "number_format", None)
        else:
            show_values = False
    except Exception:
        pass
    bbox = None
    try:
        bbox = {
            "x": round(float(shape.left) / 914400.0, 3),
            "y": round(float(shape.top) / 914400.0, 3),
            "w": round(float(shape.width) / 914400.0, 3),
            "h": round(float(shape.height) / 914400.0, 3),
        }
    except Exception:
        pass
    try:
        chart_type = str(chart.chart_type).split()[0].strip().lower()
    except Exception:
        chart_type = "unknown"
    return {
        "slide": slide_index,
        "name": getattr(shape, "name", ""),
        "kind": "chart",
        "chart_type": chart_type,
        "title": title,
        "axis_title": axis_title,
        "categories": categories,
        "series": series,
        "show_values": show_values,
        "number_format": number_format,
        "bbox": bbox,
    }


def extract_deck_charts(pptx_path):
    if not HAS_PPTX:
        return []
    prs = Presentation(str(pptx_path))
    out = []
    for si, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            try:
                if getattr(shape, "has_chart", False):
                    rec = chart_shape_to_dict(shape, si)
                    out.append(rec)
            except Exception:
                continue
    return out


def _paper_corpus(extract):
    parts = []
    for p in (extract or {}).get("pages", []):
        parts.append(p.get("text", ""))
    for f in (extract or {}).get("figures", []):
        parts.append(f.get("caption", ""))
    for t in (extract or {}).get("tables", []):
        parts.append(" ".join(t.get("headers", [])))
        for r in t.get("rows", []):
            parts.append(" ".join(str(c) for c in r))
    for cap in (extract or {}).get("captions", []):
        parts.append(cap.get("caption", ""))
    return "\n".join(parts)


def chart_checks(chart_entries, plan, extract, work, inputs=None, manifest=None, issues=None):
    """Independent checks for chart data binding, caption/label and unit."""
    issues = issues if issues is not None else []
    rows = []
    corpus = _paper_corpus(extract)
    corpus_nums = [x["value"] for x in number_tokens(corpus)]
    corpus_raw = {x["raw"] for x in number_tokens(corpus)}
    known_labels = set()
    for f in (extract or {}).get("figures", []):
        known_labels.add(norm_space(f.get("label", "")).lower())
    for t in (extract or {}).get("tables", []):
        known_labels.add(norm_space(t.get("label", "")).lower())
    for c in (extract or {}).get("captions", []):
        known_labels.add(norm_space(c.get("label", "")).lower())
    plan_charts = {}
    for s in (plan or {}).get("slides", []):
        if s.get("chart"):
            plan_charts[int(s.get("index", 0))] = s["chart"]
    text_by_slide = {}
    if manifest:
        for s in manifest.get("slides", []):
            text_by_slide[int(s["index"])] = " ".join(t.get("text", "") for t in s.get("text_targets", []))
    if not chart_entries:
        return rows, issues
    for entry in chart_entries:
        slide = int(entry.get("slide") or 0)
        spec = entry.get("spec") or {}
        label = norm_space(spec.get("label") or entry.get("label") or "")
        caption = norm_space(spec.get("caption") or entry.get("caption") or "")
        source = norm_space(spec.get("source") or entry.get("source") or "")
        unit = norm_space(spec.get("unit") or entry.get("unit") or "")
        slide_text = text_by_slide.get(slide, "")
        # data values
        raw_values = []
        values = []
        for s in entry.get("series", []):
            vals = s.get("values") or []
            values.extend(vals)
            if isinstance(s.get("raw_values"), list) and len(s["raw_values"]) == len(vals):
                raw_values.extend(s["raw_values"])
            else:
                raw_values.extend([_clean_raw(v) for v in vals])
        if not values:
            issues.append(make_issue("chart_data_empty", "error", "Slide %d chart %r has no numeric values." % (slide, entry.get("name", "")), slide))
        missing_values = []
        for rv, val in zip(raw_values, values):
            try:
                v = float(str(rv).replace(",", ""))
            except Exception:
                v = val
            if not value_in_corpus(str(rv), v, corpus_nums, corpus_raw):
                missing_values.append(str(rv))
        data_file = ((spec.get("data_source") or {}).get("file") or spec.get("data_file")) if isinstance(spec.get("data_source"), dict) or spec.get("data_file") else None
        data_file_ok = None
        if data_file:
            try:
                resolved = resolve_path(data_file, [work] + ([inputs.get("input_dir")] if isinstance(inputs, dict) and inputs.get("input_dir") else []))
                if resolved is not None:
                    data_file = str(resolved)
                table = load_table_file(data_file)
                file_text = "\n".join(" ".join(r) for r in (table.get("rows") or []))
                file_nums = [x["value"] for x in number_tokens(file_text)]
                file_raw = {x["raw"] for x in number_tokens(file_text)}
                data_file_ok = all(value_in_corpus(rv, val, file_nums, file_raw) for rv, val in zip(raw_values, values))
            except Exception:
                data_file_ok = False
        bound = bool(data_file or source)
        if not bound:
            issues.append(make_issue("chart_unbound_source", "error", "Slide %d chart has no source locator or data file; its values cannot be traced." % slide, slide))
        if missing_values and not (data_file_ok is True):
            issues.append(make_issue("chart_values_not_in_source", "error", "Slide %d chart values not found in the paper or the bound data file: %s" % (slide, ", ".join(str(x) for x in missing_values[:5])), slide))
        if data_file and data_file_ok is False:
            issues.append(make_issue("chart_file_values_mismatch", "error", "Slide %d chart values do not match the bound data file." % slide, slide))
        # label/caption visible and known
        label_known = None
        if label:
            if re.match(r"^(?:Figure|Fig\.?|Table|图|表)\b", label, re.I):
                label_known = label.lower() in known_labels
                if not label_known and known_labels:
                    issues.append(make_issue("chart_label_unverified", "warning", "Slide %d chart label %r was not found in the extracted figure/table captions." % (slide, label), slide))
            if caption and slide_text and norm_space(caption).lower() not in norm_space(slide_text).lower():
                issues.append(make_issue("chart_caption_not_visible", "warning", "Slide %d chart caption is not visible on the slide." % slide, slide))
        unit_visible = None
        if unit:
            hay = " ".join([entry.get("title", ""), entry.get("axis_title", ""), caption, source, slide_text])
            unit_visible = unit.lower() in hay.lower()
            if not unit_visible:
                issues.append(make_issue("chart_unit_not_visible", "warning", "Slide %d chart unit %r is not visible in the chart title/axis/caption." % (slide, unit), slide))
        show_values = entry.get("show_values")
        if show_values is None:
            show_values = spec.get("show_values")
        if show_values is False:
            issues.append(make_issue("chart_data_labels_missing", "warning", "Slide %d chart hides data labels; verify that values are shown next to the data." % slide, slide))
        # a plan chart must exist natively
        if slide in plan_charts and entry.get("shape_kind") not in ("chart", None):
            issues.append(make_issue("chart_not_native", "error", "Slide %d chart is not a native editable chart." % slide, slide))
        rows.append({
            "slide": slide,
            "name": entry.get("name"),
            "chart_type": entry.get("chart_type"),
            "label": label,
            "label_known": label_known,
            "source": source,
            "data_file": data_file,
            "data_file_values_match": data_file_ok,
            "bound": bound,
            "value_count": len(values),
            "values_not_in_source": missing_values,
            "show_values": show_values,
            "unit": unit,
            "unit_visible": unit_visible,
            "caption_visible": (norm_space(caption).lower() in norm_space(slide_text).lower()) if caption and slide_text else None,
        })
    return rows, issues


def selftest_chart() -> int:
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_number_format():
        assert infer_number_format(["12.5", "13.0"]) == "0.0"
        assert infer_number_format(["1", "2"]) == "0"
        assert infer_number_format([]) == "General"

    def t_normalize():
        spec = normalize_chart_spec({
            "type": "bar", "label": "Figure 2", "caption": "Response at four doses",
            "source": "p. 4, Figure 2", "unit": "%",
            "categories": ["0.1", "0.5", "1", "2"],
            "series": [{"name": "Response", "values": [12.5, 44.0, 71.5, 88.0]}],
        })
        assert spec and spec["categories"] == ["0.1", "0.5", "1", "2"]
        assert spec["series"][0]["values"][3] == 88.0
        assert spec["number_format"] == "0.0"
        bad = normalize_chart_spec({"type": "bar", "provenance": "placeholder", "categories": ["a"], "series": [{"values": [1]}]})
        assert bad is None

    def t_csv():
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "data.csv"
            p.write_text("dose,response\n0.1,12.5\n0.5,44.0\n1,71.5\n2,88.0\n", encoding="utf-8")
            spec = normalize_chart_spec({"type": "line", "data_file": str(p), "x": "dose", "y": ["response"], "source": "Table 1", "unit": "%"})
            assert spec and spec["series"][0]["values"] == [12.5, 44.0, 71.5, 88.0]
            assert spec["series"][0]["raw_values"] == ["12.5", "44.0", "71.5", "88.0"]
            bad = normalize_chart_spec({"type": "line", "data_file": str(Path(d) / "missing.csv")}, issues=[])
            assert bad is None

    def t_chart_roundtrip():
        if not HAS_PPTX:
            return
        from pptx import Presentation
        from pptx.util import Inches
        with tempfile.TemporaryDirectory() as d:
            prs = Presentation()
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            spec = normalize_chart_spec({
                "type": "column", "label": "Figure 1", "caption": "Synthetic response",
                "source": "p. 1", "unit": "a.u.", "categories": ["A", "B"],
                "series": [{"name": "S", "values": [1.5, 2.25]}],
            })
            add_native_chart(slide, spec, (1, 1, 6, 4))
            out = Path(d) / "chart.pptx"
            prs.save(str(out))
            charts = extract_deck_charts(out)
            assert len(charts) == 1, charts
            assert charts[0]["series"][0]["values"] == [1.5, 2.25]
            assert charts[0]["categories"] == ["A", "B"]
            assert charts[0]["axis_title"] == "a.u."

    def t_checks():
        extract = {"pages": [{"page": 1, "text": "Response was 12.5% and 44.0%."}], "figures": [{"label": "Figure 1", "caption": "Figure 1 | Response"}], "tables": [], "captions": []}
        manifest = {"slides": [{"index": 1, "text_targets": [{"text": "Figure 1 | Response 12.5%"}]}]}
        entries = [{"slide": 1, "name": "Chart 1", "shape_kind": "chart", "series": [{"name": "S", "values": [12.5]}], "spec": {"label": "Figure 1", "caption": "Figure 1 | Response 12.5%", "source": "p. 1, Figure 1", "unit": "%", "show_values": True}}]
        issues = []
        rows, issues = chart_checks(entries, {"slides": [{"index": 1, "chart": {"label": "Figure 1"}}]}, extract, work=None, manifest=manifest, issues=issues)
        errors = [i for i in issues if i["severity"] == "error"]
        assert not errors, errors
        assert rows[0]["bound"] is True and rows[0]["label_known"] is True

    for name, fn in [
        ("number format inference", t_number_format),
        ("chart spec normalisation", t_normalize),
        ("data file binding", t_csv),
        ("native chart round trip", t_chart_roundtrip),
        ("chart audit checks", t_checks),
    ]:
        check(name, fn)
    failed = [c for c in checks if not c[1]]
    for name, ok, detail in checks:
        print(("PASS " if ok else "FAIL ") + name + ((" :: " + detail) if detail else ""))
    print("chart_util self-test: %d passed, %d failed" % (len(checks) - len(failed), len(failed)))
    return 1 if failed else 0


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Native chart helpers and chart data checks for tfit.")
    parser.add_argument("--self-test", action="store_true", help="run built-in checks and exit")
    parser.add_argument("--version", action="store_true", help="print version and exit")
    args = parser.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_chart()
    parser.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
