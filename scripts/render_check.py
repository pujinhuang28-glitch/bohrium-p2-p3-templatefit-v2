#!/usr/bin/env python3
"""Render previews and independently audit a generated or edited deck.

The render step uses LibreOffice when present, then PyMuPDF or pdftoppm.
The audit step reads the actual .pptx and the actual rendered PDF.  It checks
template-part integrity, placeholder use, source locators, notes, numeric
support in the source paper, image cropping/distortion, rendered text presence,
text fit against intended target boxes, and font substitution.
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
import unicodedata
from collections import Counter
from pathlib import Path

from chart_util import chart_checks, extract_deck_charts

from skill_common import (
    SCHEMA_RESULT,
    TOOL_NAME,
    VERSION,
    clip_text,
    ensure_dir,
    environment_info,
    find_executable,
    is_cjk,
    load_json,
    make_issue,
    norm_match,
    norm_space,
    now_iso,
    relpath,
    save_json,
    sha256_file,
    write_text,
)

try:
    from pptx import Presentation  # type: ignore
    HAS_PPTX = True
except Exception:
    HAS_PPTX = False

try:
    from PIL import Image  # type: ignore
    HAS_PIL = True
except Exception:
    HAS_PIL = False


# ---------------------------------------------------------------------------
# optional PDF backends and renderer
# ---------------------------------------------------------------------------

def _fitz():
    try:
        import pymupdf as fitz  # type: ignore
        return fitz
    except Exception:
        try:
            import fitz  # type: ignore
            return fitz
        except Exception:
            return None


def _soffice():
    return find_executable(
        ["soffice", "libreoffice"],
        env_names=("SOFFICE_BIN", "LIBREOFFICE_BIN"),
        extra_paths=(
            "C:/Program Files/LibreOffice/program/soffice.exe",
            "C:/Program Files (x86)/LibreOffice/program/soffice.exe",
            "/usr/bin/soffice",
            "/usr/bin/libreoffice",
            "/opt/libreoffice/program/soffice",
        ),
    )


def _pdf_page_count(path):
    fitz = _fitz()
    if fitz is not None:
        try:
            doc = fitz.open(str(path))
            n = doc.page_count
            doc.close()
            return n
        except Exception:
            pass
    try:
        from pypdf import PdfReader  # type: ignore
        return len(PdfReader(str(path)).pages)
    except Exception:
        return None


def _clean_old_preview(out_dir):
    pdir = ensure_dir(Path(out_dir) / "preview")
    for old in pdir.glob("slide-*.png"):
        try:
            old.unlink()
        except Exception:
            pass
    for old in pdir.glob("contact-sheet.*"):
        try:
            old.unlink()
        except Exception:
            pass
    return pdir


def render_deck(pptx_path, out_dir, dpi=150):
    pptx_path = Path(pptx_path).resolve()
    out_dir = Path(out_dir).resolve()
    ensure_dir(out_dir)
    pdir = _clean_old_preview(out_dir)
    pdf_path = out_dir / "preview.pdf"
    if pdf_path.exists():
        try:
            pdf_path.unlink()
        except Exception:
            pass
    report = {
        "schema": "tfit-render/1.0",
        "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "pptx_path": str(pptx_path),
        "preview_pdf": str(pdf_path),
        "preview_png_dir": str(pdir),
        "preview_png": [],
        "requested_dpi": dpi,
        "status": "failed",
        "renderer": None,
        "renderer_path": None,
        "pdf_renderer": None,
        "pdf_page_count": None,
        "png_count": 0,
        "limitations": [],
        "commands": [],
    }
    if not pptx_path.exists():
        report["limitations"].append("The .pptx file does not exist.")
        report["status"] = "failed"
        return report
    soffice = _soffice()
    if soffice:
        report["renderer"] = "libreoffice"
        report["renderer_path"] = soffice
        tmpdir = Path(tempfile.mkdtemp(prefix="tfit_lo_"))
        profile = tmpdir / "profile"
        profile.mkdir(parents=True, exist_ok=True)
        env = os.environ.copy()
        env["HOME"] = str(tmpdir)
        env.setdefault("TMPDIR", str(tmpdir))
        cmd = [
            soffice,
            "--headless",
            "--norestore",
            "--nolockcheck",
            "-env:UserInstallation=%s" % profile.resolve().as_uri(),
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmpdir),
            str(pptx_path),
        ]
        try:
            proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=300, text=True, encoding="utf-8", errors="replace", env=env)
            report["commands"].append({"cmd": cmd, "returncode": proc.returncode, "stderr": proc.stderr[-1500:]})
            produced = tmpdir / (pptx_path.stem + ".pdf")
            if not produced.exists():
                candidates = sorted(tmpdir.glob("*.pdf"))
                produced = candidates[0] if candidates else produced
            if produced.exists() and produced.stat().st_size > 100:
                shutil.copyfile(str(produced), str(pdf_path))
            else:
                report["limitations"].append("LibreOffice did not produce a PDF: %s" % (proc.stderr or proc.stdout)[-500:])
        except subprocess.TimeoutExpired:
            report["limitations"].append("LibreOffice conversion timed out.")
            report["commands"].append({"cmd": cmd, "returncode": None, "stderr": "timeout"})
        except Exception as exc:
            report["limitations"].append("LibreOffice conversion failed: %s" % exc)
        finally:
            shutil.rmtree(str(tmpdir), ignore_errors=True)
    else:
        report["limitations"].append("LibreOffice/soffice was not found; no real PDF render was produced.")
    if not pdf_path.exists():
        report["status"] = "unavailable"
        return report
    page_count = _pdf_page_count(pdf_path)
    report["pdf_page_count"] = page_count
    # rasterize
    rendered = []
    fitz = _fitz()
    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
            for i in range(doc.page_count):
                page = doc.load_page(i)
                zoom = float(dpi) / 72.0
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                out_png = pdir / ("slide-%02d.png" % (i + 1))
                pix.save(str(out_png))
                rendered.append(str(out_png))
            doc.close()
            report["pdf_renderer"] = "pymupdf"
        except Exception as exc:
            report["limitations"].append("PyMuPDF rasterization failed: %s" % exc)
    if not rendered:
        exe = find_executable(["pdftoppm"])
        if exe:
            cmd = [exe, "-png", "-r", str(dpi), str(pdf_path), str(pdir / "slide")]
            try:
                proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=300, text=True, encoding="utf-8", errors="replace")
                report["commands"].append({"cmd": cmd, "returncode": proc.returncode, "stderr": proc.stderr[-1000:]})
                files = sorted(pdir.glob("slide-*.png"), key=lambda p: p.name)
                for i, f in enumerate(files, 1):
                    target = pdir / ("slide-%02d.png" % i)
                    if f != target:
                        try:
                            f.replace(target)
                        except Exception:
                            shutil.copyfile(str(f), str(target))
                    rendered.append(str(target))
                if rendered:
                    report["pdf_renderer"] = "pdftoppm"
            except Exception as exc:
                report["limitations"].append("pdftoppm failed: %s" % exc)
        else:
            report["limitations"].append("Neither PyMuPDF nor pdftoppm is available; PNG previews were not produced.")
    report["preview_png"] = rendered
    report["png_count"] = len(rendered)
    if rendered:
        report["status"] = "complete"
    else:
        report["status"] = "partial"
        report["limitations"].append("A PDF exists but no PNG preview could be rasterized.")
    # contact sheet when both Pillow and several pages are available
    if HAS_PIL and len(rendered) >= 2:
        try:
            _make_contact_sheet(rendered, pdir / "contact-sheet.png", cols=4)
        except Exception:
            pass
    report["status_detail"] = "PDF and PNG previews rendered" if rendered else "PDF only"
    report["generated_at"] = now_iso()
    save_json(out_dir / "render_report.json", report)
    return report


def _make_contact_sheet(paths, out_path, cols=4, thumb_w=360):
    with Image.open(paths[0]) as im:
        w, h = im.size
    thumb_h = int(round(h * thumb_w / float(w)))
    rows = (len(paths) + cols - 1) // cols
    gap = 12
    sheet = Image.new("RGB", (cols * thumb_w + (cols + 1) * gap, rows * thumb_h + (rows + 1) * gap), (238, 238, 238))
    for i, p in enumerate(paths):
        with Image.open(p) as im:
            im = im.convert("RGB")
            im.thumbnail((thumb_w, thumb_h), Image.LANCZOS)
            x = gap + (i % cols) * (thumb_w + gap)
            y = gap + (i // cols) * (thumb_h + gap)
            sheet.paste(im, (x, y))
    sheet.save(str(out_path), format="PNG")


# ---------------------------------------------------------------------------
# text, numeric and source checks
# ---------------------------------------------------------------------------

_NUM_RE = re.compile(r"(?<![A-Za-z0-9])(\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?([eE][-+]?\d+)?")
_PAGE_RE = re.compile(r"(?:pp?\.?|pages?|第)\s*(\d{1,3})(?:\s*[-–—~至]\s*(\d{1,3}))?", re.I)
_FIG_RE = re.compile(r"((?:(?:Extended\s+Data|Supplementary)\s+)?(?:Figure|Fig\.?|图)\s*[A-Z]?\d+[a-z]?)", re.I)
_TAB_RE = re.compile(r"((?:(?:Extended\s+Data|Supplementary)\s+)?(?:Table|表)\s*[A-Z]?\d+[a-z]?)", re.I)
_SEC_RE = re.compile(r"(?:Sec(?:tion)?\.?|§)\s*(\d+(?:\.\d+)*)", re.I)


def _numbers(text):
    out = []
    for m in _NUM_RE.finditer(str(text or "")):
        raw = (m.group(1) + (m.group(2) or "") + (m.group(3) or "")).replace(",", "")
        try:
            val = float(raw)
        except Exception:
            continue
        out.append({"raw": raw, "value": val, "start": m.start(), "end": m.end()})
    return out


def _number_value_set(text):
    return {item["raw"] for item in _numbers(text)}


def _number_found(raw, value, haystack):
    if isinstance(haystack, str):
        haystack = _number_value_set(haystack)
    if raw in haystack:
        return True
    # tolerate formatting changes such as 0.50 -> 0.5 or 1,000 -> 1000
    for h in haystack:
        try:
            hv = float(h)
        except Exception:
            continue
        if abs(hv - value) <= max(1e-12, abs(value) * 1e-6):
            return True
    return False


def _entity_key(label, kind):
    s = norm_space(label)
    if kind == "figure":
        s = re.sub(r"^(?:(?:Extended\s+Data|Supplementary)\s+)?(?:Figure|Fig\.?|图)\s*", "", s, flags=re.I)
    else:
        s = re.sub(r"^(?:(?:Extended\s+Data|Supplementary)\s+)?(?:Table|表)\s*", "", s, flags=re.I)
    return "%s:%s" % (kind, s.strip().lower())


def _source_checks(plan, extract, manifest):
    issues = []
    page_count = int((extract or {}).get("page_count") or 0)
    known_figs = set()
    known_tabs = set()
    for f in (extract or {}).get("figures", []):
        known_figs.add(_entity_key(f.get("label", ""), "figure"))
    for t in (extract or {}).get("tables", []):
        known_tabs.add(_entity_key(t.get("label", ""), "table"))
    for f in (extract or {}).get("captions", []):
        if f.get("kind") == "figure":
            known_figs.add(_entity_key(f.get("label", ""), "figure"))
        elif f.get("kind") == "table":
            known_tabs.add(_entity_key(f.get("label", ""), "table"))
    rows = []
    for s in manifest.get("slides", []):
        source = s.get("source") or ""
        pages = []
        for m in _PAGE_RE.finditer(source):
            try:
                pages.append(int(m.group(1)))
                if m.group(2):
                    pages.extend(range(int(m.group(1)), int(m.group(2)) + 1))
            except Exception:
                pass
        figs = [_entity_key(m.group(1), "figure") for m in _FIG_RE.finditer(source)]
        tabs = [_entity_key(m.group(1), "table") for m in _TAB_RE.finditer(source)]
        secs = [m.group(1) for m in _SEC_RE.finditer(source)]
        page_ok = True
        for p in pages:
            if page_count and (p < 1 or p > page_count):
                page_ok = False
                issues.append(make_issue("source_page_out_of_range", "error", "Slide %d cites page %d, but the paper has %d pages." % (s["index"], p, page_count), s["index"]))
        fig_ok = True
        for f in figs:
            if known_figs and f not in known_figs:
                fig_ok = False
                issues.append(make_issue("source_figure_unverified", "warning", "Slide %d cites a figure label not found in the extracted caption set." % s["index"], s["index"]))
        tab_ok = True
        for t in tabs:
            if known_tabs and t not in known_tabs:
                tab_ok = False
                issues.append(make_issue("source_table_unverified", "warning", "Slide %d cites a table label not found in the extracted caption set." % s["index"], s["index"]))
        has_anchor = bool(pages or figs or tabs or secs or s.get("figure") or s.get("table"))
        if source and not has_anchor:
            issues.append(make_issue("source_without_anchor", "warning", "Slide %d source has no page/figure/table/section anchor." % s["index"], s["index"]))
        rows.append({
            "slide": s["index"],
            "source": source,
            "pages": pages,
            "pages_in_range": page_ok,
            "figures": figs,
            "figures_verified": fig_ok,
            "tables": tabs,
            "tables_verified": tab_ok,
            "sections": secs,
            "has_anchor": has_anchor,
        })
    return rows, issues


def _numeric_checks(plan, extract, manifest, source_rows=None):
    issues = []
    page_count = int((extract or {}).get("page_count") or 0)
    source_rows = source_rows or manifest.get("source_checks", []) or []
    corpus_parts = []
    for p in (extract or {}).get("pages", []):
        corpus_parts.append(p.get("text", ""))
    for f in (extract or {}).get("figures", []):
        corpus_parts.append(f.get("caption", ""))
    for t in (extract or {}).get("tables", []):
        corpus_parts.append(" ".join(t.get("headers", [])))
        corpus_parts.append(" ".join(" ".join(r) for r in t.get("rows", [])))
    corpus = "\n".join(corpus_parts)
    haystack = _number_value_set(corpus)
    page_texts = {int(p.get("page", i + 1)): p.get("text", "") for i, p in enumerate((extract or {}).get("pages", []))}
    rows = []
    for i, s in enumerate(plan.get("slides", []), 1):
        text_parts = [s.get("title", ""), s.get("claim", "")]
        text_parts.extend(b.get("text", "") for b in s.get("bullets", []))
        if s.get("figure"):
            text_parts.append(s["figure"].get("caption", ""))
        if s.get("table"):
            text_parts.append(s["table"].get("caption", ""))
            text_parts.extend(" ".join(r) for r in s["table"].get("rows", []))
            text_parts.append(" ".join(s["table"].get("headers", [])))
        if s.get("chart"):
            text_parts.append(s["chart"].get("caption", ""))
        text = "\n".join(text_parts)
        src_info = next((r for r in source_rows if r["slide"] == i), {"pages": []})
        cited = sorted(set(p for p in src_info.get("pages", []) if 1 <= p <= page_count))
        cited_text = "\n".join(page_texts.get(p, "") for p in cited)
        cited_hay = _number_value_set(cited_text)
        tokens = []
        for item in _numbers(text):
            found_all = _number_found(item["raw"], item["value"], haystack)
            found_cited = _number_found(item["raw"], item["value"], cited_hay) if cited else None
            tokens.append({
                "value": item["raw"],
                "found_in_paper": found_all,
                "found_in_cited_pages": found_cited,
            })
            if not found_all:
                issues.append(make_issue("numeric_value_not_in_paper", "warning", "Slide %d contains value %s that was not found in the extracted paper text." % (i, item["raw"]), i))
            elif cited and found_cited is False:
                issues.append(make_issue("numeric_value_not_on_cited_pages", "warning", "Slide %d value %s exists in the paper but not on the cited page(s) %s." % (i, item["raw"], cited), i))
        rows.append({"slide": i, "numbers": tokens})
    return rows, issues


# ---------------------------------------------------------------------------
# rendered PDF checks
# ---------------------------------------------------------------------------

def _pdf_text_by_page(pdf_path):
    fitz = _fitz()
    pages = []
    if fitz is not None:
        doc = fitz.open(str(pdf_path))
        for i in range(doc.page_count):
            page = doc.load_page(i)
            data = page.get_text("dict")
            spans = []
            for block in data.get("blocks", []):
                if block.get("type") != 0:
                    continue
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        text = span.get("text", "")
                        if text.strip():
                            spans.append({
                                "text": text,
                                "bbox": [float(x) for x in span.get("bbox", [0, 0, 0, 0])],
                                "size": float(span.get("size", 0)),
                                "font": str(span.get("font", "")),
                            })
            pages.append({"page": i + 1, "text": page.get_text("text"), "spans": spans, "width": float(page.rect.width), "height": float(page.rect.height)})
        doc.close()
    else:
        try:
            from pypdf import PdfReader  # type: ignore
            reader = PdfReader(str(pdf_path))
            for i, page in enumerate(reader.pages):
                pages.append({"page": i + 1, "text": page.extract_text() or "", "spans": [], "width": None, "height": None})
        except Exception:
            pass
    return pages


def _pdf_fonts(pdf_path):
    fitz = _fitz()
    fonts = []
    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
            seen = set()
            for i in range(doc.page_count):
                for item in doc.load_page(i).get_fonts(full=True):
                    name = str(item[3] if len(item) > 3 else item[0])
                    name = re.sub(r"^[A-Z]{6}\+", "", name)
                    if name and name not in seen:
                        seen.add(name)
                        fonts.append(name)
            doc.close()
        except Exception:
            pass
    return fonts


def _clean_font_name(name):
    s = re.sub(r"^[A-Z]{6}\+", "", str(name or ""))
    s = re.sub(r"-(?:Regular|Bold|Italic|BoldItalic|Roman|Medium|Light|Semibold|SemiBold|Black|Thin|Oblique)$", "", s, flags=re.I)
    return re.sub(r"[^a-z0-9\u3400-\u9fff]+", "", s.lower())


_FONT_ALIASES = {
    "arial": ["liberationsans", "arimo", "helvetica", "nimbussans"],
    "calibri": ["carlito", "calibri"],
    "cambria": ["caladea", "cambria"],
    "timesnewroman": ["liberationserif", "tinos", "times", "nimbusromannot"],
    "couriernew": ["liberationmono", "cousine", "courier"],
    "georgia": ["gelasio", "georgia"],
    "helvetica": ["liberationsans", "nimbussans", "arial"],
    "microsoftyahei": ["notosanscjksc", "notosanscjk", "sourcehansans", "wenquanyimicrohei", "microsoftyahei"],
    "simsun": ["notoserifcjksc", "sourcehanserif", "simsun"],
    "simhei": ["notosanscjksc", "sourcehansans", "simhei"],
    "segoeui": ["notosans", "dejavusans", "segoeui"],
    "aptos": ["aptosdisplay", "aptos", "calibri", "carlito"],
}


def _available_fonts():
    exe = find_executable(["fc-list"])
    if not exe:
        return None, None
    try:
        proc = subprocess.run([exe, ":", "family"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=30, text=True, encoding="utf-8", errors="replace")
        if proc.returncode != 0:
            return None, exe
        fams = set()
        for line in proc.stdout.splitlines():
            for part in line.split(","):
                p = part.strip()
                if p:
                    fams.add(p)
        return fams, exe
    except Exception:
        return None, exe


def _requested_fonts(prs, template_info):
    out = []
    theme = (template_info or {}).get("theme") or {}
    texts = []
    try:
        for slide in prs.slides:
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False):
                    texts.append(shape.text)
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        for cell in row.cells:
                            texts.append(cell.text)
    except Exception:
        pass
    has_cjk = is_cjk("\n".join(texts))
    for key in ("major_font", "minor_font"):
        if theme.get(key):
            out.append(theme[key])
    if has_cjk and theme.get("ea_font"):
        out.append(theme["ea_font"])
    for fonts in (theme.get("fonts") or {}).values():
        for key, v in fonts.items():
            if v and (key != "ea" or has_cjk) and key != "cs":
                out.append(v)
    try:
        for slide in prs.slides:
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False):
                    for p in shape.text_frame.paragraphs:
                        for run in p.runs:
                            if run.font.name:
                                out.append(run.font.name)
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        for cell in row.cells:
                            for p in cell.text_frame.paragraphs:
                                for run in p.runs:
                                    if run.font.name:
                                        out.append(run.font.name)
    except Exception:
        pass
    seen = []
    for f in out:
        if f and f not in seen:
            seen.append(f)
    return seen


def _font_checks(prs, template_info, rendered_fonts):
    issues = []
    requested = _requested_fonts(prs, template_info)
    available, available_source = _available_fonts()
    rendered_norm = {_clean_font_name(x): x for x in rendered_fonts}
    rows = []
    for req in requested:
        req_norm = _clean_font_name(req)
        match = None
        for k, v in rendered_norm.items():
            if req_norm and (req_norm == k or req_norm in k or k in req_norm):
                match = v
                break
        status = "present" if match else "unknown"
        if match is None:
            for alias in _FONT_ALIASES.get(req_norm, []):
                for k, v in rendered_norm.items():
                    if alias == k or alias in k or k in alias:
                        match = v
                        status = "metric_compatible_substitute"
                        break
                if match:
                    break
        if match is None:
            status = "not_found_in_rendered_fonts"
        installed = None
        if available is not None:
            installed = any(_clean_font_name(a) == req_norm or _clean_font_name(a) in req_norm for a in available)
        if status == "not_found_in_rendered_fonts":
            issues.append(make_issue("font_substitution", "warning", "Requested font %r was not found in the rendered PDF; a substitute may have been used." % req, None, {"requested": req, "rendered": sorted(rendered_norm.values())}))
        elif status == "metric_compatible_substitute":
            issues.append(make_issue("font_metric_substitute", "info", "Requested font %r is represented by %r, a known metric-compatible substitute." % (req, match), None, {"requested": req, "rendered": match}))
        rows.append({
            "requested": req,
            "rendered_match": match,
            "status": status,
            "installed": installed,
        })
    return rows, rendered_fonts, issues, available, available_source


def _normalise_rect_spans(spans, slide_w, slide_h, page_w, page_h):
    """Convert PDF span bboxes (pt) into slide-inch coordinates."""
    out = []
    for sp in spans:
        x0, y0, x1, y1 = sp["bbox"]
        out.append({
            "text": sp["text"],
            "bbox": [x0 / page_w * slide_w, y0 / page_h * slide_h, x1 / page_w * slide_w, y1 / page_h * slide_h],
            "size": sp["size"] * (72.0 * slide_h / page_h) if page_h else sp["size"],
            "font": sp["font"],
            "raw_bbox_pt": sp["bbox"],
        })
    return out


def _rect_intersection(a, b):
    x0 = max(a[0], b[0])
    y0 = max(a[1], b[1])
    x1 = min(a[2], b[2])
    y1 = min(a[3], b[3])
    return max(0.0, x1 - x0) * max(0.0, y1 - y0)


def _rect_union(rects):
    if not rects:
        return None
    return [min(r[0] for r in rects), min(r[1] for r in rects), max(r[2] for r in rects), max(r[3] for r in rects)]


def _box_to_rect(b):
    if not b:
        return None
    return [float(b["x"]), float(b["y"]), float(b["x"]) + float(b["w"]), float(b["y"]) + float(b["h"])]


def _spatial_checks(manifest, pdf_pages, slide_w, slide_h):
    issues = []
    rows = []
    max_over = 0.0
    if not pdf_pages:
        return rows, issues, {"checked": False, "reason": "no PDF text spans"}
    for s in manifest.get("slides", []):
        idx = s["index"]
        if idx - 1 >= len(pdf_pages):
            issues.append(make_issue("render_page_missing", "error", "Rendered PDF has no page for slide %d." % idx, idx))
            continue
        page = pdf_pages[idx - 1]
        if not page.get("spans"):
            rows.append({"slide": idx, "checked": False, "reason": "no text spans"})
            continue
        spans = _normalise_rect_spans(page["spans"], slide_w, slide_h, page["width"], page["height"])
        targets = []
        for t in s.get("text_targets", []):
            rect = _box_to_rect(t.get("bbox"))
            if rect:
                targets.append({"role": t.get("role"), "text": t.get("text", ""), "rect": rect, "shape_id": t.get("shape_id")})
        static = []
        for st in s.get("template_static_text", []):
            rect = _box_to_rect(st.get("bbox"))
            if rect:
                static.append({"text": st.get("text", ""), "rect": rect})
        # extract outside-page spans
        outside = []
        for sp in spans:
            b = sp["bbox"]
            if b[0] < -0.02 or b[1] < -0.02 or b[2] > slide_w + 0.02 or b[3] > slide_h + 0.02:
                outside.append(sp)
        if outside:
            issues.append(make_issue("text_outside_slide", "error", "Slide %d has rendered text outside the slide boundary." % idx, idx, {"count": len(outside), "text": outside[0]["text"][:80]}))
        # assign each span to the target with greatest overlap
        assigned = {i: [] for i in range(len(targets))}
        orphans = []
        for sp in spans:
            sb = sp["bbox"]
            best_i, best_area = None, 0.0
            for ti, t in enumerate(targets):
                area = _rect_intersection(sb, t["rect"])
                if area > best_area:
                    best_area = area
                    best_i = ti
            if best_i is not None and best_area > 0:
                assigned[best_i].append(sp)
                continue
            # allow known static template text
            norm = norm_match(sp["text"])
            is_static = False
            for st in static:
                if norm and (norm in norm_match(st["text"]) or norm_match(st["text"]) in norm):
                    is_static = True
                    break
            if not is_static:
                orphans.append(sp)
        if orphans:
            # ignore purely numeric page-number glyphs in the bottom strip, which some templates add
            significant = [sp for sp in orphans if not (sp["bbox"][1] > slide_h - 0.5 and re.fullmatch(r"[\d\s/./-]+", sp["text"].strip()))]
            if significant:
                issues.append(make_issue("orphan_rendered_text", "warning", "Slide %d has rendered text outside all planned target boxes." % idx, idx, {"count": len(significant), "text": significant[0]["text"][:100]}))
                for sp in significant[:4]:
                    issues.append(make_issue("orphan_span", "info", "Slide %d orphan text: %r" % (idx, sp["text"][:80]), idx))
        overflow = []
        for ti, t in enumerate(targets):
            collected = assigned[ti]
            if not collected:
                continue
            union = _rect_union([sp["bbox"] for sp in collected])
            if not union:
                continue
            over = {
                "left": max(0.0, t["rect"][0] - union[0]),
                "top": max(0.0, t["rect"][1] - union[1]),
                "right": max(0.0, union[2] - t["rect"][2]),
                "bottom": max(0.0, union[3] - t["rect"][3]),
            }
            # CJK typography allows closing punctuation to hang slightly past
            # the right margin.  Do not report that as a layout overflow.
            if over["right"] > 0.12 and over["right"] <= 0.36 and collected:
                rightmost = max(collected, key=lambda sp: sp["bbox"][2])
                if re.search(r"[。，、；：！？）》」』】]$", rightmost.get("text", "").strip()):
                    over["right"] = 0.0
                    over["hanging_punctuation"] = True
                    union[2] = min(union[2], t["rect"][2])
            over_max = max(over["left"], over["top"], over["right"], over["bottom"])
            max_over = max(max_over, over_max)
            if over_max > 0.12:
                overflow.append({
                    "role": t["role"],
                    "shape_id": t["shape_id"],
                    "text": t["text"][:100],
                    "overflow_in": {k: round(v, 3) for k, v in over.items()},
                    "target_bbox": [round(v, 3) for v in t["rect"]],
                    "text_bbox": [round(v, 3) for v in union],
                })
        # target-vs-target overlap (excluding source line intentionally placed in its own strip)
        overlap_pairs = []
        for i in range(len(targets)):
            for j in range(i + 1, len(targets)):
                a = _rect_intersection(targets[i]["rect"], targets[j]["rect"])
                if a > 0.02:
                    overlap_pairs.append({"a": targets[i]["role"], "b": targets[j]["role"], "area_in2": round(a, 3)})
        if overflow:
            issues.append(make_issue("text_overflow", "error", "Slide %d has text rendered outside its intended placeholder/text box." % idx, idx, overflow))
        if overlap_pairs:
            issues.append(make_issue("target_overlap", "warning", "Slide %d has overlapping planned text boxes." % idx, idx, overlap_pairs))
        sizes = [sp["size"] for sp in spans if sp["size"] > 0]
        rows.append({
            "slide": idx,
            "checked": True,
            "span_count": len(spans),
            "target_count": len(targets),
            "overflow": overflow,
            "max_overflow_in": round(max((max(x["overflow_in"].values()) for x in overflow), default=0.0), 3),
            "orphan_count": len(orphans),
            "overlap_pairs": overlap_pairs,
            "min_font_pt": round(min(sizes), 2) if sizes else None,
            "max_font_pt": round(max(sizes), 2) if sizes else None,
        })
        for x in overflow:
            issues.append(make_issue("overflow_detail", "info", "Slide %d %s overflows by %s in." % (idx, x["role"], max(x["overflow_in"].values())), idx, x))
        if sizes and min(sizes) < 7.0:
            issues.append(make_issue("tiny_text", "warning", "Slide %d contains rendered text at %.1f pt, below a readable 7 pt floor." % (idx, min(sizes)), idx))
    return rows, issues, {"checked": True, "max_overflow_in": round(max_over, 3)}


def _rendered_text_checks(plan, manifest, pdf_pages):
    issues = []
    rows = []
    for i, s in enumerate(plan.get("slides", []), 1):
        if i - 1 >= len(pdf_pages):
            continue
        page_text = norm_match(pdf_pages[i - 1].get("text", ""))
        missing = []
        for t in manifest.get("slides", [])[i - 1].get("text_targets", []):
            role = t.get("role")
            if role == "table":
                continue
            text = t.get("text", "")
            if not text or not text.strip():
                continue
            n = norm_match(text)
            if len(n) < 2:
                continue
            if n not in page_text:
                missing.append({"role": role, "text": text[:160]})
        if s.get("table") and s["table"].get("headers"):
            for cell in s["table"].get("headers", []) + [c for row in s["table"].get("rows", []) for c in row]:
                n = norm_match(cell)
                if len(n) >= 2 and n not in page_text:
                    missing.append({"role": "table_cell", "text": str(cell)[:100]})
        # de-duplicate repeated missing entries
        seen = set()
        unique = []
        for m in missing:
            k = (m["role"], m["text"])
            if k not in seen:
                seen.add(k)
                unique.append(m)
        if unique:
            issues.append(make_issue("rendered_text_missing", "error", "Slide %d: %d text fragment(s) are absent from the rendered PDF (clipping or overflow)." % (i, len(unique)), i, unique[:8]))
        rows.append({"slide": i, "checked": True, "missing_count": len(unique), "missing": unique[:20]})
    return rows, issues


_PROMPT_TEXT_RE = re.compile(
    r"(?i)(click to (?:add|edit|insert)|单击此处|点击此处|单击以|添加文本|编辑母版|"
    r"type (?:text|a title)|text placeholder|‹#›)")


def _shape_rect(shape):
    try:
        x = float(shape.left) / 914400.0
        y = float(shape.top) / 914400.0
        return [x, y, x + float(shape.width) / 914400.0, y + float(shape.height) / 914400.0]
    except Exception:
        return None


def _shape_has_payload(shape):
    try:
        xml = shape._element
        if xml.findall(".//" + qn("a:blip")):
            return True
        if getattr(shape, "has_chart", False) or getattr(shape, "has_table", False):
            return True
        if xml.findall(".//" + qn("a:tbl")):
            return True
    except Exception:
        pass
    return False


def _quality_checks(prs, manifest, issues):
    """Check prompt-text residue, empty placeholders, caption placement and overlaps."""
    empty, prompts, caption_issues, image_text_overlaps, rows = [], [], [], [], []
    for i, slide in enumerate(prs.slides, 1):
        pics, tables, charts, caps, texts, strips = [], [], [], [], [], []
        for shape in slide.shapes:
            name = getattr(shape, "name", "") or ""
            rect = _shape_rect(shape)
            if rect is None:
                continue
            text = ""
            if getattr(shape, "has_text_frame", False):
                text = (shape.text_frame.text or "").strip()
            if text and _PROMPT_TEXT_RE.search(text):
                prompts.append({"slide": i, "shape": name, "text": text[:100]})
                issues.append(make_issue(
                    "prompt_text_residue", "error",
                    "Slide %d still contains template prompt text in %r: %r." % (i, name, text[:60]), i))
            is_ph = bool(getattr(shape, "is_placeholder", False))
            if is_ph and not text and not _shape_has_payload(shape):
                try:
                    ptype = str(shape.placeholder_format.type)
                except Exception:
                    ptype = "?"
                empty.append({"slide": i, "shape": name, "type": ptype})
                issues.append(make_issue(
                    "empty_placeholder_residue", "warning",
                    "Slide %d still has an empty placeholder %r (%s)." % (i, name, ptype), i))
            if name in ("SourceLocator", "PageNumber"):
                strips.append((name, rect))
                continue
            if getattr(shape, "has_table", False):
                tables.append((name, rect))
            elif getattr(shape, "has_chart", False):
                charts.append((name, rect))
            elif hasattr(shape, "image") or "PICTURE" in str(getattr(shape, "shape_type", "")):
                pics.append((name, rect))
            if name in ("FigureCaption", "TableCaption", "ChartCaption"):
                caps.append((name, rect, text))
            elif text:
                texts.append((name, rect))
        # captions must sit below their visual and must not overlap it
        for cname, crect, ctext in caps:
            if cname == "FigureCaption":
                pool = pics
            elif cname == "TableCaption":
                pool = tables
            else:
                pool = charts
            cap_area = max(0.0001, (crect[2] - crect[0]) * (crect[3] - crect[1]))
            for vname, vrect in pool:
                ix = max(0.0, min(crect[2], vrect[2]) - max(crect[0], vrect[0]))
                iy = max(0.0, min(crect[3], vrect[3]) - max(crect[1], vrect[1]))
                area = ix * iy
                if area > 0.01 or (area / cap_area) > 0.05:
                    caption_issues.append({"slide": i, "caption": cname, "visual": vname,
                                           "problem": "overlap", "area_in2": round(area, 3)})
                    issues.append(make_issue(
                        "caption_overlaps_visual", "error",
                        "Slide %d %s overlaps its %s." % (i, cname, vname), i))
                elif crect[1] < vrect[3] - 0.05:
                    caption_issues.append({"slide": i, "caption": cname, "visual": vname,
                                           "problem": "not_below", "caption_top": round(crect[1], 3),
                                           "visual_bottom": round(vrect[3], 3)})
                    issues.append(make_issue(
                        "caption_not_below_visual", "error",
                        "Slide %d %s is not placed below its %s." % (i, cname, vname), i))
            for sname, srect in strips:
                ix = max(0.0, min(crect[2], srect[2]) - max(crect[0], srect[0]))
                iy = max(0.0, min(crect[3], srect[3]) - max(crect[1], srect[1]))
                if ix * iy > 0.01:
                    caption_issues.append({"slide": i, "caption": cname, "visual": sname,
                                           "problem": "overlap_footer", "area_in2": round(ix * iy, 3)})
                    issues.append(make_issue(
                        "caption_overlaps_footer", "error",
                        "Slide %d %s overlaps the %s strip." % (i, cname, sname), i))
        for pname, prect in pics:
            for tname, trect in texts:
                ix = max(0.0, min(prect[2], trect[2]) - max(prect[0], trect[0]))
                iy = max(0.0, min(prect[3], trect[3]) - max(prect[1], trect[1]))
                if ix * iy > 0.02:
                    image_text_overlaps.append({"slide": i, "image": pname, "text": tname,
                                                "area_in2": round(ix * iy, 3)})
                    issues.append(make_issue(
                        "image_text_overlap", "warning",
                        "Slide %d image %r overlaps text box %r." % (i, pname, tname), i))
        rows.append({"slide": i, "empty_placeholders": len(empty), "prompt_text": len(prompts),
                     "caption_issues": len(caption_issues), "image_text_overlaps": len(image_text_overlaps)})
    summary = {
        "checked": True,
        "slides_checked": len(rows),
        "empty_placeholders": empty,
        "empty_placeholder_count": len(empty),
        "prompt_text": prompts,
        "prompt_text_count": len(prompts),
        "caption_issues": caption_issues,
        "caption_issue_count": len(caption_issues),
        "image_text_overlaps": image_text_overlaps,
        "image_text_overlap_count": len(image_text_overlaps),
    }
    return rows, summary


# ---------------------------------------------------------------------------
# deck inspection
# ---------------------------------------------------------------------------

def _placeholder_direct_format(prs):
    """Separate fit-only size overrides from font/colour/bold style overrides."""
    size_only = 0
    style_overrides = 0
    examples = []
    size_examples = []
    for si, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            if not getattr(shape, "is_placeholder", False) or not getattr(shape, "has_text_frame", False):
                continue
            for p in shape.text_frame.paragraphs:
                for run in p.runs:
                    rpr = run._r.rPr
                    if rpr is None:
                        continue
                    attrs = dict(rpr.attrib)
                    children = [c.tag.split("}")[-1] for c in list(rpr)]
                    style_related = attrs.get("b") or attrs.get("i") or attrs.get("u") or any(c in ("solidFill", "latin", "ea", "cs") for c in children)
                    has_size = bool(attrs.get("sz"))
                    if style_related:
                        style_overrides += 1
                        if len(examples) < 8:
                            examples.append({"slide": si, "shape": shape.name, "text": run.text[:80], "attrs": attrs, "children": children})
                    elif has_size:
                        size_only += 1
                        if len(size_examples) < 8:
                            size_examples.append({"slide": si, "shape": shape.name, "text": run.text[:60], "size": attrs.get("sz")})
    return {"size_only_runs": size_only, "style_override_runs": style_overrides, "style_examples": examples, "size_examples": size_examples}


def _image_integrity(manifest):
    issues = []
    rows = []
    sw = float(manifest.get("slide_width_in") or 0)
    sh = float(manifest.get("slide_height_in") or 0)
    for s in manifest.get("slides", []):
        for im in s.get("images", []):
            b = im.get("bbox") or {}
            crop = im.get("crop") or {}
            native = im.get("native_px")
            crop_max = max([float(crop.get(k, 0) or 0) for k in ("left", "right", "top", "bottom")] or [0])
            distorted = False
            ratio_native = None
            ratio_display = None
            if native and native[0] and native[1] and b.get("w") and b.get("h"):
                ratio_native = native[0] / float(native[1])
                ratio_display = float(b["w"]) / float(b["h"])
                # account for crop
                cw = 1.0 - float(crop.get("left", 0)) - float(crop.get("right", 0))
                ch = 1.0 - float(crop.get("top", 0)) - float(crop.get("bottom", 0))
                if cw > 0 and ch > 0:
                    ratio_native = ratio_native * cw / ch
                distorted = abs(ratio_display - ratio_native) / max(ratio_native, 1e-9) > 0.035
            out_of_bounds = False
            if b and sw and sh:
                out_of_bounds = b.get("x", 0) < -0.02 or b.get("y", 0) < -0.02 or b.get("x", 0) + b.get("w", 0) > sw + 0.02 or b.get("y", 0) + b.get("h", 0) > sh + 0.02
            if crop_max > 0.005:
                issues.append(make_issue("image_cropped", "error", "Slide %d image has a non-zero crop (%.3f)." % (s["index"], crop_max), s["index"], im))
            if distorted:
                issues.append(make_issue("image_distorted", "error", "Slide %d image aspect ratio differs from the source image." % s["index"], s["index"], im))
            if out_of_bounds:
                issues.append(make_issue("image_outside_slide", "error", "Slide %d image lies outside the slide boundary." % s["index"], s["index"], im))
            rows.append({
                "slide": s["index"],
                "bbox": b,
                "crop_max": crop_max,
                "aspect_ratio_native": round(ratio_native, 4) if ratio_native else None,
                "aspect_ratio_display": round(ratio_display, 4) if ratio_display else None,
                "distorted": distorted,
                "out_of_bounds": out_of_bounds,
            })
    return rows, issues


# ---------------------------------------------------------------------------
# audit
# ---------------------------------------------------------------------------

def _source_locator_present(manifest):
    issues = []
    rows = []
    for s in manifest.get("slides", []):
        present = any(t.get("role") == "source_locator" for t in s.get("text_targets", []))
        if not s.get("source"):
            issues.append(make_issue("missing_source", "error", "Slide %d has no source locator." % s["index"], s["index"]))
        elif not present:
            issues.append(make_issue("source_not_visible", "error", "Slide %d has a source string but no visible source shape." % s["index"], s["index"]))
        rows.append({"slide": s["index"], "source": s.get("source", ""), "visible": present})
    return rows, issues


def _notes_checks(plan, manifest):
    issues = []
    rows = []
    for i, s in enumerate(plan.get("slides", []), 1):
        notes = (s.get("notes") or "").strip()
        body_text = " ".join([s.get("title", ""), s.get("claim", "")] + [b.get("text", "") for b in s.get("bullets", [])])
        tokens_notes = set(re.findall(r"[\w\u3400-\u9fff]+", notes.lower()))
        tokens_body = set(re.findall(r"[\w\u3400-\u9fff]+", body_text.lower()))
        jaccard = 0.0
        if tokens_notes and tokens_body:
            jaccard = len(tokens_notes & tokens_body) / float(len(tokens_notes | tokens_body))
        auto = any(x.get("code") == "missing_notes" and x.get("slide") == i for x in manifest.get("issues", []))
        if not notes:
            issues.append(make_issue("notes_missing", "error", "Slide %d has no speaker notes." % i, i))
        elif len(notes) < 35:
            issues.append(make_issue("notes_too_short", "warning", "Slide %d speaker notes are shorter than 35 characters." % i, i))
        if auto:
            issues.append(make_issue("notes_auto_generated", "error", "Slide %d uses generic auto-generated notes; write page-specific guidance." % i, i))
        if jaccard > 0.84 and len(notes) > 30:
            issues.append(make_issue("notes_repeat_slide", "warning", "Slide %d notes overlap heavily with the slide text (token Jaccard %.2f)." % (i, jaccard), i))
        rows.append({"slide": i, "chars": len(notes), "auto": auto, "jaccard_with_slide": round(jaccard, 3)})
    return rows, issues


def _count_check(plan, manifest, inputs):
    constraints = (inputs or {}).get("constraints") or {}
    actual = manifest.get("slide_count")
    exact = constraints.get("slide_count")
    mx = constraints.get("max_slides")
    mn = constraints.get("min_slides")
    declared = (plan.get("meta") or {}).get("slide_count")
    ok = True
    issues = []
    if exact is not None and actual != int(exact):
        ok = False
        issues.append(make_issue("slide_count_mismatch", "error", "Plan has %d slides but the task requires exactly %d." % (actual, int(exact))))
    if mx is not None and actual > int(mx):
        ok = False
        issues.append(make_issue("slide_count_over_max", "error", "Plan has %d slides, above the %d-slide limit." % (actual, int(mx))))
    if mn is not None and actual < int(mn):
        ok = False
        issues.append(make_issue("slide_count_below_min", "error", "Plan has %d slides, below the %d-slide minimum." % (actual, int(mn))))
    if exact is None and mx is None and mn is None and declared is not None:
        try:
            if int(declared) != actual:
                ok = False
                issues.append(make_issue("declared_slide_count_mismatch", "error", "meta.slide_count=%s but the plan contains %d slides." % (declared, actual)))
        except Exception:
            pass
    return {"actual": actual, "required": exact, "min": mn, "max": mx, "declared": declared, "pass": ok}, issues


def audit_deck(plan_path, pptx_path, work, out_dir, template_path=None, render_report=None, extras=None, extra_issues=None, chart_entries=None, latest_diff_path=None):
    work = Path(work).resolve()
    out_dir = ensure_dir(out_dir)
    issues = []
    if extra_issues:
        issues.extend([x for x in extra_issues if isinstance(x, dict)])
    plan = load_json(plan_path) or {}
    manifest = load_json(out_dir / "build_manifest.json") or {}
    if not manifest:
        # allow auditing a rebuilt deck whose manifest sits next to the plan
        manifest = load_json(work / "build_manifest.json") or {}
    if isinstance(manifest.get("normalized_plan"), dict):
        plan = manifest["normalized_plan"]
    extract = load_json(work / "extract.json", {}) or {}
    inputs = load_json(work / "inputs.json", {}) or {}
    prepared = load_json(work / "prepared.json", {}) or {}
    template_info = load_json(work / "template.json", {}) or {}
    if render_report is None:
        render_report = load_json(out_dir / "render_report.json", {}) or {}
    if not manifest:
        issues.append(make_issue("build_manifest_missing", "error", "build_manifest.json was not found; structural checks are limited."))
    if not HAS_PPTX:
        issues.append(make_issue("python_pptx_missing", "error", "python-pptx is not available; the .pptx cannot be independently opened."))
        prs = None
    else:
        try:
            prs = Presentation(str(pptx_path))
        except Exception as exc:
            issues.append(make_issue("pptx_open_failed", "error", "The .pptx cannot be opened: %s" % exc))
            prs = None
    if prs is None:
        result = _assemble_result(plan, manifest, extract, inputs, prepared, template_info, render_report, out_dir, pptx_path, template_path, issues, [], {}, extras=extras)
        save_json(out_dir / "qa_report.json", {"status": "failed", "issues": issues})
        save_json(out_dir / "result.json", result)
        return {"status": "failed", "issues": issues, "result": result}

    # basic count and files
    count_info, count_issues = _count_check(plan, manifest, inputs)
    issues.extend(count_issues)
    # template integrity
    t_used = bool((manifest.get("template") or {}).get("used"))
    t_fallback = bool((manifest.get("template") or {}).get("fallback"))
    template_checks = {
        "used": t_used,
        "fallback": t_fallback,
        "path": (manifest.get("template") or {}).get("path"),
        "sha256": (manifest.get("template") or {}).get("sha256"),
        "masters": len(prs.slide_masters),
        "layouts": len(prs.slide_layouts),
        "parts_checked": 0,
        "parts_unchanged": 0,
        "modified_parts": [],
    }
    if t_used:
        in_h = (manifest.get("template") or {}).get("input_part_hashes") or {}
        out_h = (manifest.get("template") or {}).get("output_part_hashes") or {}
        for part, digest in in_h.items():
            template_checks["parts_checked"] += 1
            if out_h.get(part) == digest:
                template_checks["parts_unchanged"] += 1
            else:
                template_checks["modified_parts"].append(part)
        if template_checks["modified_parts"]:
            issues.append(make_issue("template_parts_modified", "error", "Template master/layout/theme parts changed during the build: %s" % ", ".join(template_checks["modified_parts"][:6]), None, template_checks["modified_parts"]))
        else:
            issues.append(make_issue("template_parts_intact", "info", "Template master/layout/theme parts are byte-identical to the input."))
    else:
        issues.append(make_issue("template_fallback", "error", "No usable template was applied; the deck used the built-in fallback layout."))
    # slide size must match the inspected template/reference
    try:
        tsz = (template_info or {}).get("slide_size") or {}
        if tsz.get("width_in") and tsz.get("height_in"):
            aw = float(prs.slide_width) / 914400.0
            ah = float(prs.slide_height) / 914400.0
            if abs(aw - float(tsz["width_in"])) > 0.02 or abs(ah - float(tsz["height_in"])) > 0.02:
                issues.append(make_issue("template_slide_size_changed", "error", "Slide size %.3f x %.3f differs from the template %.3f x %.3f." % (aw, ah, float(tsz["width_in"]), float(tsz["height_in"]))))
            else:
                issues.append(make_issue("template_slide_size_intact", "info", "Slide size matches the template (%.3f x %.3f in)." % (aw, ah)))
    except Exception:
        pass
    # placeholder usage
    placeholder_rows = []
    placeholder_missing = 0
    for s in manifest.get("slides", []):
        phs = s.get("placeholder_inventory", [])
        titles = [p for p in phs if p["type"] in ("TITLE", "CENTER_TITLE")]
        bodies = [p for p in phs if p["type"] in ("BODY", "OBJECT", "SUBTITLE", "VERTICAL_BODY")]
        filled = [p for p in phs if p.get("filled")]
        edit_mode_slide = bool(manifest.get("edit_mode"))
        if not titles:
            placeholder_missing += 1
            issues.append(make_issue("no_title_placeholder", "warning" if edit_mode_slide else "error", "Slide %d has no title placeholder." % s["index"], s["index"]))
        if not filled:
            placeholder_missing += 1
            issues.append(make_issue("no_filled_placeholder", "warning" if edit_mode_slide else "error", "Slide %d has no filled placeholder." % s["index"], s["index"]))
        placeholder_rows.append({
            "slide": s["index"],
            "layout": s["layout"],
            "placeholders": len(phs),
            "titles": len(titles),
            "content": len(bodies),
            "filled": len(filled),
            "layout_was_fallback": s.get("layout_was_fallback"),
        })
    direct = _placeholder_direct_format(prs)
    direct_count = direct["style_override_runs"]
    direct_examples = direct["style_examples"]
    if direct_count:
        issues.append(make_issue("placeholder_direct_format", "warning", "%d placeholder run(s) carry explicit font/colour/bold formatting; the template style may be overridden." % direct_count, None, direct_examples))
    else:
        issues.append(make_issue("placeholder_style_inherited", "info", "No explicit font-family, colour or bold formatting was found inside inherited placeholders."))
    if direct.get("size_only_runs"):
        issues.append(make_issue("font_size_fit", "info", "%d placeholder run(s) use a fitted point size (size only; theme font/colour inherited)." % direct["size_only_runs"], None, direct.get("size_examples")))
    # source checks
    source_rows, source_issues = _source_checks(plan, extract, manifest)
    issues.extend(source_issues)
    locator_rows, locator_issues = _source_locator_present(manifest)
    issues.extend(locator_issues)
    # notes
    notes_rows, notes_issues = _notes_checks(plan, manifest)
    issues.extend(notes_issues)
    # numeric
    numeric_rows, numeric_issues = _numeric_checks(plan, extract, manifest, source_rows)
    issues.extend(numeric_issues)
    # images
    image_rows, image_issues = _image_integrity(manifest)
    issues.extend(image_issues)
    figure_label_rows = []
    for i, s in enumerate(plan.get("slides", []), 1):
        fig = s.get("figure")
        if not fig:
            continue
        b = manifest.get("slides", [])[i - 1] if i - 1 < len(manifest.get("slides", [])) else {}
        visible = " ".join(t.get("text", "") for t in b.get("text_targets", []))
        ftype = (fig.get("type") or "").lower()
        schematic = ftype in ("schematic", "diagram", "conceptual", "workflow")
        schematic_labeled = bool(re.search(r"schematic|示意|非数据|not data", visible, re.I)) if schematic else None
        cited = (fig.get("provenance") or "").lower() == "cited"
        cited_labeled = bool(re.search(r"cited|adapted|reproduced|引自|转引", visible, re.I)) if cited else None
        if schematic and not schematic_labeled:
            issues.append(make_issue("schematic_not_labeled", "error", "Slide %d uses a schematic/conceptual figure without a visible non-data label." % i, i))
        if cited and not cited_labeled:
            issues.append(make_issue("cited_figure_not_labeled", "warning", "Slide %d uses a cited figure without a visible provenance label." % i, i))
        if not b.get("has_figure_shape"):
            issues.append(make_issue("figure_missing_from_deck", "error", "Slide %d has a figure in the plan but no figure shape in the deck." % i, i))
        figure_label_rows.append({
            "slide": i,
            "label": fig.get("label"),
            "type": ftype,
            "provenance": fig.get("provenance"),
            "schematic_labeled": schematic_labeled,
            "cited_labeled": cited_labeled,
            "has_shape": bool(b.get("has_figure_shape")),
        })
    for bi in manifest.get("issues", []):
        if bi.get("code") in ("missing_figure", "picture_insert_failed", "figure_too_small"):
            issues.append(make_issue(bi.get("code"), "error", bi.get("message", ""), bi.get("slide")))
        elif bi.get("severity") in ("warning", "error") and bi.get("code") not in (
            "missing_source", "missing_notes", "missing_claim", "missing_title", "source_derived",
            "layout_not_found", "no_title_placeholder", "no_body_placeholder", "no_subtitle_placeholder",
        ):
            dummy = make_issue(bi.get("code"), bi.get("severity"), bi.get("message", ""), bi.get("slide"))
            if not any(x.get("code") == dummy["code"] and x.get("slide") == dummy.get("slide") for x in issues):
                issues.append(dummy)
    # a figure path referenced but missing is an error, not just a warning
    for s in manifest.get("slides", []):
        if (s.get("figure") or {}).get("path") and not s.get("has_figure_shape"):
            issues.append(make_issue("figure_not_rendered", "error", "Slide %d declares a figure path but it was not rendered." % s["index"], s["index"]))
    # charts: native, data-bound, labels/captions/units consistent
    chart_rows = []
    if chart_entries is None:
        cm = load_json(out_dir / "chart_manifest.json", {}) or {}
        chart_entries = cm.get("charts") if isinstance(cm, dict) else None
        if not chart_entries and (out_dir / "deck.pptx").exists() and HAS_PPTX:
            try:
                chart_entries = extract_deck_charts(out_dir / "deck.pptx")
            except Exception:
                chart_entries = []
    chart_entries = chart_entries or []
    for i, s in enumerate(plan.get("slides", []), 1):
        if s.get("chart") and i - 1 < len(manifest.get("slides", [])) and not manifest["slides"][i - 1].get("has_chart_shape"):
            issues.append(make_issue("chart_missing_from_deck", "error", "Slide %d declares a chart but no native chart shape exists in the deck." % i, i))
    try:
        chart_rows, chart_issues = chart_checks(chart_entries, plan, extract, work, inputs, manifest, issues=[])
    except Exception as exc:
        chart_rows, chart_issues = [], [make_issue("chart_check_failed", "error", "Chart audit failed: %s" % exc)]
    issues.extend(chart_issues)

    # structural quality: prompt text, empty placeholders, caption placement
    quality_rows, quality_summary = _quality_checks(prs, manifest, issues)

    # rendered PDF checks
    pdf_path = Path(render_report.get("preview_pdf", out_dir / "preview.pdf"))
    render_status = render_report.get("status", "not_run")
    rendered_text_rows = []
    spatial_rows = []
    spatial_summary = {"checked": False, "reason": "render not available"}
    rendered_fonts = []
    font_rows = []
    font_available = None
    font_available_source = None
    pdf_pages = []
    if not render_report:
        issues.append(make_issue("render_report_missing", "error", "render_report.json is missing; the deck was not rendered."))
    if render_status in ("complete", "partial") and pdf_path.exists():
        pdf_pages = _pdf_text_by_page(pdf_path)
        if not pdf_pages:
            issues.append(make_issue("render_text_unreadable", "error", "The PDF exists but its text layer could not be read."))
        else:
            if render_report.get("pdf_page_count") is not None and int(render_report["pdf_page_count"]) != len(prs.slides):
                issues.append(make_issue("render_page_count_mismatch", "error", "Rendered PDF has %s pages but the deck has %d slides." % (render_report["pdf_page_count"], len(prs.slides))))
            rendered_text_rows, text_issues = _rendered_text_checks(plan, manifest, pdf_pages)
            issues.extend(text_issues)
            spatial_rows, spatial_issues, spatial_summary = _spatial_checks(manifest, pdf_pages, float(manifest.get("slide_width_in") or 0), float(manifest.get("slide_height_in") or 0))
            issues.extend(spatial_issues)
        rendered_fonts = _pdf_fonts(pdf_path)
        font_rows, rendered_fonts, font_issues, font_available, font_available_source = _font_checks(prs, template_info, rendered_fonts)
        issues.extend(font_issues)
    else:
        issues.append(make_issue("render_unavailable", "error", "No rendered PDF is available; render/overflow/font checks could not run."))
    # png count
    png_count = int(render_report.get("png_count") or 0)
    if render_status in ("complete", "partial") and png_count < len(prs.slides):
        issues.append(make_issue("preview_png_incomplete", "error", "Only %d of %d slide PNG previews were produced." % (png_count, len(prs.slides))))

    checks = {
        "slide_count": count_info,
        "template": template_checks,
        "placeholders": {"rows": placeholder_rows, "direct_format_runs": direct_count, "size_only_runs": direct.get("size_only_runs", 0)},
        "sources": source_rows,
        "source_locators": locator_rows,
        "notes": notes_rows,
        "numeric": numeric_rows,
        "images": image_rows,
        "figure_labels": figure_label_rows,
        "charts": {"rows": chart_rows, "count": len(chart_entries)},
        "rendered_text": rendered_text_rows,
        "spatial": {"rows": spatial_rows, "summary": spatial_summary, "pdf_available": bool(pdf_pages)},
        "quality": {"rows": quality_rows, "summary": quality_summary},
        "fonts": {
            "requested": _requested_fonts(prs, template_info),
            "rendered": rendered_fonts,
            "checks": font_rows,
            "available_fonts": bool(font_available) if font_available is not None else None,
            "available_source": font_available_source,
        },
    }
    # hard errors are those that make the artifact not deliverable as claimed
    hard_codes = {
        "missing_source", "source_page_out_of_range", "notes_missing", "notes_auto_generated",
        "slide_count_mismatch", "slide_count_over_max", "slide_count_below_min",
        "template_parts_modified", "template_fallback", "no_title_placeholder",
        "text_overflow", "rendered_text_missing", "render_unavailable", "render_page_count_mismatch",
        "image_cropped", "image_distorted", "image_outside_slide", "pptx_open_failed",
        "preview_png_incomplete", "no_template_placeholder",
        "chart_data_empty", "chart_values_not_in_source", "chart_file_values_mismatch",
        "chart_unbound_source", "chart_missing_from_deck", "chart_not_native",
        "template_parts_modified_during_edit", "edit_isolation_failed", "deliverable_missing",
        "slide_size_modified", "template_slide_size_changed",
    }
    hard = [x for x in issues if x.get("severity") == "error" or x.get("code") in hard_codes]
    # explicit error severity is authoritative; warnings remain visible but do not downgrade complete
    hard = [x for x in hard if x.get("severity") == "error" or x.get("severity") == "critical"]
    extract_partial = (extract.get("status") not in (None, "complete"))
    if extract_partial:
        issues.append(make_issue("extraction_partial", "warning", "Paper extraction status is %s; figure/table coverage or text layout is limited." % extract.get("status")))
    status = "partial" if (hard or extract_partial) else "complete"
    qa = {
        "schema": "tfit-qa/1.0",
        "created_at": now_iso(),
        "status": status,
        "hard_issue_count": len(hard),
        "extraction_status": extract.get("status"),
        "warning_count": len([x for x in issues if x.get("severity") == "warning"]),
        "checks": checks,
        "issues": issues,
        "summary": _qa_summary(issues, status, len(prs.slides)),
    }
    save_json(out_dir / "qa_report.json", qa)
    result = _assemble_result(plan, manifest, extract, inputs, prepared, template_info, render_report, out_dir, pptx_path, template_path, issues, rendered_fonts, checks, status=status, qa=qa, hard=hard, extras=extras)
    save_json(out_dir / "result.json", result)
    return qa


def _qa_summary(issues, status, slides):
    errors = [x for x in issues if x.get("severity") == "error"]
    warns = [x for x in issues if x.get("severity") == "warning"]
    return {
        "status": status,
        "slides": slides,
        "errors": len(errors),
        "warnings": len(warns),
        "top_errors": [x.get("message") for x in errors[:5]],
        "top_warnings": [x.get("message") for x in warns[:5]],
    }


# ---------------------------------------------------------------------------
# result and output_contract bridge
# ---------------------------------------------------------------------------

def _contract_field_names(contract):
    names = []
    meta = {"description", "type", "version", "title", "required_flag", "required", "additionalproperties"}

    def add_name(x):
        if isinstance(x, str) and x.strip():
            names.append(x.strip())

    if contract is None:
        return []
    if isinstance(contract, str):
        s = contract.strip()
        try:
            return _contract_field_names(json.loads(s))
        except Exception:
            pass
        for n in re.findall(r"`([A-Za-z_][A-Za-z0-9_]*)`", s):
            add_name(n)
        return list(dict.fromkeys(names))
    if isinstance(contract, list):
        for item in contract:
            if isinstance(item, str):
                add_name(item)
            elif isinstance(item, dict):
                for k in ("name", "field", "key", "id"):
                    if isinstance(item.get(k), str):
                        add_name(item[k])
                        break
        return list(dict.fromkeys(names))
    if isinstance(contract, dict):
        for key in ("fields", "properties", "schema", "output_contract", "contract", "required_fields", "required"):
            sub = contract.get(key)
            if isinstance(sub, list):
                for item in sub:
                    if isinstance(item, str):
                        add_name(item)
                    elif isinstance(item, dict):
                        for k in ("name", "field", "key", "id"):
                            if isinstance(item.get(k), str):
                                add_name(item[k])
                                break
            elif isinstance(sub, dict):
                for k in sub.keys():
                    add_name(k)
            if names:
                break
        if not names:
            for k in contract.keys():
                if k not in meta:
                    add_name(k)
        return list(dict.fromkeys(names))
    return []


def _contract_schema(contract, name):
    if isinstance(contract, dict):
        for container in ("fields", "properties", "schema", "output_contract"):
            sub = contract.get(container)
            if isinstance(sub, dict) and isinstance(sub.get(name), dict):
                return sub[name]
            if isinstance(sub, list):
                for item in sub:
                    if isinstance(item, dict) and item.get("name") == name:
                        return item
        if isinstance(contract.get(name), dict):
            return contract[name]
    return None


def _norm_field(name):
    return re.sub(r"[^a-z0-9\u3400-\u9fff]+", "", str(name).lower())


def _contract_value(name, result, schema):
    n = _norm_field(name)
    outputs = result.get("outputs") or {}
    qa = result.get("qa") or {}
    render = result.get("render") or {}
    slides = result.get("slides") or []
    if n in ("caseid", "案例编号", "编号"):
        return result.get("case_id"), "case_id"
    if n in ("status", "状态"):
        return result.get("status"), "status"
    if n in ("summary", "摘要"):
        return result.get("summary"), "summary"
    if "gold" in n or (("page" in n or "slide" in n) and "spec" in n) or "页级金标准" in name or "金标准" in name:
        return result.get("page_specs_path"), "page_specs_path"
    if "来源" in name and ("定位" in name or "locator" in n):
        return [{"slide": s.get("slide"), "source": s.get("source")} for s in slides], "source_locators"
    if ("演示文件" in name or "幻灯片" in name) and "文件" in name:
        return result.get("deck_path"), "deck_path"
    if "结果文件" in name or name in ("结果", "result"):
        return outputs.get("result_json"), "result_json"
    if any(k in n for k in ("pptx", "deck", "presentation", "slidesfile", "演示文稿", "幻灯片文件", "幻灯片")):
        if any(k in n for k in ("path", "file", "路径", "文件")) or n in ("pptx", "deck", "presentation"):
            return result.get("deck_path") or outputs.get("deck_pptx"), "deck_path"
        if any(k in n for k in ("count", "number", "数量", "页数")):
            return result.get("slide_count"), "slide_count"
    if "speaker" in n or "notes" in n or "讲稿" in n or "备注" in n:
        if any(k in n for k in ("path", "file", "路径", "文件")):
            return result.get("speaker_notes_path") or outputs.get("speaker_notes"), "speaker_notes_path"
        return result.get("speaker_notes_path") or outputs.get("speaker_notes"), "speaker_notes_path"
    if "evidence" in n or "citation" in n or "sourcemap" in n or "mapping" in n or "证据" in n or "引用" in n:
        if any(k in n for k in ("path", "file", "路径", "文件")) or n in ("evidence_map", "source_map", "mapping"):
            return result.get("evidence_map_path") or outputs.get("evidence_map_csv"), "evidence_map_path"
        if any(k in n for k in ("slide", "page", "页")) and "map" not in n:
            return slides, "slides_evidence"
        return result.get("evidence_map_path") or outputs.get("evidence_map_csv"), "evidence_map_path"
    if "source" in n and "locator" in n:
        return [{"slide": s.get("slide"), "source": s.get("source")} for s in slides], "source_locators"
    if n in ("outputfile", "outputfilename", "pptxfilename", "deckfilename", "演示文稿文件"):
        return result.get("deck_path"), "deck_path"
    if "preview" in n or "render" in n or "渲染" in n or "预览" in n:
        if n.endswith("dir") or n.endswith("directory"):
            return result.get("preview_png_dir"), "preview_png_dir"
        if any(k in n for k in ("png", "image", "图片", "图像")):
            return result.get("preview_png") or [], "preview_png"
        if any(k in n for k in ("pdf", "path", "file", "路径", "文件")) or n in ("render", "preview"):
            return result.get("preview_pdf") or render.get("preview_pdf"), "preview_pdf"
        return render, "render_report"
    if "font" in n or "字体" in n:
        return (qa.get("checks") or {}).get("fonts") or {}, "fonts"
    if "overflow" in n or "溢出" in n:
        return (qa.get("checks") or {}).get("spatial") or {}, "overflow"
    if "numeric" in n or "数值" in n:
        return (qa.get("checks") or {}).get("numeric") or [], "numeric"
    if "template" in n or "模板" in n:
        if any(k in n for k in ("sha", "hash")):
            return (result.get("template") or {}).get("sha256"), "template_sha"
        if any(k in n for k in ("used", "applied", "是否")):
            return (result.get("template") or {}).get("used"), "template_used"
        return result.get("template") or {}, "template"
    if "qa" in n or "audit" in n or "check" in n or "自检" in n or "检查" in n:
        return qa, "qa"
    if n in ("slides", "pages") and isinstance(schema, dict) and str(schema.get("type", "")).lower() in ("array", "object"):
        return slides, "slides"
    if "outline" in n or n == "plan":
        return outputs.get("outline") or result.get("outline_path"), "outline"
    if "slidecount" in n or "pagecount" in n or "numslides" in n or n in ("slides", "pages") or "页数" in n:
        return result.get("slide_count"), "slide_count"
    if "slide" in n or "page" in n or "页面" in n:
        return slides, "slides"
    if "uncertain" in n or "limitation" in n or "不确定" in n or "限制" in n:
        return result.get("uncertainty") if "uncertain" in n else result.get("limitations"), "uncertainty" if "uncertain" in n else "limitations"
    if "deliverable" in n or "交付版" in name:
        return result.get("deliverable_version") or ((result.get("versioning") or {}).get("deliverable")), "deliverable_version"
    if "changelog" in n or "变更记录" in name or "修改记录" in name or ("change" in n and "record" in n):
        return result.get("change_log_path") or outputs.get("change_log"), "change_log_path"
    if "versionhistory" in n or ("version" in n and "history" in n) or "版本历史" in name:
        if "path" in n or "file" in n:
            return result.get("version_history_path") or outputs.get("version_history"), "version_history_path"
        return result.get("version_history") or result.get("versions"), "version_history"
    if "diff" in n or "差异" in name:
        return result.get("latest_diff") or result.get("diff"), "latest_diff"
    if "rollback" in n or "回退" in name:
        return (result.get("versioning") or {}).get("rollback_supported"), "rollback_supported"
    if "gold" in n or ("page" in n and "spec" in n) or "页级金标准" in name or "金标准" in name:
        return result.get("page_specs_path"), "page_specs_path"
    if "chart" in n or "图表" in name:
        if n in ("charts", "chartchecks", "chartrows"):
            return (qa.get("checks") or {}).get("charts") or {}, "chart_checks"
        if "path" in n or "file" in n or "路径" in name or (isinstance(schema, dict) and str(schema.get("type", "")).lower() == "string"):
            return result.get("chart_manifest_path"), "chart_manifest_path"
        return result.get("chart_manifest") or result.get("chart_manifest_path"), "chart_manifest"
    if "runlog" in n or "run_log" in n or "运行日志" in name:
        return result.get("run_log_path") or outputs.get("run_log"), "run_log_path"
    if "sourcemanifest" in n or ("source" in n and "manifest" in n) or "来源清单" in name:
        return result.get("source_manifest_path"), "source_manifest_path"
    if n == "versions":
        if isinstance(schema, dict) and str(schema.get("type", "")).lower() in ("array", "object"):
            return (result.get("versioning") or {}).get("versions") or result.get("versions"), "versions"
        return result.get("versions_dir"), "versions_dir"
    if "version" in n and ("path" in n or "dir" in n):
        return result.get("versions_dir"), "versions_dir"
    if n in ("changes", "changelist", "change_list") or ("change" in n and "log" not in n and "record" not in n and "path" not in n):
        version_changes = [{"version": v.get("version"), "action": v.get("action"), "message": v.get("message"), "parent": v.get("parent")} for v in ((result.get("versioning") or {}).get("versions") or [])]
        return (version_changes or result.get("changes")), "version_changes"
    if "change" in n or "version" in n or "版本" in n or "变更" in n:
        return result.get("version") if "version" in n else result.get("changes"), "version_or_changes"
    if "input" in n or "输入" in n:
        return result.get("inputs"), "inputs"
    if "file" in n or "artifact" in n or "output" in n or "产出" in n or "文件" in n:
        return outputs, "outputs"
    if n in ("title", "标题"):
        return result.get("title"), "title"
    if "audience" in n or "duration" in n or "language" in n or "受众" in n or "时长" in n:
        return result.get("meta"), "meta"
    if "result" in n:
        return outputs.get("result_json"), "result_json"
    if n in ("outline", "plan"):
        return outputs.get("outline"), "outline"
    if "evidence" in n:
        return slides, "evidence"
    return None, "unresolved"


def _coerce_contract_value(val, schema):
    typ = None
    if isinstance(schema, dict):
        typ = schema.get("type")
    try:
        if typ == "array" and not isinstance(val, list):
            return [] if val is None else [val]
        if typ == "object" and not isinstance(val, dict):
            return {"value": val}
        if typ == "string" and not isinstance(val, str):
            return "" if val is None else json.dumps(val, ensure_ascii=False)
        if typ == "boolean":
            if isinstance(val, str):
                return val.lower() in ("true", "1", "yes", "y")
            return bool(val)
        if typ in ("number", "integer") and val is not None:
            return int(val) if typ == "integer" else float(val)
    except Exception:
        pass
    return val


def _assemble_result(plan, manifest, extract, inputs, prepared, template_info, render_report, out_dir, pptx_path, template_path, issues, rendered_fonts, checks, status="partial", qa=None, hard=None, extras=None):
    out_dir = Path(out_dir)
    qa = qa or load_json(out_dir / "qa_report.json", {}) or {}
    slides = manifest.get("slides", [])
    paper = extract.get("source") or {}
    template = manifest.get("template") or {}
    outputs = {
        "deck_pptx": str(Path(pptx_path).resolve()) if Path(pptx_path).exists() else str(Path(pptx_path).resolve()),
        "speaker_notes": str((out_dir / "speaker_notes.md").resolve()) if (out_dir / "speaker_notes.md").exists() else None,
        "evidence_map_csv": str((out_dir / "evidence_map.csv").resolve()) if (out_dir / "evidence_map.csv").exists() else None,
        "evidence_map_md": str((out_dir / "evidence_map.md").resolve()) if (out_dir / "evidence_map.md").exists() else None,
        "evidence_map_json": str((out_dir / "evidence_map.json").resolve()) if (out_dir / "evidence_map.json").exists() else None,
        "outline": str((out_dir / "outline.json").resolve()) if (out_dir / "outline.json").exists() else None,
        "preview_pdf": str((out_dir / "preview.pdf").resolve()) if (out_dir / "preview.pdf").exists() else None,
        "preview_png": [str(p.resolve()) for p in sorted((out_dir / "preview").glob("slide-*.png"))] if (out_dir / "preview").exists() else [],
        "preview_png_dir": str((out_dir / "preview").resolve()) if (out_dir / "preview").exists() else None,
        "render_report": str((out_dir / "render_report.json").resolve()) if (out_dir / "render_report.json").exists() else None,
        "qa_report": str((out_dir / "qa_report.json").resolve()) if (out_dir / "qa_report.json").exists() else None,
        "build_manifest": str((out_dir / "build_manifest.json").resolve()) if (out_dir / "build_manifest.json").exists() else None,
        "change_log": str((out_dir / "change_log.md").resolve()) if (out_dir / "change_log.md").exists() else None,
        "version_history": str((out_dir / "version_history.json").resolve()) if (out_dir / "version_history.json").exists() else None,
        "deliverable": str((out_dir / "deliverable.json").resolve()) if (out_dir / "deliverable.json").exists() else None,
        "page_specs": str((out_dir / "page_specs.json").resolve()) if (out_dir / "page_specs.json").exists() else None,
        "chart_manifest": str((out_dir / "chart_manifest.json").resolve()) if (out_dir / "chart_manifest.json").exists() else None,
        "run_log": str((out_dir / "run_log.jsonl").resolve()) if (out_dir / "run_log.jsonl").exists() else None,
        "source_manifest": str((out_dir / "source_manifest.json").resolve()) if (out_dir / "source_manifest.json").exists() else None,
        "latest_diff": str((out_dir / "latest_diff.json").resolve()) if (out_dir / "latest_diff.json").exists() else None,
        "versions_dir": str((out_dir / "versions").resolve()) if (out_dir / "versions").exists() else None,
        "result_json": str((out_dir / "result.json").resolve()),
    }
    preview_png = []
    pdir = out_dir / "preview"
    if pdir.exists():
        preview_png = [str(p.resolve()) for p in sorted(pdir.glob("slide-*.png"))]
    uncertainty = []
    limitations = []
    for item in (prepared.get("paper") or {}).get("limitations", []) if isinstance(prepared, dict) else []:
        limitations.append(item)
    if isinstance(extract.get("extraction_limitations"), list):
        limitations.extend(extract["extraction_limitations"])
    if isinstance(plan.get("meta", {}).get("uncertainty"), list):
        uncertainty.extend(plan["meta"]["uncertainty"])
    if isinstance(plan.get("meta", {}).get("limitations"), list):
        limitations.extend(plan["meta"]["limitations"])
    if render_report.get("limitations"):
        limitations.extend(render_report["limitations"])
    try:
        _fp = load_json(out_dir / "font_plan.json", {}) or {}
        if _fp.get("glyph_fallbacks"):
            for g in _fp["glyph_fallbacks"]:
                miss = str(g.get("missing") or "")
                shown = miss if len(miss) <= 24 else miss[:24] + "…"
                limitations.append(
                    "Font glyph fallback: %s theme font %r lacks %d glyph(s) (%s); affected runs use %r "
                    "(see font_plan.json)."
                    % (g.get("role"), g.get("requested") or "(empty)", len(miss), shown, g.get("fallback")))
    except Exception:
        pass
    for issue in issues:
        if issue.get("severity") == "warning":
            uncertainty.append(issue.get("message"))
    for issue in issues:
        if issue.get("severity") == "error":
            limitations.append(issue.get("message"))
    # unique preserving order
    uncertainty = list(dict.fromkeys([x for x in uncertainty if x]))
    limitations = list(dict.fromkeys([x for x in limitations if x]))
    title = (plan.get("meta") or {}).get("title") or extract.get("title") or "Academic presentation"
    case_id = (plan.get("meta") or {}).get("case_id") or prep_case_id(inputs, prepared)
    summary = _make_summary(status, slides, extract, template, render_report, issues)
    version = {
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "generated_at": now_iso(),
        "paper_sha256": paper.get("sha256"),
        "template_sha256": template.get("sha256"),
        "deck_sha256": sha256_file(pptx_path) if Path(pptx_path).exists() else None,
        "preview_pdf_sha256": sha256_file(out_dir / "preview.pdf") if (out_dir / "preview.pdf").exists() else None,
        "build_created_at": manifest.get("created_at"),
    }
    result = {
        "schema": SCHEMA_RESULT,
        "case_id": case_id,
        "status": status,
        "summary": summary,
        "title": title,
        "slide_count": manifest.get("slide_count", 0),
        "deck_path": outputs["deck_pptx"],
        "deck_filename": Path(outputs["deck_pptx"]).name if outputs.get("deck_pptx") else None,
        "speaker_notes_path": outputs["speaker_notes"],
        "evidence_map_path": outputs["evidence_map_csv"],
        "evidence_map_csv": outputs["evidence_map_csv"],
        "evidence_map_markdown": outputs["evidence_map_md"],
        "preview_pdf": outputs["preview_pdf"],
        "rendered_pdf": outputs["preview_pdf"],
        "preview_png": preview_png,
        "preview_png_dir": outputs["preview_png_dir"],
        "outputs": outputs,
        "inputs": {
            "input_dir": (prepared or {}).get("input_dir") or (inputs or {}).get("input_dir"),
            "case_json": (inputs or {}).get("case_json"),
            "paper_path": paper.get("path"),
            "paper_filename": paper.get("filename"),
            "paper_pages": extract.get("page_count"),
            "paper_sha256": paper.get("sha256"),
            "paper_backend": paper.get("backend"),
            "template_path": template.get("path"),
            "template_sha256": template.get("sha256"),
            "template_origin": template.get("origin"),
        },
        "meta": plan.get("meta") or {},
        "template": template,
        "slides": _result_slides(plan, manifest, extract),
        "sources": [
            {"slide": s["index"], "source": s.get("source", ""), "figure": (s.get("figure") or {}).get("label"), "table": (s.get("table") or {}).get("label")}
            for s in slides
        ],
        "render": render_report,
        "qa": qa,
        "checks": qa.get("checks") if isinstance(qa, dict) else checks,
        "uncertainty": uncertainty,
        "limitations": limitations,
        "changes": _changes(manifest),
        "version": version,
        "environment": (inputs or {}).get("environment") or {},
        "constraints": (inputs or {}).get("constraints") or {},
        "output_contract": (inputs or {}).get("output_contract"),
        "change_log_path": outputs.get("change_log"),
        "version_history_path": outputs.get("version_history"),
        "deliverable_path": outputs.get("deliverable"),
        "page_specs_path": outputs.get("page_specs"),
        "chart_manifest_path": outputs.get("chart_manifest"),
        "run_log_path": outputs.get("run_log"),
        "source_manifest_path": outputs.get("source_manifest"),
        "latest_diff_path": outputs.get("latest_diff"),
        "versions_dir": outputs.get("versions_dir"),
    }
    if extras:
        for k, v in extras.items():
            if k not in ("case_id", "status", "outputs", "sources", "meta", "version"):
                result[k] = v
    if extras and isinstance(extras.get("versioning"), dict):
        result["deliverable_version"] = extras["versioning"].get("deliverable")
        result["version_history"] = extras["versioning"].get("versions")
        result["latest_diff"] = extras["versioning"].get("latest_diff")
    contract = (inputs or {}).get("output_contract")
    fields = _contract_field_names(contract)
    mapping = {}
    unresolved = []
    for name in fields:
        val, how = _contract_value(name, result, _contract_schema(contract, name))
        val = _coerce_contract_value(val, _contract_schema(contract, name))
        result[name] = val
        mapping[name] = how
        if how == "unresolved":
            unresolved.append(name)
    result["contract_fields"] = fields
    result["contract_fill"] = mapping
    result["contract_unresolved"] = unresolved
    result["_builtin_output_contract"] = {
        "case_id": "required",
        "deck_pptx": "editable .pptx",
        "speaker_notes": "page-level speaker script",
        "evidence_map": "CSV/Markdown/JSON page-to-source mapping",
        "preview_pdf": "real rendered PDF preview",
        "preview_png": "per-slide PNG previews",
        "result_json": "this file",
        "status": "complete|partial|failed",
        "uncertainty": "explicit limitations",
        "version": "source/template/deck hashes and timestamps",
    }
    return result


def prep_case_id(inputs, prepared):
    if (prepared or {}).get("case_id"):
        return prepared["case_id"]
    if (inputs or {}).get("case_id"):
        return inputs["case_id"]
    return "unspecified"


def _result_slides(plan, manifest, extract):
    by_num = {s["index"]: s for s in manifest.get("slides", [])}
    out = []
    for i, s in enumerate(plan.get("slides", []), 1):
        b = by_num.get(i, {})
        out.append({
            "slide": i,
            "id": s.get("id"),
            "kind": s.get("kind"),
            "title": s.get("title"),
            "claim": s.get("claim"),
            "bullets": s.get("bullets"),
            "layout": b.get("layout"),
            "chart": s.get("chart"),
            "master_index": b.get("master_index"),
            "source": s.get("source"),
            "figure": s.get("figure"),
            "table": {"label": (s.get("table") or {}).get("label"), "caption": (s.get("table") or {}).get("caption"), "source": (s.get("table") or {}).get("source"), "rows": len((s.get("table") or {}).get("rows", [])), "cols": len((s.get("table") or {}).get("headers", []))} if s.get("table") else None,
            "notes_present": bool(s.get("notes")),
            "evidence": [x.get("evidence") for x in s.get("bullets", []) if x.get("evidence")],
            "notes_chars": len(s.get("notes") or ""),
        })
    return out


def _changes(manifest):
    out = []
    for issue in manifest.get("issues", []):
        out.append({"type": "build_issue", "severity": issue.get("severity"), "code": issue.get("code"), "message": issue.get("message"), "slide": issue.get("slide")})
    t = manifest.get("template") or {}
    if t.get("used") and t.get("removed_existing_slides"):
        out.append({"type": "template_cleanup", "detail": "Removed %d example slide(s) already present in the template before building." % t.get("removed_existing_slides")})
    if not t.get("used"):
        out.append({"type": "template_fallback", "detail": "No template was applied; built-in fallback layout used."})
    return out


def _make_summary(status, slides, extract, template, render_report, issues):
    errs = [x for x in issues if x.get("severity") == "error"]
    return {
        "status": status,
        "slides": len(slides),
        "sources_located": sum(1 for s in slides if s.get("source")),
        "notes": sum(1 for s in slides if s.get("notes")),
        "template_used": bool(template.get("used")),
        "render_status": (render_report or {}).get("status"),
        "preview_pdf": (render_report or {}).get("preview_pdf"),
        "preview_png_count": (render_report or {}).get("png_count"),
        "errors": len(errs),
        "warnings": len([x for x in issues if x.get("severity") == "warning"]),
        "paper_pages": (extract or {}).get("page_count"),
    }


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def selftest_render():
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_numbers():
        assert _number_found("0.50", 0.5, "value 0.5 and 1,000")
        assert _number_found("1000", 1000.0, "value 0.5 and 1,000")
        nums = [x["raw"] for x in _numbers("12.5% and 1,000 mg/L and 3e-4")]
        assert "12.5" in nums and "1000" in nums, nums

    def t_source():
        ex = {"page_count": 4, "figures": [{"label": "Figure 2"}], "tables": [], "captions": []}
        man = {"slides": [{"index": 1, "source": "p. 3, Figure 2", "figure": {}, "table": None}]}
        rows, issues = _source_checks({}, ex, man)
        assert rows[0]["pages"] == [3]
        assert rows[0]["figures_verified"] is True

    def t_contract():
        c = {"fields": ["pptx_path", "preview_pdf_path", "status", "slide_count", "change_log_path", "version_history", "deliverable_version", "page_specs_path", "chart_manifest_path"]}
        names = _contract_field_names(c)
        assert names == ["pptx_path", "preview_pdf_path", "status", "slide_count", "change_log_path", "version_history", "deliverable_version", "page_specs_path", "chart_manifest_path"]
        assert _norm_field("preview_pdf_path") == "previewpdfpath"
        fake = {"outputs": {}, "versioning": {"deliverable": "v2", "rollback_supported": True}, "deliverable_version": "v2",
                "change_log_path": "x/changes.md", "version_history": [{"version": "v1"}], "page_specs_path": "x/pages.json",
                "chart_manifest_path": "x/charts.json", "version": {"tool": "tfit"}, "slides": [], "qa": {}, "render": {}}
        assert _contract_value("change_log_path", fake, None)[0] == "x/changes.md"
        assert _contract_value("version_history", fake, None)[0][0]["version"] == "v1"
        assert _contract_value("deliverable_version", fake, None)[0] == "v2"
        assert _contract_value("page_specs_path", fake, None)[0] == "x/pages.json"
        assert _contract_value("chart_manifest_path", fake, None)[0] == "x/charts.json"
        assert _contract_value("change_log_path", fake, None)[1] == "change_log_path"

    def t_render():
        if not HAS_PPTX:
            return
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            prs = Presentation()
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = "Render probe"
            s.placeholders[1].text = "A short line for the renderer."
            pptx = d / "probe.pptx"
            prs.save(str(pptx))
            rep = render_deck(pptx, d / "out")
            assert rep["status"] in ("complete", "partial", "unavailable")
            if rep["status"] == "complete":
                assert (d / "out" / "preview.pdf").exists()
                assert rep["pdf_page_count"] == 1
                assert rep["png_count"] == 1

    def t_font_alias():
        assert _clean_font_name("ABCDEF+Calibri") == "calibri"
        assert _clean_font_name("Calibri-Bold") == "calibri"

    for name, fn in [
        ("numeric token parsing", t_numbers),
        ("source anchor checks", t_source),
        ("contract field extraction", t_contract),
        ("font name normalisation", t_font_alias),
        ("render probe", t_render),
    ]:
        check(name, fn)
    failed = [c for c in checks if not c[1]]
    for name, ok, detail in checks:
        print(("PASS " if ok else "FAIL ") + name + ((" :: " + detail) if detail else ""))
    print("render_check self-test: %d passed, %d failed" % (len(checks) - len(failed), len(failed)))
    return 1 if failed else 0


def main(argv=None):
    parser = argparse.ArgumentParser(description="Render a PPTX to PDF/PNG and audit the delivered deck.")
    parser.add_argument("--pptx", help=".pptx to render/audit")
    parser.add_argument("--out", help="output directory containing build_manifest.json and result files")
    parser.add_argument("--plan", help="plan JSON for audit")
    parser.add_argument("--work", help="work directory for audit")
    parser.add_argument("--template", help="optional template path")
    parser.add_argument("--render-only", action="store_true", help="render previews without running the audit")
    parser.add_argument("--audit-only", action="store_true", help="audit existing previews without rendering")
    parser.add_argument("--self-test", action="store_true", help="run built-in checks and exit")
    parser.add_argument("--version", action="store_true", help="print version and exit")
    args = parser.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_render()
    if not args.pptx or not args.out:
        parser.error("--self-test or --pptx/--out are required")
    if not args.audit_only:
        rep = render_deck(args.pptx, args.out)
        print("Render status: %s; PDF pages=%s; PNG=%s" % (rep["status"], rep.get("pdf_page_count"), rep.get("png_count")))
    if args.render_only:
        return 0
    if not args.plan or not args.work:
        parser.error("audit needs --plan and --work")
    qa = audit_deck(args.plan, args.pptx, args.work, args.out, template_path=args.template)
    print("Audit status: %s; issues=%d" % (qa.get("status"), len(qa.get("issues", []))))
    return 0


if __name__ == "__main__":
    sys.exit(main())
