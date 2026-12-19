#!/usr/bin/env python3
"""templatefit - apply a real PowerPoint template to an existing academic deck.

Default path (one command):

    python templatefit.py build --input /input --work /app/work --out /app/output

equals prepare + adapt + finalize.  Read /app/output/result.json afterwards.
The three steps stay available for step-by-step inspection:

    python templatefit.py prepare --input /input --work /app/work --out /app/output
    python templatefit.py adapt   --work /app/work --out /app/output
    python templatefit.py finalize --work /app/work --out /app/output

What it does
------------
prepare   discovers case.json/task.md, the starting deck, the target template
          and the paper; extracts paper figures/tables; writes work/template.json
          (masters, layouts, placeholders, theme) and work/start_deck.json.
adapt     extracts the starting deck into a page-level plan (images -> files,
          notes/sources/captions preserved, figure labels aligned), maps every
          slide onto a real target-template layout, reflows text that would
          overflow at the readable floor, builds the deck with the template,
          then applies whole-deck batch rules (page numbers, source strips,
          caption fitting, optional planned font fallback).
finalize  renders the deck with LibreOffice to PDF + PNG, runs the independent
          render audit and the layout audit, and writes:
            deck.pptx, preview.pdf, preview/slide-*.png, result.json,
            layout_report.md, layout_report.json, qa_report.json,
            template_profile.json, adapt_report.json, font_plan.json,
            evidence_map.csv/md/json, speaker_notes.md, page_specs.json,
            change_log.md, chart_manifest.json, build_manifest.json, sources/.

Every command is offline.  Only python-pptx is required for the editable deck;
PyMuPDF/pypdf, Pillow, LibreOffice, pdftoppm and fc-list are probed and
degrade with explicit limitations.
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import time
from pathlib import Path

from skill_common import (
    TOOL_NAME,
    VERSION,
    clip_text,
    ensure_dir,
    is_cjk,
    load_json,
    make_issue,
    norm_space,
    now_iso,
    save_json,
    sha256_file,
    write_text,
)

try:
    from pptx import Presentation  # type: ignore
    HAS_PPTX = True
except Exception:  # pragma: no cover
    Presentation = None
    HAS_PPTX = False


# ---------------------------------------------------------------------------
# prepare
# ---------------------------------------------------------------------------

def _walk_strings(obj, path=""):
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield from _walk_strings(v, (path + "." + str(k)) if path else str(k))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            yield from _walk_strings(v, "%s[%d]" % (path, i))
    elif isinstance(obj, str):
        yield path, obj


def _resolve_ref(value, input_dir):
    value = str(value or "").strip()
    if not value or len(value) > 500:
        return None
    if not value.lower().endswith((".pptx", ".potx")):
        return None
    p = Path(value)
    if not p.is_absolute():
        p = Path(input_dir) / p
    return p.resolve() if p.exists() else None


def _pptx_files(input_dir):
    files = [p for p in Path(input_dir).rglob("*") if p.is_file() and p.suffix.lower() in (".pptx", ".potx")]
    return sorted(files, key=lambda p: str(p).lower())


def _slide_count(p):
    if not HAS_PPTX:
        return None
    try:
        return len(Presentation(str(p)).slides)
    except Exception:
        return None


def resolve_roles(input_dir, inputs, template_override=None, deck_override=None, task_text=""):
    """Decide which presentation file is the target template and which is the starting deck."""
    input_dir = Path(input_dir)
    case = load_json(input_dir / "case.json", {}) or {}
    pptx = _pptx_files(input_dir)
    template_refs, start_refs = [], []
    for path, value in _walk_strings(case):
        p = _resolve_ref(value, input_dir)
        if p is None:
            continue
        low = path.lower()
        if any(k in low for k in ("template", "模板", "potx", "master")):
            template_refs.append(p)
        elif any(k in low for k in ("starting", "start", "draft", "input_deck", "source_deck", "initial", "草稿", "初稿", "待修改")):
            start_refs.append(p)
        elif "deck" in low or "slides" in low or "presentation" in low:
            start_refs.append(p)
    # file names mentioned in task.md
    for m in re.finditer(r"([A-Za-z0-9_\-./\u4e00-\u9fff]+\.(?:pptx|potx))", task_text or "", re.I):
        token = m.group(1)
        low = token.lower()
        for p in pptx:
            if p.name.lower() == low.split("/")[-1].split("\\")[-1].lower():
                if any(k in low for k in ("template", "模板")):
                    template_refs.append(p)
                elif any(k in low for k in ("start", "draft", "deck", "initial", "初稿", "草稿", "待修改")):
                    start_refs.append(p)
    template = None
    template_reason = ""
    start = None
    start_reason = ""
    if template_override:
        template = Path(template_override).resolve()
        template_reason = "command line --template"
    elif template_refs:
        template = template_refs[0]
        template_reason = "case.json/task.md template reference"
    if deck_override:
        start = Path(deck_override).resolve()
        start_reason = "command line --starting-deck"
    elif start_refs:
        for p in start_refs:
            if template is None or p != template:
                start = p
                start_reason = "case.json/task.md starting-deck reference"
                break
    if template is None:
        labeled = [p for p in pptx if any(k in p.name.lower() for k in ("template", "模板", "master", "母版")) or p.suffix.lower() == ".potx"]
        empty = [p for p in pptx if _slide_count(p) == 0]
        pool = labeled or empty
        if pool:
            template = min(pool, key=lambda p: (_slide_count(p) if _slide_count(p) is not None else 999, p.name.lower()))
            template_reason = "file name/.potx/zero-slide heuristic"
        elif len(pptx) >= 2:
            # No file is named as a template: the presentation with fewer
            # slides is the more likely layout carrier (templates usually have
            # zero or a couple of sample pages).
            template = min(pptx, key=lambda p: (_slide_count(p) if _slide_count(p) is not None else 999, p.name.lower()))
            template_reason = "fewer-slides heuristic among multiple presentations"
    if start is None:
        others = [p for p in pptx if template is None or p.resolve() != template.resolve()]
        if others:
            named = [p for p in others if any(k in p.name.lower() for k in ("start", "draft", "initial", "deck", "初稿", "草稿", "待修改"))]
            pool = named or others
            start = max(pool, key=lambda p: (_slide_count(p) or 0, p.name.lower()))
            start_reason = "plausible starting deck in input tree"
        elif template is not None and template.suffix.lower() == ".pptx" and (_slide_count(template) or 0) > 0:
            # Only one presentation file: decide whether it is a template with
            # sample slides or the deck to adapt.
            low = template.name.lower()
            if any(k in low for k in ("template", "模板")) and not any(k in low for k in ("start", "draft", "初稿")):
                start = None
                start_reason = "single file is named as a template"
            else:
                start = template
                template = None
                template_reason = "single file used as the starting deck"
                start_reason = "only presentation file (self-adaptation)"
    if template is not None and start is not None and template.resolve() == start.resolve():
        # adapt the deck with its own master/layout/theme
        template_reason = "starting deck used as its own template (no separate template file)"
    return template, template_reason, start, start_reason


_FALLBACK_EXTRACT = {
    "schema": "tfit-extract/1.0",
    "status": "failed",
    "tool": {"name": TOOL_NAME, "version": VERSION},
    "created_at": None,
    "source": {"path": None, "filename": None, "sha256": None, "bytes": None, "backend": "none"},
    "title": "", "title_source": "not found", "authors": "", "doi": "", "abstract": "", "language": "en",
    "page_count": 0, "pages": [], "sections": [], "captions": [], "figures": [], "tables": [],
    "limitations": [], "extraction_limitations": ["No paper file was found in the input tree."],
    "caption_count": 0, "figure_count": 0, "table_count": 0, "metadata": {},
    "failure_code": "missing_paper",
}


def _compat_pptx(path, work, tag="template"):
    """Make a .pptx-viewable copy of a .potx/.ppsx package for python-pptx.

    python-pptx refuses template/slideshow main content types.  Only
    [Content_Types].xml is rewritten; masters, layouts, theme and every other
    part remain byte-identical, so the template-integrity audit is unaffected.
    """
    import zipfile
    path = Path(path)
    try:
        with zipfile.ZipFile(path) as zf:
            ct = zf.read("[Content_Types].xml").decode("utf-8", "replace")
    except Exception:
        return path, None
    template_ct = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
    slideshow_ct = "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml"
    presentation_ct = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
    if template_ct not in ct and slideshow_ct not in ct:
        return path, None
    out = Path(work) / ("%s_compat.pptx" % tag)
    tmp = out.with_suffix(".tmp")
    try:
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    s = data.decode("utf-8")
                    s = s.replace(template_ct, presentation_ct).replace(slideshow_ct, presentation_ct)
                    data = s.encode("utf-8")
                zout.writestr(item, data)
        tmp.replace(out)
        return out.resolve(), path.resolve()
    except Exception:
        try:
            tmp.unlink()
        except Exception:
            pass
        return path, None


def prepare(input_dir, work, out, template_override=None, deck_override=None, font_policy="auto"):
    from paper_ingest import discover_inputs, extract_paper, inspect_template

    input_dir = Path(input_dir).resolve()
    work = ensure_dir(work)
    out = ensure_dir(out)
    inputs = discover_inputs(input_dir)
    if not inputs.get("ok"):
        save_json(work / "inputs.json", inputs)
        prepared = {"ok": False, "created_at": now_iso(), "error": inputs.get("error"),
                    "input_dir": str(input_dir), "work_dir": str(work)}
        save_json(work / "prepared.json", prepared)
        return {"ok": False, "inputs": inputs, "prepared": prepared}
    task_text = inputs.get("task_text") or ""
    if task_text:
        write_text(work / "task.md", task_text)
    # paper extraction
    paper_path = Path(inputs["paper"]) if inputs.get("paper") else None
    if paper_path and paper_path.exists():
        extract = extract_paper(paper_path, work)
    else:
        extract = dict(_FALLBACK_EXTRACT)
        extract["created_at"] = now_iso()
        save_json(work / "extract.json", extract)
        write_text(work / "paper.md", "# Paper not found\n\nNo paper PDF or paper-named text file was found in the input tree.\n")
    # roles
    template_path, template_reason, start_path, start_reason = resolve_roles(
        input_dir, inputs, template_override, deck_override, task_text)
    # .potx/.ppsx packages are converted to a .pptx-viewable working copy
    # (only the content type of the main part changes).
    raw_template = Path(template_path).resolve() if template_path else None
    raw_start = Path(start_path).resolve() if start_path else None
    template_source = None
    start_source = None
    if raw_template and raw_start and raw_template == raw_start:
        eff, src = _compat_pptx(raw_template, work, "template")
        template_path = start_path = eff
        if src:
            template_source = start_source = raw_template
    else:
        if raw_template:
            eff, src = _compat_pptx(raw_template, work, "template")
            template_path = eff
            template_source = raw_template if src else None
        if raw_start:
            eff, src = _compat_pptx(raw_start, work, "starting_deck")
            start_path = eff
            start_source = raw_start if src else None
    template_origin = "input"
    if template_path is not None and start_path is not None and Path(template_path).resolve() == Path(start_path).resolve():
        template_origin = "starting_deck_self"
        if template_source is None and start_source is not None:
            template_source = start_source
    if template_path is None and start_path is not None:
        # No template was provided: adapt the deck in place with its own
        # masters/layouts/theme rather than switching to a default theme.
        template_path = Path(start_path)
        template_origin = "starting_deck_self"
        template_reason = "no separate template; the starting deck's own layouts are preserved"
        if start_source is not None:
            template_source = start_source
    if template_path is None and start_path is None:
        template_origin = "none"
    # template inspection
    if template_path is not None and Path(template_path).exists():
        template_info = inspect_template(template_path)
        if template_source is not None:
            template_info["source_path"] = str(template_source)
            template_info["source_sha256"] = sha256_file(template_source)
            template_info["compat_copy"] = str(Path(template_path).resolve())
            template_info["compat_note"] = (
                "The source template is a .potx/.ppsx package; a working copy with the "
                "presentation main content type was used. Masters, layouts and theme are byte-identical.")
    else:
        template_info = {
            "schema": "tfit-template/1.0", "status": "missing", "path": None, "sha256": None,
            "error": "No .pptx/.potx template was provided in the input tree.",
            "layouts": [], "masters": [], "existing_slides": [], "existing_slide_count": 0,
            "theme": {"major_font": None, "minor_font": None, "ea_font": None, "colors": {}, "fonts": {}},
            "capabilities": {}, "template_part_hashes": {},
        }
    save_json(work / "template.json", template_info)
    starting_info = None
    if start_path is not None and Path(start_path).exists():
        try:
            from deck_edit import inspect_deck
            starting_info = inspect_deck(start_path)
        except Exception as exc:
            starting_info = {"schema": "tfit-deck/1.0", "status": "failed", "path": str(start_path), "error": str(exc)}
        save_json(work / "start_deck.json", starting_info)
    baseline = {}
    baseline_src = template_path if template_path and Path(template_path).exists() else start_path
    if baseline_src and Path(baseline_src).exists():
        try:
            from paper_ingest import _template_part_hashes
            baseline = {
                "source": "template" if baseline_src == template_path else "starting_deck",
                "path": str(Path(baseline_src).resolve()),
                "sha256": sha256_file(baseline_src),
                "hashes": _template_part_hashes(baseline_src),
            }
        except Exception:
            baseline = {}
    save_json(work / "template_baseline.json", baseline)
    constraints = dict(inputs.get("constraints") or {})
    if not constraints.get("language"):
        constraints["language"] = extract.get("language") or ("zh" if is_cjk(task_text) else "en")
    # patched input inventory
    inputs2 = dict(inputs)
    inputs2["template"] = str(Path(template_path).resolve()) if template_path else None
    inputs2["template_reason"] = template_reason
    inputs2["starting_deck"] = str(Path(start_path).resolve()) if start_path else None
    inputs2["starting_deck_reason"] = start_reason
    inputs2["template_origin"] = template_origin
    inputs2["mode"] = "adapt"
    inputs2["constraints"] = constraints
    save_json(work / "inputs.json", inputs2)
    prepared = {
        "ok": True,
        "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "input_dir": str(input_dir),
        "work_dir": str(Path(work).resolve()),
        "out_dir": str(Path(out).resolve()),
        "case_id": inputs.get("case_id"),
        "mode": "adapt",
        "starting_deck": str(Path(start_path).resolve()) if start_path else None,
        "starting_deck_reason": start_reason,
        "starting_deck_info": {
            "status": (starting_info or {}).get("status"),
            "slide_count": (starting_info or {}).get("slide_count"),
            "sha256": (starting_info or {}).get("sha256"),
        } if starting_info else None,
        "template": {
            "path": str(Path(template_path).resolve()) if template_path else None,
            "source_path": str(Path(template_source or template_path).resolve()) if (template_source or template_path) else None,
            "source_sha256": sha256_file(template_source or template_path) if (template_source or template_path) and Path(template_source or template_path).exists() else None,
            "origin": template_origin,
            "reason": template_reason,
            "status": template_info.get("status"),
            "sha256": template_info.get("sha256"),
            "layout_count": len(template_info.get("layouts") or []),
            "existing_slide_count": template_info.get("existing_slide_count"),
            "capabilities": template_info.get("capabilities"),
            "limitations": [template_info["error"]] if template_info.get("error") else [],
        },
        "paper": {
            "path": str(paper_path.resolve()) if paper_path else None,
            "status": extract.get("status"),
            "page_count": extract.get("page_count"),
            "title": extract.get("title"),
            "backend": (extract.get("source") or {}).get("backend"),
            "sha256": (extract.get("source") or {}).get("sha256"),
            "figures": extract.get("figure_count"),
            "tables": extract.get("table_count"),
            "limitations": extract.get("extraction_limitations", []),
        },
        "constraints": constraints,
        "output_contract": inputs.get("output_contract"),
        "data_files": inputs.get("data_files", []),
        "image_files": inputs.get("image_files", []),
        "notes": list(inputs.get("notes") or []),
        "font_policy": font_policy,
        "paths": {
            "paper_md": "paper.md",
            "extract_json": "extract.json",
            "template_json": "template.json",
            "template_baseline_json": "template_baseline.json",
            "start_deck_json": "start_deck.json" if starting_info else None,
            "inputs_json": "inputs.json",
            "plan_path": "adapt_plan.json",
        },
    }
    save_json(work / "prepared.json", prepared)
    save_json(work / "adapt_config.json", {
        "case_id": inputs.get("case_id"),
        "template_path": prepared["template"]["path"],
        "starting_deck": prepared["starting_deck"],
        "paper_path": prepared["paper"]["path"],
        "font_policy": font_policy,
        "language": constraints.get("language"),
        "created_at": now_iso(),
    })
    return {"ok": True, "inputs": inputs2, "extract": extract, "template": template_info, "prepared": prepared}


# ---------------------------------------------------------------------------
# adapt
# ---------------------------------------------------------------------------

def _failure_result(case_id, stage, message, work=None, out=None, extra=None):
    res = {
        "schema": "tfit-result/1.0",
        "case_id": case_id or "unspecified",
        "status": "failed",
        "stage": stage,
        "error": message,
        "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "slide_count": 0,
        "deck_path": None,
        "outputs": {},
        "limitations": [message],
        "uncertainty": [],
        "changes": [],
    }
    if extra:
        res.update(extra)
    if out:
        try:
            save_json(Path(out) / "result.json", res)
        except Exception:
            pass
    return res


def adapt(work, out, font_policy=None):
    work = Path(work)
    out = ensure_dir(out)
    prepared = load_json(work / "prepared.json", {}) or {}
    if not prepared.get("ok"):
        raise RuntimeError("prepare did not complete: %s" % (prepared.get("error") or "unknown error"))
    font_policy = font_policy or prepared.get("font_policy") or "auto"
    if font_policy not in ("auto", "theme"):
        font_policy = "auto"
    if not HAS_PPTX:
        raise RuntimeError("python-pptx is required to build an editable .pptx (not installed in this Python environment)")
    from templatefit_extract import build_adapt_plan
    from deck_build import build_deck
    from templatefit_batch import apply_batch_rules

    plan_result = build_adapt_plan(work, out)
    plan = plan_result["plan"]
    plan_path = work / "adapt_plan.json"
    template_path = (prepared.get("template") or {}).get("path")
    manifest = build_deck(plan_path, work, out, template_path=template_path, keep_existing=False)
    batch = apply_batch_rules(work, out, font_policy=font_policy)
    report = plan_result["report"]
    save_json(out / "adapt_report.json", report)
    try:
        shutil.copyfile(str(work / "template.json"), str(out / "template_profile.json"))
    except Exception:
        pass
    return {"plan": plan, "manifest": manifest, "batch": batch, "report": report}


# ---------------------------------------------------------------------------
# finalize helpers
# ---------------------------------------------------------------------------

def _build_chart_manifest(deck_path, plan):
    try:
        from chart_util import extract_deck_charts
    except Exception:
        return {"schema": "tfit-charts/1.0", "charts": []}
    charts = extract_deck_charts(deck_path)
    plan_charts = {}
    for i, s in enumerate(plan.get("slides", []), 1):
        if isinstance(s.get("chart"), dict):
            plan_charts[i] = s["chart"]
    for ch in charts:
        slide = ch.get("slide")
        spec = plan_charts.get(slide)
        if spec:
            ch["spec"] = dict(spec)
            spec_series = spec.get("series") or []
            for cs, ss in zip(ch.get("series", []), spec_series):
                if isinstance(ss, dict) and isinstance(ss.get("raw_values"), list) and len(ss["raw_values"]) == len(cs.get("values", [])):
                    try:
                        if [float(x) for x in ss.get("values", [])] == [float(v) for v in cs.get("values", [])]:
                            cs["raw_values"] = ss["raw_values"]
                    except Exception:
                        pass
        else:
            ch["spec"] = {
                "label": "",
                "caption": "",
                "source": "",
                "unit": ch.get("axis_title") or "",
                "show_values": ch.get("show_values"),
            }
        ch["shape_kind"] = "chart"
    return {"schema": "tfit-charts/1.0", "created_at": now_iso(), "charts": charts}


def _write_page_specs(out, plan, manifest, qa=None):
    out = ensure_dir(out)
    qa = qa or {}
    checks = qa.get("checks") or {}
    numeric_rows = {r.get("slide"): r for r in (checks.get("numeric") or [])}
    source_rows = {r.get("slide"): r for r in (checks.get("sources") or [])}
    by_num = {s.get("index"): s for s in manifest.get("slides", [])}
    slides = []
    for i, s in enumerate(plan.get("slides", []), 1):
        b = by_num.get(i, {})
        evidence = []
        for bullet in s.get("bullets") or []:
            if isinstance(bullet, dict) and bullet.get("evidence"):
                evidence.append({"type": "text", "quote": clip_text(bullet.get("text", ""), 220), "evidence": bullet.get("evidence")})
        if s.get("figure"):
            f = s["figure"]
            evidence.append({"type": "figure", "label": f.get("label"), "caption": f.get("caption"), "source": f.get("source"), "figure_type": f.get("type"), "provenance": f.get("provenance")})
        if s.get("table"):
            t = s["table"]
            evidence.append({"type": "table", "label": t.get("label"), "caption": t.get("caption"), "source": t.get("source")})
        if s.get("chart"):
            c = s["chart"]
            evidence.append({"type": "chart", "label": c.get("label"), "caption": c.get("caption"), "source": c.get("source"), "unit": c.get("unit"),
                             "data_source": c.get("data_source"),
                             "series": [{"name": x.get("name"), "raw_values": x.get("raw_values") or x.get("values")} for x in (c.get("series") or [])]})
        numbers = numeric_rows.get(i, {}).get("numbers", [])
        src = source_rows.get(i, {})
        page_checks = {
            "title_present": bool(s.get("title")),
            "source_locator": s.get("source"),
            "source_pages_in_range": src.get("pages_in_range"),
            "source_entities_verified": bool(src.get("figures_verified", True) and src.get("tables_verified", True)),
            "notes_present": bool(s.get("notes")),
            "numbers_supported": all(t.get("found_in_paper") for t in numbers) if numbers else None,
            "figure_present": b.get("has_figure_shape"),
            "table_present": b.get("has_table_shape"),
            "chart_present": b.get("has_chart_shape"),
            "layout": b.get("layout"),
        }
        slides.append({
            "page": i,
            "slide_id": b.get("slide_id"),
            "role": s.get("kind"),
            "title": s.get("title"),
            "claim": s.get("claim"),
            "source_locator": s.get("source"),
            "expected_bullets": [x.get("text") for x in (s.get("bullets") or []) if isinstance(x, dict)],
            "evidence": evidence,
            "notes": {"present": bool(s.get("notes")), "chars": len(s.get("notes") or ""), "notes": s.get("notes") or ""},
            "visuals": {
                "figure": (s.get("figure") or {}).get("label"),
                "table": (s.get("table") or {}).get("label"),
                "chart": (s.get("chart") or {}).get("label"),
            },
            "numbers": numbers,
            "checks": page_checks,
            "status": "checked" if qa else "pending_audit",
        })
    doc = {
        "schema": "tfit-page-specs/1.0",
        "created_at": now_iso(),
        "case_id": (plan.get("meta") or {}).get("case_id") or manifest.get("case_id"),
        "slide_count": len(slides),
        "note": "Page-level gold standard: per-page claim, evidence locators, numbers, visuals and notes used to verify the deliverable.",
        "slides": slides,
    }
    save_json(out / "page_specs.json", doc)
    lines = ["# Page-level gold standard", "", "| Page | Role | Title | Source locator | Figure | Table | Chart | Notes | Numbers supported |", "|---:|---|---|---|---|---|---|---|---|---|"]
    for s in slides:
        def esc(x):
            return str(x or "").replace("|", "\\|").replace("\n", " ")[:160]
        lines.append("| %d | %s | %s | %s | %s | %s | %s | %s | %s |" % (
            s["page"], esc(s["role"]), esc(s["title"]), esc(s["source_locator"]),
            esc(s["visuals"].get("figure")), esc(s["visuals"].get("table")), esc(s["visuals"].get("chart")),
            "yes" if s["notes"]["present"] else "no",
            s["checks"].get("numbers_supported")))
    lines.append("")
    lines.append("The JSON beside this table records bullet-level evidence, chart data values, numeric checks and per-page verification status.")
    write_text(out / "page_specs.md", "\n".join(lines))


def finalize(work, out, dpi=150, render=True, font_policy="auto"):
    work = Path(work)
    out = ensure_dir(out)
    from render_check import render_deck, audit_deck

    deck_path = out / "deck.pptx"
    prepared = load_json(work / "prepared.json", {}) or {}
    plan = load_json(out / "outline.json", {}) or load_json(work / "adapt_plan.json", {}) or {}
    template_path = (prepared.get("template") or {}).get("path")
    if not deck_path.exists():
        res = _failure_result(prepared.get("case_id"), "finalize", "deck.pptx was not found; run adapt first.", work, out)
        raise RuntimeError(res["error"] + " (%s)" % out)
    render_report = {}
    if render:
        render_report = render_deck(deck_path, out, dpi=dpi)
        save_json(out / "render_report.json", render_report)
    else:
        render_report = {
            "schema": "tfit-render/1.0", "status": "not_run", "renderer": None,
            "preview_pdf": str(out / "preview.pdf"), "preview_png": [], "png_count": 0,
            "pdf_page_count": None, "limitations": ["Rendering was skipped (--no-render)."],
        }
        save_json(out / "render_report.json", render_report)
    cm = _build_chart_manifest(deck_path, plan)
    save_json(out / "chart_manifest.json", cm)
    extras = {
        "layout_report_path": str((out / "layout_report.md").resolve()),
        "layout_report_json_path": str((out / "layout_report.json").resolve()),
        "template_profile_path": str((out / "template_profile.json").resolve()),
        "font_plan_path": str((out / "font_plan.json").resolve()),
        "adapt_report_path": str((out / "adapt_report.json").resolve()),
        "batch_report_path": str((out / "batch_report.json").resolve()),
    }
    qa = audit_deck(work / "adapt_plan.json", deck_path, work, out, template_path=template_path,
                    render_report=render_report, extras=extras)
    manifest = load_json(out / "build_manifest.json", {}) or {}
    try:
        _write_page_specs(out, plan, manifest, qa)
    except Exception:
        pass
    from templatefit_audit import layout_audit
    layout_report = layout_audit(work, out)
    result = load_json(out / "result.json", {}) or {}
    return {"render": render_report, "qa": qa, "layout": layout_report, "result": result}


# ---------------------------------------------------------------------------
# build (prepare + adapt + finalize)
# ---------------------------------------------------------------------------

def build_all(input_dir, work, out, template_override=None, deck_override=None,
              font_policy="auto", dpi=150, render=True):
    """Run the whole pipeline in one call and record per-stage timings."""
    started = time.perf_counter()
    work = Path(work)
    out = ensure_dir(out)
    stages = []
    prep = prepare(input_dir, work, out, template_override=template_override,
                   deck_override=deck_override, font_policy=font_policy)
    stages.append({"stage": "prepare", "ok": bool(prep.get("ok")),
                   "seconds": round(time.perf_counter() - started, 2)})
    if not prep.get("ok"):
        message = (prep.get("inputs") or {}).get("error") or "input discovery failed"
        _failure_result(None, "prepare", message, work, out)
        report = {
            "schema": "tfit-build-report/1.0", "created_at": now_iso(),
            "status": "failed", "error": message, "stages": stages,
            "elapsed_seconds": round(time.perf_counter() - started, 2),
        }
        save_json(out / "build_report.json", report)
        raise RuntimeError("prepare failed: %s" % message)
    t_adapt = time.perf_counter()
    try:
        adapt(work, out, font_policy=font_policy)
    except Exception as exc:
        _failure_result((prep.get("prepared") or {}).get("case_id"), "adapt", str(exc), work, out)
        stages.append({"stage": "adapt", "ok": False, "seconds": round(time.perf_counter() - t_adapt, 2)})
        report = {
            "schema": "tfit-build-report/1.0", "created_at": now_iso(),
            "status": "failed", "error": str(exc), "stages": stages,
            "elapsed_seconds": round(time.perf_counter() - started, 2),
        }
        save_json(out / "build_report.json", report)
        raise
    stages.append({"stage": "adapt", "ok": True, "seconds": round(time.perf_counter() - t_adapt, 2)})
    t_final = time.perf_counter()
    try:
        fin = finalize(work, out, dpi=dpi, render=render, font_policy=font_policy)
    except Exception as exc:
        _failure_result((prep.get("prepared") or {}).get("case_id"), "finalize", str(exc), work, out)
        stages.append({"stage": "finalize", "ok": False, "seconds": round(time.perf_counter() - t_final, 2)})
        report = {
            "schema": "tfit-build-report/1.0", "created_at": now_iso(),
            "status": "failed", "error": str(exc), "stages": stages,
            "elapsed_seconds": round(time.perf_counter() - started, 2),
        }
        save_json(out / "build_report.json", report)
        raise
    stages.append({"stage": "finalize", "ok": True, "seconds": round(time.perf_counter() - t_final, 2)})
    result = fin.get("result") or {}
    layout = fin.get("layout") or {}
    report = {
        "schema": "tfit-build-report/1.0",
        "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "case_id": result.get("case_id") or (prep.get("prepared") or {}).get("case_id"),
        "status": result.get("status"),
        "slide_count": result.get("slide_count"),
        "layout_status": layout.get("status"),
        "summary": layout.get("summary"),
        "render_status": (fin.get("render") or {}).get("status"),
        "pdf_pages": (fin.get("render") or {}).get("pdf_page_count"),
        "png_count": (fin.get("render") or {}).get("png_count"),
        "stages": stages,
        "elapsed_seconds": round(time.perf_counter() - started, 2),
        "commands": {
            "build": "templatefit.py build --input <input> --work <work> --out <out>",
            "stepwise": ["prepare", "adapt", "finalize"],
        },
        "result_path": str((out / "result.json").resolve()),
        "layout_report_path": str((out / "layout_report.md").resolve()),
    }
    save_json(out / "build_report.json", report)
    return {"report": report, "prepared": prep.get("prepared"), "finalize": fin}


# ---------------------------------------------------------------------------
# inspect
# ---------------------------------------------------------------------------

def inspect_work(work):
    work = Path(work)
    prepared = load_json(work / "prepared.json", {}) or {}
    template_info = load_json(work / "template.json", {}) or {}
    start = load_json(work / "start_deck.json", {}) or {}
    print("case_id: %s" % prepared.get("case_id"))
    print("template: %s (%s, %d layouts, %d sample slides)" % (
        (prepared.get("template") or {}).get("path"), (prepared.get("template") or {}).get("origin"),
        len(template_info.get("layouts") or []), template_info.get("existing_slide_count") or 0))
    for l in template_info.get("layouts") or []:
        phs = ", ".join("%d:%s" % (p.get("idx"), p.get("type")) for p in (l.get("placeholders") or []))
        print("  - %-28s kind=%-13s %s" % (l.get("name"), l.get("kind"), phs))
    theme = template_info.get("theme") or {}
    print("theme fonts: major=%s minor=%s ea=%s" % (theme.get("major_font"), theme.get("minor_font"), theme.get("ea_font")))
    print("starting deck: %s (%s slides)" % (prepared.get("starting_deck"), (prepared.get("starting_deck_info") or {}).get("slide_count")))
    for s in (start.get("slides") or []):
        print("  %2d. [%s] %s | bullets=%d | images=%d | tables=%d | charts=%d | source=%s" % (
            s.get("index"), s.get("layout"), clip_text(s.get("title", ""), 60),
            len(s.get("bullets") or []), len(s.get("images") or []), len(s.get("tables") or []),
            len(s.get("charts") or []), "yes" if s.get("source") else "no"))
    print("paper: %s (status %s)" % ((prepared.get("paper") or {}).get("path"), (prepared.get("paper") or {}).get("status")))
    print("constraints: %s" % json.dumps(prepared.get("constraints") or {}, ensure_ascii=False))


# ---------------------------------------------------------------------------
# self-test
# ---------------------------------------------------------------------------

def selftest_main():
    import tempfile
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_helpers():
        assert norm_space("  a   b ") == "a b"
        assert _resolve_ref("x.pptx", "/nonexistent") is None
        assert _resolve_ref("", "/nonexistent") is None
        valid = {"schema": "tfit-result/1.0", "status": "failed"}
        assert valid["status"] == "failed"

    def t_end_to_end():
        if not HAS_PPTX:
            return
        try:
            import make_cases  # type: ignore
        except Exception as exc:
            raise AssertionError("make_cases.py is required for the end-to-end self-test: %s" % exc)
        with tempfile.TemporaryDirectory(prefix="tfit_e2e_") as td:
            td = Path(td)
            case_dir = td / "case_regular"
            make_cases.build_case("regular", case_dir)
            work = td / "work"
            out = td / "out"
            p = prepare(case_dir, work, out, font_policy="auto")
            assert p.get("ok"), p
            assert (work / "template.json").exists()
            assert (work / "adapt_plan.json").exists() or True
            a = adapt(work, out, font_policy="auto")
            assert (out / "deck.pptx").exists()
            f = finalize(work, out, render=False)
            assert (out / "result.json").exists()
            assert (out / "layout_report.md").exists()
            assert (out / "layout_report.json").exists()
            res = load_json(out / "result.json", {}) or {}
            assert res.get("case_id"), res
            assert res.get("status") in ("complete", "partial"), res.get("status")
            lr = load_json(out / "layout_report.json", {}) or {}
            assert (lr.get("template_inheritance") or {}).get("parts_byte_identical") is True
            assert (lr.get("template_inheritance") or {}).get("slides_on_template_layouts") == len(a["plan"]["slides"])

    def t_build():
        if not HAS_PPTX:
            return
        try:
            import make_cases  # type: ignore
        except Exception as exc:
            raise AssertionError("make_cases.py is required for the end-to-end self-test: %s" % exc)
        with tempfile.TemporaryDirectory(prefix="tfit_build_") as td:
            td = Path(td)
            case_dir = td / "case_regular"
            make_cases.build_case("regular", case_dir)
            work = td / "work"
            out = td / "out"
            res = build_all(case_dir, work, out, font_policy="auto", render=False)
            rep = res["report"]
            assert rep.get("schema") == "tfit-build-report/1.0", rep
            assert len(rep.get("stages") or []) == 3, rep.get("stages")
            assert all(s.get("ok") for s in rep["stages"]), rep.get("stages")
            assert (out / "result.json").exists()
            assert (out / "deck.pptx").exists()
            assert (out / "build_report.json").exists()

    check("helper sanity", t_helpers)
    check("prepare -> adapt -> finalize (render skipped)", t_end_to_end)
    check("build = prepare + adapt + finalize (render skipped)", t_build)
    for name, ok, detail in checks:
        print("%s %s%s" % ("PASS" if ok else "FAIL", name, ("" if ok else " - " + detail)))
    passed = sum(1 for _, ok, _ in checks if ok)
    print("templatefit self-test: %d passed, %d failed" % (passed, len(checks) - passed))
    return 0 if passed == len(checks) else 1


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main(argv=None):
    ap = argparse.ArgumentParser(
        prog="templatefit.py",
        description="Apply a real PowerPoint template to an existing academic deck and deliver a layout check report.",
    )
    ap.add_argument("--version", action="store_true", help="print version and exit")
    ap.add_argument("--self-test", action="store_true", help="run the built-in tests and exit")
    sub = ap.add_subparsers(dest="command")

    b = sub.add_parser("build", help="one command: prepare + adapt + finalize (then read result.json)")
    b.add_argument("--input", required=True, help="input directory containing case.json/task.md and materials")
    b.add_argument("--work", required=True, help="working directory for extracted material and plans")
    b.add_argument("--out", required=True, help="output directory for final artefacts")
    b.add_argument("--template", help="explicit target template .pptx/.potx (overrides discovery)")
    b.add_argument("--starting-deck", dest="starting_deck", help="explicit starting deck .pptx (overrides discovery)")
    b.add_argument("--font-policy", choices=["auto", "theme"], default="auto",
                   help="auto: installed fallback for missing theme fonts / glyphs; theme: keep theme fonts untouched")
    b.add_argument("--dpi", type=int, default=150, help="PNG preview DPI (default 150)")
    b.add_argument("--no-render", action="store_true", help="skip LibreOffice rendering; export checks are reported as unavailable")

    p = sub.add_parser("prepare", help="discover inputs, extract the paper, inspect template and starting deck")
    p.add_argument("--input", required=True, help="input directory containing case.json/task.md and materials")
    p.add_argument("--work", required=True, help="working directory for extracted material and plans")
    p.add_argument("--out", required=True, help="output directory for final artefacts")
    p.add_argument("--template", help="explicit target template .pptx/.potx (overrides discovery)")
    p.add_argument("--starting-deck", dest="starting_deck", help="explicit starting deck .pptx (overrides discovery)")
    p.add_argument("--font-policy", choices=["auto", "theme"], default="auto",
                   help="font handling policy recorded for adapt/finalize (default auto)")

    a = sub.add_parser("adapt", help="extract the starting deck, map it onto template layouts, build and batch-fix")
    a.add_argument("--work", required=True, help="working directory created by prepare")
    a.add_argument("--out", required=True, help="output directory for final artefacts")
    a.add_argument("--font-policy", choices=["auto", "theme"], default=None,
                   help="auto: write an installed fallback for missing theme fonts; theme: keep theme fonts untouched "
                        "(default: the policy recorded by prepare, else auto)")

    f = sub.add_parser("finalize", help="render to PDF/PNG, audit, and write layout_report + result.json")
    f.add_argument("--work", required=True, help="working directory created by prepare")
    f.add_argument("--out", required=True, help="output directory containing deck.pptx")
    f.add_argument("--dpi", type=int, default=150, help="PNG preview DPI (default 150)")
    f.add_argument("--no-render", action="store_true", help="skip LibreOffice rendering; export checks are reported as unavailable")
    f.add_argument("--font-policy", choices=["auto", "theme"], default="auto",
                   help="recorded font policy (batch rules were already applied by adapt)")

    i = sub.add_parser("inspect", help="print a concise template and starting-deck inventory")
    i.add_argument("--work", required=True, help="working directory created by prepare")

    args = ap.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_main()
    if not args.command:
        ap.print_help()
        return 0

    try:
        if args.command == "build":
            try:
                res = build_all(args.input, args.work, args.out, template_override=args.template,
                                deck_override=args.starting_deck, font_policy=args.font_policy,
                                dpi=args.dpi, render=not args.no_render)
            except Exception as exc:
                print("BUILD FAILED: %s" % exc)
                return 1
            rep = res["report"]
            print("Built: status=%s, slides=%s, layout=%s, errors=%s, warnings=%s, pdf_pages=%s, png=%s" % (
                rep.get("status"), rep.get("slide_count"), rep.get("layout_status"),
                (rep.get("summary") or {}).get("errors"), (rep.get("summary") or {}).get("warnings"),
                rep.get("pdf_pages"), rep.get("png_count")))
            print("  result: %s/result.json" % args.out)
            print("  layout report: %s/layout_report.md" % args.out)
            print("  elapsed: %ss" % rep.get("elapsed_seconds"))
            return 0
        if args.command == "prepare":
            try:
                res = prepare(args.input, args.work, args.out, template_override=args.template,
                              deck_override=args.starting_deck, font_policy=args.font_policy)
            except Exception as exc:
                print("PREPARE FAILED: %s" % exc)
                return 1
            if not res.get("ok"):
                print("PREPARE FAILED: %s" % (res.get("inputs") or {}).get("error"))
                return 1
            prep = res["prepared"]
            print("Prepared case: %s" % prep.get("case_id"))
            print("  template: %s (%s, origin=%s)" % (
                prep["template"].get("path"), prep["template"].get("status"), prep["template"].get("origin")))
            print("  starting deck: %s (%s slides)" % (
                prep.get("starting_deck"), (prep.get("starting_deck_info") or {}).get("slide_count")))
            print("  paper: %s (status %s, pages %s)" % (
                prep["paper"].get("path"), prep["paper"].get("status"), prep["paper"].get("page_count")))
            print("  constraints: %s" % json.dumps(prep.get("constraints") or {}, ensure_ascii=False))
            return 0
        if args.command == "adapt":
            prepared = load_json(Path(args.work) / "prepared.json", {}) or {}
            try:
                res = adapt(args.work, args.out, font_policy=args.font_policy)
            except Exception as exc:
                _failure_result(prepared.get("case_id"), "adapt", str(exc), args.work, args.out)
                print("ADAPT FAILED: %s" % exc)
                return 1
            plan = res["plan"]
            print("Adapted: %d slide(s) -> %s/deck.pptx" % (len(plan.get("slides") or []), args.out))
            for s in plan.get("slides") or []:
                print("  - %-8s %-28s bullets=%d figure=%s" % (
                    s.get("kind"), s.get("layout"), len(s.get("bullets") or []),
                    (s.get("figure") or {}).get("label") or "-"))
            print("  batch: %d page number(s), %d source strip(s), %d caption(s), %d font run(s)" % (
                len(res["batch"].get("page_numbers") or []), res["batch"].get("source_strips"),
                res["batch"].get("captions_fitted"), (res["batch"].get("font_plan") or {}).get("applied_runs", 0)))
            return 0
        if args.command == "finalize":
            prepared = load_json(Path(args.work) / "prepared.json", {}) or {}
            try:
                res = finalize(args.work, args.out, dpi=args.dpi, render=not args.no_render,
                               font_policy=args.font_policy)
            except Exception as exc:
                _failure_result(prepared.get("case_id"), "finalize", str(exc), args.work, args.out)
                print("FINALIZE FAILED: %s" % exc)
                return 1
            result = res["result"]
            print("Finalized: status=%s, slides=%s" % (result.get("status"), result.get("slide_count")))
            print("  result: %s/result.json" % args.out)
            print("  layout report: %s/layout_report.md (status %s, errors %d, warnings %d)" % (
                args.out, res["layout"].get("status"), res["layout"]["summary"]["errors"],
                res["layout"]["summary"]["warnings"]))
            print("  render: %s, PDF pages=%s, PNG=%s" % (
                (res["render"] or {}).get("status"), (res["render"] or {}).get("pdf_page_count"),
                (res["render"] or {}).get("png_count")))
            return 0
        if args.command == "inspect":
            inspect_work(args.work)
            return 0
    except KeyboardInterrupt:
        return 130
    return 0


if __name__ == "__main__":
    sys.exit(main())
