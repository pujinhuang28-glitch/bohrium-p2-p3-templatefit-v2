#!/usr/bin/env python3
"""Paper, template and starting-deck ingestion for tfit.

Responsibilities
----------------
* discover the real paper PDF and the real PowerPoint template in an input tree
* extract page-tagged text, section structure, captions, figures and tables
* inventory slide masters, layouts, placeholders, theme fonts and theme colours

The module never overwrites a master, layout or theme part.  Extraction is
read-only.  Missing optional PDF libraries degrade to a text-only extract and
are reported explicitly in extract.json.
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import os
import re
import shutil
import statistics
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

from skill_common import (
    SCHEMA_EXTRACT,
    SCHEMA_TEMPLATE,
    TOOL_NAME,
    VERSION,
    clip_text,
    ensure_dir,
    environment_info,
    find_executable,
    first_sentence,
    is_cjk,
    load_json,
    norm_match,
    norm_space,
    now_iso,
    relpath,
    run_command,
    save_json,
    sha256_file,
    split_sentences,
    write_text,
)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS = {"a": A_NS, "p": P_NS}

_CAPTION_RE = re.compile(
    r"^\s*("
    r"(?:(?:Extended\s+Data|Supplementary)\s+)?(?:Figure|Fig\.?)\s*[A-Z]?\d+[a-z]?"
    r"|(?:(?:Extended\s+Data|Supplementary)\s+)?Table\s*[A-Z]?\d+[a-z]?"
    r"|图\s*\d+[a-z]?|表\s*\d+[a-z]?"
    r")\s*(?P<sep>[.:|｜—–-])?\s*(?P<rest>.*)$",
    re.IGNORECASE | re.DOTALL,
)

_KNOWN_HEADINGS = (
    r"abstract|introduction|background|related work|literature review|"
    r"materials? and methods?|methods?|methodology|experimental|"
    r"results?(?:\s+and\s+discussion)?|discussion|conclusions?|limitations?|"
    r"references|bibliography|acknowledg(?:e)?ments?|funding|"
    r"data availability|code availability|author contributions?|"
    r"supplementary (?:information|materials?)|appendix|摘要|引言|前言|方法|"
    r"结果|讨论|结论|局限|参考文献"
)
_HEADING_RE = re.compile(r"^\s*(?:\d+(?:\.\d+)*\.?\s+)?(" + _KNOWN_HEADINGS + r")\s*$", re.IGNORECASE)
_NUMBERED_HEADING_RE = re.compile(r"^\s*(\d+(?:\.\d+)*)[.)]?\s+([A-Z][^,;:]{2,79})$")
_DOI_RE = re.compile(r"\b10\.\d{4,9}/[-._;()/:A-Za-z0-9]+\b")


# ---------------------------------------------------------------------------
# dependencies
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


def _pypdf():
    try:
        import pypdf  # type: ignore
        return pypdf
    except Exception:
        return None


# ---------------------------------------------------------------------------
# input discovery and constraints
# ---------------------------------------------------------------------------

def _walk_strings(obj, path=""):
    if isinstance(obj, dict):
        for k, v in obj.items():
            p = ("%s.%s" % (path, k)).strip(".")
            for item in _walk_strings(v, p):
                yield item
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            for item in _walk_strings(v, "%s[%d]" % (path, i)):
                yield item
    elif isinstance(obj, str):
        yield path, obj


def _file_candidates(case, key, input_dir: Path):
    out = []
    for path, value in _walk_strings(case):
        low_path = path.lower()
        low_val = value.strip().lower()
        if not low_val or len(low_val) > 400:
            continue
        if any(tag in low_path for tag in key) and re.search(r"\.(pdf|pptx|potx|md|txt|docx)$", low_val):
            p = Path(value)
            if not p.is_absolute():
                p = input_dir / p
            if p.exists():
                out.append((p.resolve(), path))
    return out


def discover_inputs(input_dir) -> dict:
    input_dir = Path(input_dir)
    if not input_dir.is_dir():
        return {"ok": False, "error": "input directory not found: %s" % input_dir}
    files = [p for p in input_dir.rglob("*") if p.is_file()]
    files = sorted(files, key=lambda p: str(p).lower())
    rel_files = [relpath(p, input_dir) for p in files]
    case_path = input_dir / "case.json"
    if not case_path.exists():
        for p in files:
            if p.suffix.lower() == ".json" and p.name.lower() not in ("resources.json",):
                data = load_json(p)
                if isinstance(data, dict) and ("case_id" in data or "output_contract" in data):
                    case_path = p
                    break
    case = load_json(case_path, {}) if case_path.exists() else {}
    if not isinstance(case, dict):
        case = {}
    task_path = input_dir / "task.md"
    if not task_path.exists():
        for cand in ("task.txt", "README.md"):
            if (input_dir / cand).exists():
                task_path = input_dir / cand
                break
    task_text = ""
    if task_path.exists():
        try:
            task_text = task_path.read_text(encoding="utf-8-sig")
        except Exception:
            task_text = ""
    case_text = json.dumps(case, ensure_ascii=False)

    # paper: explicit references first, then the largest PDF; avoid template names
    explicit_papers = _file_candidates(case, ("paper", "article", "manuscript", "pdf", "论文"), input_dir)
    pdfs = [p for p in files if p.suffix.lower() == ".pdf"]
    paper = None
    paper_reason = None
    for p, where in explicit_papers:
        if p.suffix.lower() == ".pdf" and not re.search(r"template|template|deck|slide", p.name.lower()):
            paper, paper_reason = p, "case.json:" + where
            break
    if paper is None and pdfs:
        paper = max(pdfs, key=lambda p: (p.stat().st_size, p.name.lower()))
        paper_reason = "largest PDF in input tree"
    if paper is None:
        md_candidates = []
        for p in files:
            if p.suffix.lower() in (".md", ".txt", ".docx") and p != task_path:
                low = p.name.lower()
                if any(k in low for k in ("paper", "article", "manuscript", "论文")):
                    md_candidates.append(p)
        if md_candidates:
            paper = max(md_candidates, key=lambda p: (p.stat().st_size, p.name.lower()))
            paper_reason = "named paper/article/manuscript text file"

    # template: explicit references, then .pptx/.potx with a preference for
    # a file called template and for the fewest existing slides.
    template_candidates = []
    for p, where in _file_candidates(case, ("template", "pptx", "potx", "deck", "模板", "presentation"), input_dir):
        if p.suffix.lower() in (".pptx", ".potx"):
            template_candidates.append((p, "case.json:" + where))
    for p in files:
        if p.suffix.lower() in (".pptx", ".potx"):
            template_candidates.append((p, "input tree"))
    # de-duplicate by path
    seen = {}
    for p, where in template_candidates:
        if p not in seen:
            seen[p] = where
    template_candidates = list(seen.items())

    def slide_count_guess(p):
        try:
            from pptx import Presentation  # type: ignore
            return len(Presentation(str(p)).slides)
        except Exception:
            return 999

    template = None
    template_reason = None
    if template_candidates:
        def score(item):
            p, where = item
            name = p.name.lower()
            s = 0
            if "template" in name or "模板" in name:
                s += 80
            if "case.json" in where:
                s += 20
            slides = slide_count_guess(p)
            if slides == 0:
                s += 30
            else:
                s -= min(slides, 30)
            if p.suffix.lower() == ".potx":
                s += 5
            return s

        template, template_reason = max(template_candidates, key=score)
    elif paper is None:
        # allow a .pptx-only input to be treated as a starting deck
        pptx_files = [p for p in files if p.suffix.lower() in (".pptx", ".potx")]
        if pptx_files:
            template = pptx_files[0]
            template_reason = "only presentation file"

    # starting deck: an .pptx that the task asks the agent to edit/adapt
    edit_intent_re = re.compile(
        r"\b(edit|revise|revision|update|adapt|modify|improve|rewrite|compress|condense|reorder|reorder|fix|polish|shorten|expand|restyle|swap|replace)\b"
        r"|修改|编辑|修订|改写|压缩|调整|更新|精简|润色|重排|删减|替换|改一改",
        re.I,
    )
    edit_intent = bool(edit_intent_re.search(task_text or ""))
    start_ref_keys = ("starting", "start", "draft", "input_deck", "source_deck", "initial", "初始", "草稿", "待修改")
    start_explicit = []
    for path, value in _walk_strings(case):
        low_path = path.lower()
        low_val = value.strip().lower()
        if not low_val or len(low_val) > 400:
            continue
        if any(k in low_path for k in start_ref_keys) and low_val.endswith(".pptx"):
            q = Path(value)
            if not q.is_absolute():
                q = input_dir / q
            if q.exists():
                start_explicit.append(q.resolve())
    start_refs = bool(start_explicit) or any(
        k in json.dumps(case, ensure_ascii=False).lower() for k in ("starting_deck", "start_deck", "draft_deck", "input_deck")
    )
    starting_deck = None
    starting_reason = None
    pptx_files = [p for p in files if p.suffix.lower() == ".pptx"]
    for p in start_explicit:
        if p.suffix.lower() == ".pptx" and (template is None or p != template.resolve()):
            starting_deck, starting_reason = p, "case.json starting/draft deck reference"
            break
    if starting_deck is None:
        for p in pptx_files:
            low = p.name.lower()
            if template is not None and p.resolve() == template.resolve():
                continue
            if any(k in low for k in ("start", "draft", "initial", "deck", "slides", "初稿", "草稿", "待修改")) and "template" not in low:
                starting_deck, starting_reason = p.resolve(), "file name indicates a starting/draft deck"
                break
    if starting_deck is None:
        others = [p for p in pptx_files if template is None or p.resolve() != template.resolve()]
        if others:
            starting_deck = max(others, key=lambda p: (slide_count_guess(p), p.name.lower())).resolve()
            starting_reason = "second presentation file in the input tree"
    # If the only presentation file is an existing deck and the task asks to
    # edit/adapt it, treat that same file as the edit base (and keep its
    # masters/layouts/theme as the template baseline).
    if starting_deck is None and template is not None and template.suffix.lower() == ".pptx" and slide_count_guess(template) > 0:
        low_t = template.name.lower()
        if edit_intent or any(k in low_t for k in ("start", "draft", "deck", "initial", "初稿", "草稿", "待修改")) and "template" not in low_t:
            starting_deck = template.resolve()
            starting_reason = "only presentation file, task asks to edit/adapt it (or file name indicates a draft)"
    starting_is_template = bool(starting_deck is not None and template is not None and starting_deck == template.resolve())
    # A separate starting deck is an edit base.  Generation-from-paper cases
    # normally provide only a template (zero or few sample slides).
    mode = "edit" if starting_deck is not None else "generate"
    data_files = []
    image_files = []
    for p in files:
        low = p.suffix.lower()
        if low in (".csv", ".tsv", ".xlsx", ".xlsm", ".xls") or (low == ".json" and p != case_path and p.name.lower() not in ("resources.json",)):
            data_files.append({"path": relpath(p, input_dir), "bytes": p.stat().st_size})
        elif low in (".png", ".jpg", ".jpeg", ".svg", ".emf", ".bmp") and p.suffix.lower() != ".emf":
            image_files.append({"path": relpath(p, input_dir), "bytes": p.stat().st_size})

    constraints = extract_constraints(case, task_text)
    case_id = None
    for key in ("case_id", "caseId", "id", "challenge_case_id"):
        if isinstance(case.get(key), (str, int)) and str(case.get(key)).strip():
            case_id = str(case[key]).strip()
            break
    if not case_id:
        # a readable directory name is more honest than inventing a case number
        name = input_dir.name
        case_id = name if name and name.lower() not in ("input", "data", "case") else "unspecified"
    contract = case.get("output_contract", case.get("outputContract"))
    if contract is None:
        for key in ("outputs", "deliverables", "expected_outputs"):
            if key in case:
                contract = case[key]
                break
    out = {
        "ok": True,
        "input_dir": str(input_dir.resolve()),
        "files": [{"path": x, "bytes": (input_dir / x).stat().st_size} for x in rel_files],
        "case_json": relpath(case_path, input_dir) if case_path.exists() else None,
        "task_md": relpath(task_path, input_dir) if task_path.exists() else None,
        "case_id": case_id,
        "case_id_source": "case.json" if case_path.exists() and any(k in case for k in ("case_id", "caseId", "id")) else "input directory name",
        "paper": str(paper.resolve()) if paper else None,
        "paper_reason": paper_reason,
        "template": str(template.resolve()) if template else None,
        "template_reason": template_reason,
        "template_candidates": [
            {"path": str(p.resolve()), "why": where}
            for p, where in template_candidates
        ],
        "starting_deck": str(starting_deck) if starting_deck else None,
        "starting_deck_reason": starting_reason,
        "starting_deck_is_template": starting_is_template,
        "mode": mode,
        "edit_intent": edit_intent,
        "edit_intent_evidence": edit_intent_re.findall(task_text or "")[:8],
        "data_files": data_files,
        "image_files": image_files,
        "task_text": task_text[:20000],
        "constraints": constraints,
        "output_contract": contract,
        "case_keys": sorted(case.keys()) if isinstance(case, dict) else [],
        "environment": environment_info(),
        "notes": [],
    }
    if paper is None:
        out["notes"].append("No paper PDF or paper-named text file was found in the input tree.")
    if template is None:
        out["notes"].append("No .pptx/.potx template was found; the builder will use a clearly marked fallback template.")
    if len(template_candidates) > 1:
        out["notes"].append("Multiple presentation files were found. The chosen template is recorded in template_candidates; override with plan.meta.template if needed.")
    return out


def _walk_json_numbers(obj, path=""):
    if isinstance(obj, dict):
        for k, v in obj.items():
            p = ("%s.%s" % (path, k)).strip(".")
            for item in _walk_json_numbers(v, p):
                yield item
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            for item in _walk_json_numbers(v, "%s[%d]" % (path, i)):
                yield item
    elif isinstance(obj, (int, float)) and not isinstance(obj, bool):
        yield path, obj
    elif isinstance(obj, str) and re.fullmatch(r"\s*\d{1,3}\s*", obj):
        yield path, int(obj.strip())


def extract_constraints(case, task_text: str) -> dict:
    exact = None
    max_slides = None
    min_slides = None
    target_hint = None
    duration = None
    audience = None
    language = None
    evidence = []
    for path, value in _walk_json_numbers(case):
        low = path.lower()
        if not isinstance(value, int):
            continue
        if value < 1 or value > 100:
            continue
        if any(k in low for k in ("min_slide", "min_slides", "min_page", "min_pages")):
            min_slides = value
            evidence.append("%s = %d" % (path, value))
        elif any(k in low for k in ("max_slide", "max_slides", "slide_limit", "max_page", "max_pages", "page_limit", "页数上限")):
            max_slides = value
            evidence.append("%s = %d" % (path, value))
        elif any(k in low for k in ("slide_count", "num_slides", "number_of_slides", "slides_count", "deck_slides", "page_count")):
            exact = value
            evidence.append("%s = %d" % (path, value))
        elif low.endswith("slides") or low.endswith("pages"):
            if "presentation" in low or "deck" in low or "talk" in low:
                target_hint = value
                evidence.append("%s = %d" % (path, value))
    # nested constraints/limits containers that use the exact word "slides"
    for path, value in _walk_json_numbers(case):
        low = path.lower()
        if isinstance(value, int) and re.search(r"(constraints|limits|budget|format)\.(slides|pages)$", low):
            if 1 <= value <= 100:
                if max_slides is None and exact is None:
                    target_hint = value
                    evidence.append("%s = %d" % (path, value))

    # JSON keys for audience, duration and language
    for path, value in _walk_strings(case):
        low = path.lower()
        if isinstance(value, str) and value.strip():
            if low.endswith("audience") or "target_audience" in low or low.endswith("听众"):
                audience = audience or value.strip()
                evidence.append("%s = %s" % (path, clip_text(value, 80)))
            elif "language" in low and low.split(".")[-1] in ("language", "lang"):
                language = language or value.strip()
                evidence.append("%s = %s" % (path, value.strip()))
    for path, value in _walk_json_numbers(case):
        low = path.lower()
        if isinstance(value, int) and 1 <= value <= 240:
            if any(k in low for k in ("duration_min", "duration_minutes", "talk_length", "minutes")):
                duration = duration or value
                evidence.append("%s = %d" % (path, value))

    flat = re.sub(r"\s+", " ", task_text or "")
    if flat:
        m = re.search(r"(?:exactly|fixed at|a total of|total of|共|总计|固定为|恰好|整)\s*(\d{1,2})\s*(?:slides?|pages?|页|张)", flat, re.I)
        if m:
            exact = exact or int(m.group(1))
            evidence.append("task: " + m.group(0))
        m = re.search(r"(\d{1,2})\s*(?:slides?|pages?|页|张)\s*(?:exactly|in total|total|固定|整)", flat, re.I)
        if m:
            exact = exact or int(m.group(1))
            evidence.append("task: " + m.group(0))
        m = re.search(r"(?:at most|no more than|not exceed|maximum of|≤|<=|最多|不超过|上限(?:为|是)?)\s*(\d{1,2})\s*(?:slides?|pages?|页|张)", flat, re.I)
        if m:
            max_slides = max_slides or int(m.group(1))
            evidence.append("task: " + m.group(0))
        m = re.search(r"slide count\s*[:：]\s*(\d{1,2})", flat, re.I)
        if m:
            exact = exact or int(m.group(1))
            evidence.append("task: " + m.group(0))
        m = re.search(r"(?:audience|听众|受众)\s*[:：]\s*(.{2,120}?)(?=\.(?:\s|$)|\s+-\s+|#|$)", flat, re.I)
        if m:
            audience = audience or m.group(1).strip()
            evidence.append("task audience")
        m = re.search(r"(?:duration|talk length|时长|汇报时长|报告时长)\s*[:：]?\s*(\d{1,3})\s*(?:min|minutes?|分钟)", flat, re.I)
        if m:
            duration = duration if duration is not None else int(m.group(1))
            evidence.append("task: " + m.group(0))
        if duration is None:
            m = re.search(r"(\d{1,3})\s*(?:min|minutes?|分钟)\s*(?:talk|presentation|汇报|报告|讲座)", flat, re.I)
            if m:
                duration = int(m.group(1))
                evidence.append("task: " + m.group(0))
        m = re.search(r"(?:language|语言)\s*[:：]\s*([A-Za-z\u4e00-\u9fff-]{2,20})", flat, re.I)
        if m:
            language = language or m.group(1).strip()
            evidence.append("task language")
        if target_hint is None:
            m = re.search(r"(?:for|in)\s+(\d{1,2})\s*(?:slides?|pages?)", flat, re.I)
            if m:
                target_hint = int(m.group(1))
                evidence.append("task: " + m.group(0))
            else:
                m = re.search(r"(\d{1,2})\s*(?:slides?|页)\s*(?:上限|以内|以下|以内)", flat, re.I)
                if m:
                    max_slides = max_slides or int(m.group(1))
                    evidence.append("task: " + m.group(0))
    if exact is not None and max_slides is not None and exact > max_slides:
        evidence.append("WARNING: exact slide count exceeds max; max is used as a cap")
    target = exact
    if target is None:
        target = max_slides
    if target is None:
        target = target_hint
    return {
        "slide_count": exact,
        "min_slides": min_slides,
        "max_slides": max_slides,
        "target_slides": target,
        "duration_min": duration,
        "audience": audience,
        "language": language,
        "evidence": evidence,
    }


# ---------------------------------------------------------------------------
# generic text helpers
# ---------------------------------------------------------------------------

def _smart_join(parts):
    """Join wrapped lines without inserting spaces inside Chinese text."""
    out = ""
    for part in parts:
        p = norm_space(part)
        if not p:
            continue
        if not out:
            out = p
        elif re.search(r"[\u3400-\u9fff]$", out) or re.match(r"^[\u3400-\u9fff]", p):
            out += p
        else:
            out += " " + p
    return out


def _canonical_label(raw: str):
    s = norm_space(raw)
    low = s.lower()
    if low.startswith("extended data"):
        prefix = "Extended Data "
        rest = s[len("extended data"):].strip()
    elif low.startswith("supplementary"):
        prefix = "Supplementary "
        rest = s[len("supplementary"):].strip()
    else:
        prefix = ""
        rest = s
    low_rest = rest.lower()
    if low_rest.startswith("fig"):
        rest = re.sub(r"^fig(?:ure)?\.?\s*", "", rest, flags=re.I)
        label = prefix + "Figure " + rest
        kind = "figure"
    elif low_rest.startswith("table"):
        rest = re.sub(r"^table\s*", "", rest, flags=re.I)
        label = prefix + "Table " + rest
        kind = "table"
    elif rest.startswith("图"):
        label = "图 " + rest[1:].strip()
        kind = "figure"
    elif rest.startswith("表"):
        label = "表 " + rest[1:].strip()
        kind = "table"
    else:
        label = s
        kind = "figure"
    return norm_space(label), kind


def _heading_candidate(line, size, bold, median_size, page_no, repeated):
    text = norm_space(line)
    if not text or len(text) > 140:
        return None
    if _HEADING_RE.match(text):
        # A known word alone (for example a table column called "method") is
        # only a heading when the typography also marks it as one.
        if bold or size >= median_size * 1.08:
            return _HEADING_RE.match(text).group(1)
        return None
    m = _NUMBERED_HEADING_RE.match(text)
    if m:
        heading = norm_space(m.group(0))
        words = heading.split()
        if (len(heading) <= 90 and len(words) <= 9 and not heading.endswith(".")
                and not re.search(r"[.!?]$", heading)):
            return heading
    if _CAPTION_RE.match(text):
        return None
    if (not repeated and len(text) <= 80 and len(text.split()) <= 9
            and not text.endswith(".") and not re.match(r"^\d", text)
            and text[0].isupper() and not text.startswith(("Figure", "Table", "图", "表"))
            and size >= max(median_size * 1.16, 10.5)):
        if page_no == 1 and size >= median_size * 1.55:
            return None
        if bold or size >= median_size * 1.25:
            return text
    return None


def _blocks_and_lines(page):
    """Return (text_lines, page_text, blocks) using PyMuPDF layout data."""
    blocks = []
    lines = []
    d = page.get_text("dict")
    for block in d.get("blocks", []):
        if block.get("type") != 0:
            continue
        btext_parts = []
        for line in block.get("lines", []):
            direction = line.get("dir")
            if direction and len(direction) >= 2 and abs(float(direction[1])) > 0.2:
                # rotated margin stamps (for example arXiv identifiers) are not body text
                continue
            spans = [s for s in line.get("spans", []) if s.get("text")]
            if not spans:
                continue
            text = "".join(s.get("text", "") for s in spans)
            if not text.strip():
                continue
            size = max(float(s.get("size", 0)) for s in spans)
            fonts = [str(s.get("font", "")) for s in spans]
            flags = [int(s.get("flags", 0)) for s in spans]
            bold = any((f & 16) or ("bold" in fn.lower()) for f, fn in zip(flags, fonts))
            bbox = [float(x) for x in line.get("bbox", [0, 0, 0, 0])]
            lines.append({"text": text, "size": size, "bold": bold, "bbox": bbox})
            btext_parts.append(text)
        if btext_parts:
            blocks.append({"bbox": [float(x) for x in block.get("bbox", [0, 0, 0, 0])], "text": _smart_join(btext_parts)})
    page_text = page.get_text("text")
    return lines, page_text, blocks


def _median_body_size(pages_lines):
    sizes = []
    for lines in pages_lines:
        for line in lines:
            if len(line["text"].strip()) >= 25:
                sizes.append(line["size"])
    if not sizes:
        sizes = [10.0]
    return float(statistics.median(sizes))


def _sectionize(pages_lines, median_size, page_count, paper_title=""):
    # collect repeated candidate texts so running headers are not mistaken for sections
    cands = []
    for page_no, lines in enumerate(pages_lines, 1):
        for line in lines:
            h = _heading_candidate(line["text"], line["size"], line["bold"], median_size, page_no, False)
            if h:
                cands.append((page_no, norm_space(h), line))
    counter = Counter(h for _, h, _ in cands)
    sections = []
    current = {"title": "Preamble", "page": 1, "pages": [], "segments": []}
    for page_no, lines in enumerate(pages_lines, 1):
        for line in lines:
            text = norm_space(line["text"])
            if not text:
                continue
            repeated = counter.get(text, 0) > 2
            h = _heading_candidate(line["text"], line["size"], line["bold"], median_size, page_no, repeated)
            if h:
                h = norm_space(h)
                if page_no == 1 and paper_title:
                    hn, tn = norm_match(h), norm_match(paper_title)
                    if hn and tn and (hn in tn or tn in hn):
                        continue
                # merge a repeated heading into the previous section only if it is a running header
                if sections and sections[-1]["title"] == h and sections[-1].get("_last_page") == page_no:
                    continue
                if current.get("segments") or current["title"] != "Preamble":
                    sections.append(current)
                current = {"title": h, "page": page_no, "pages": [page_no], "segments": []}
            else:
                if not current["segments"] or current["segments"][-1]["page"] != page_no:
                    current["segments"].append({"page": page_no, "lines": []})
                    if page_no not in current["pages"]:
                        current["pages"].append(page_no)
                current["segments"][-1]["lines"].append(text)
        current["_last_page"] = page_no
    sections.append(current)
    out = []
    for sec in sections:
        segs = []
        for seg in sec["segments"]:
            txt = norm_space(_smart_join(seg["lines"]))
            if txt:
                segs.append({"page": seg["page"], "text": txt})
        full = norm_space(_smart_join(s["text"] for s in segs))
        if not full:
            continue
        if sec["title"] == "Preamble" and len(full) < 40:
            continue
        item = {
            "title": sec["title"],
            "page": sec["page"],
            "pages": sec["pages"],
            "text": full,
            "segments": segs,
        }
        out.append(item)
    return out


def _find_abstract(sections, pages_text):
    for sec in sections:
        if re.search(r"abstract|摘要", sec["title"], re.I):
            txt = re.sub(r"^\s*(?:abstract|摘要)\s*[:：]?\s*", "", sec["text"], flags=re.I)
            return txt.strip()
    text = "\n".join(pages_text[:1])
    m = re.search(r"(?is)\babstract\b\s*[:：]?\s*(.{80,2200}?)(?=\n\s*(?:\d+\.?\s*)?(?:introduction|keywords?|1\s+introduction)\b)", text)
    if m:
        return norm_space(m.group(1))
    return ""


def _find_limitation_sentences(all_segments, sections):
    out = []
    for sec in sections:
        if re.search(r"limitation|局限", sec["title"], re.I):
            for s in split_sentences(sec["text"]):
                out.append((s, sec["page"], sec["title"]))
    if not out:
        pat = re.compile(r"\b(limitation|limitations|limitations of|future work|caveat|remains? (?:unclear|unknown)|cannot|does not|could not|did not|small sample|仅|局限|不足)\b", re.I)
        seen = set()
        for seg in all_segments:
            for s in split_sentences(seg["text"]):
                if pat.search(s) and s not in seen:
                    seen.add(s)
                    out.append((s, seg["page"], ""))
    return out[:8]


def _caption_blocks(blocks):
    out = []
    for b in blocks:
        text = norm_space(b.get("text", ""))
        if not text or len(text) > 2200:
            continue
        m = _CAPTION_RE.match(text)
        if not m:
            continue
        label_raw = m.group(1)
        rest = m.group("rest") or ""
        sep = m.group("sep") or ""
        # Body sentences beginning "Figure 2 shows ..." or "Fig. 6 (left)
        # shows ..." are not captions.
        if not sep and rest:
            if re.match(r"^(shows?|illustrates?|presents?|summari[sz]es?|reports?|indicates?|depicts?|compares?|gives?|plots?|is|are|was|were)\b", rest, re.I):
                continue
            if rest.lstrip().startswith(("(", "[")):
                continue
        if len(rest) < 8 and len(text) < 40:
            # a detached label block; keep it, it may be joined below
            pass
        label, kind = _canonical_label(label_raw)
        out.append({
            "label": label,
            "kind": kind,
            "caption": text,
            "page": None,
            "bbox": b.get("bbox"),
            "raw_label": label_raw,
        })
    return out


def _join_detached_captions(captions, blocks):
    """Join a caption block that contains only "Figure 1" with the next block."""
    by_text = {}
    for b in blocks:
        by_text.setdefault(norm_space(b.get("text", "")), []).append(b)
    for cap in captions:
        rest = re.sub(r"^\s*" + re.escape(cap.get("raw_label", "")), "", cap["caption"], flags=re.I).strip(" .:|｜-–—")
        if len(rest) >= 12 or not cap.get("bbox"):
            continue
        bx0, by0, bx1, by1 = cap["bbox"]
        best = None
        for b in blocks:
            bb = b.get("bbox") or [0, 0, 0, 0]
            if bb[1] >= by1 - 2 and bb[1] - by1 < 70 and abs(bb[0] - bx0) < 80:
                if best is None or (bb[1] - by1) < (best[1] - by1):
                    best = (bb, b)
        if best:
            cap["caption"] = norm_space(cap["caption"] + " " + best[1]["text"])
            cap["caption_joined"] = True
    return captions


# ---------------------------------------------------------------------------
# figure cropping
# ---------------------------------------------------------------------------

def _inside_region(obj_bbox, region):
    x0, y0, x1, y1 = obj_bbox
    rx0, ry0, rx1, ry1 = region
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    return rx0 <= cx <= rx1 and ry0 <= cy <= ry1


def _figure_crop(page, cap, page_blocks, page_no, fig_dir, counter, fitz, page_w, page_h, margin):
    cx0, cy0, cx1, cy1 = cap["bbox"]
    caption_center = (cx0 + cx1) / 2
    if (cx1 - cx0) < 0.68 * page_w:
        if caption_center < page_w * 0.5:
            col_x0, col_x1 = margin, page_w * 0.5 + 4
        else:
            col_x0, col_x1 = page_w * 0.5 - 4, page_w - margin
    else:
        col_x0, col_x1 = margin, page_w - margin

    graphics = []
    try:
        for img in page.get_image_info():
            bb = img.get("bbox")
            if bb:
                x0, y0, x1, y1 = [float(v) for v in bb]
                w, h = x1 - x0, y1 - y0
                if w >= 18 and h >= 12 and w < 0.97 * page_w and h < 0.9 * page_h:
                    graphics.append({"bbox": (x0, y0, x1, y1), "kind": "image"})
    except Exception:
        pass
    try:
        for d in page.get_drawings():
            r = d.get("rect")
            if not r:
                continue
            x0, y0, x1, y1 = [float(v) for v in (r.x0, r.y0, r.x1, r.y1)]
            w, h = x1 - x0, y1 - y0
            if w < 2 and h < 2:
                continue
            if w > 0.98 * page_w and h > 0.85 * page_h:
                continue
            if w * h > 0.85 * page_w * page_h:
                continue
            if x1 > col_x0 and x0 < col_x1 and y1 <= cy0 + 2 and y1 > margin:
                graphics.append({"bbox": (x0, y0, x1, y1), "kind": "vector"})
    except Exception:
        pass

    above = [g for g in graphics if g["bbox"][3] <= cy0 + 2 and g["bbox"][3] > cy0 - 0.75 * page_h]
    above = [g for g in above if (g["bbox"][0] + g["bbox"][2]) / 2 >= col_x0 - 15 and (g["bbox"][0] + g["bbox"][2]) / 2 <= col_x1 + 15]

    cluster = None
    gap = max(16.0, 0.028 * page_h)
    if above:
        ordered = sorted(above, key=lambda g: g["bbox"][3], reverse=True)
        groups = []
        for g in ordered:
            bb = g["bbox"]
            placed = False
            for grp in groups:
                gy0 = min(x["bbox"][1] for x in grp)
                gy1 = max(x["bbox"][3] for x in grp)
                if not (bb[3] < gy0 - gap or bb[1] > gy1 + gap):
                    grp.append(g)
                    placed = True
                    break
            if not placed:
                groups.append([g])
        # nearest cluster to the caption is the one with the largest bottom edge
        cluster = max(groups, key=lambda grp: max(x["bbox"][3] for x in grp))
    confidence = "high"
    trimmed_top = False
    trimmed_bottom = False
    if cluster:
        xs0 = min(g["bbox"][0] for g in cluster)
        ys0 = min(g["bbox"][1] for g in cluster)
        xs1 = max(g["bbox"][2] for g in cluster)
        ys1 = max(g["bbox"][3] for g in cluster)
        x0, y0, x1, y1 = xs0, ys0, xs1, ys1
        # Include short figure labels (axis ticks, legends, panel tags) that sit
        # beside the graphic.  Long sentence-like text is body copy and is never
        # absorbed into a figure crop.
        for b in page_blocks:
            bb = b.get("bbox") or [0, 0, 0, 0]
            bt = norm_space(b.get("text", ""))
            if not bt or len(bt) > 120:
                continue
            if abs(bb[1] - cy0) <= 2 and abs(bb[3] - cy1) <= 2:
                continue  # caption block
            if len(bt) > 40 and bt.endswith("."):
                continue
            # Keep vertically contained text only; a sentence just above the
            # figure must not drag body copy into the crop.
            if bb[1] < y0 - 4 or bb[3] > y1 + 4:
                continue
            if bb[2] < min(x0, cx0) - 4 or bb[0] > max(x1, cx1) + 4:
                continue
            x0, y0 = min(x0, bb[0]), min(y0, bb[1])
            x1, y1 = max(x1, bb[2]), max(y1, bb[3])
        # A figure usually shares the caption's horizontal extent; using that
        # extent prevents right-side labels from being cut off.
        x0 = min(x0, cx0 - 3)
        x1 = max(x1, cx1 + 3)
        # A body-copy sentence may share a pixel row with the top or bottom of a
        # drawing bbox.  Trim such a sentence instead of baking it into the figure.
        for b in page_blocks:
            bb = b.get("bbox") or [0, 0, 0, 0]
            bt = norm_space(b.get("text", ""))
            if not bt or len(bt) < 40 or not bt.endswith("."):
                continue
            if bb[2] < x0 or bb[0] > x1:
                continue
            if bb[1] < y0 + 0.22 * (y1 - y0) and bb[3] > y0:
                y0 = max(y0, bb[3] + 3)
                trimmed_top = True
            if bb[1] > y1 - 0.22 * (y1 - y0) and bb[3] > y1:
                y1 = min(y1, bb[1] - 3)
                trimmed_bottom = True
        if (x1 - x0) < 0.1 * page_w or (y1 - y0) < 0.06 * page_h:
            confidence = "low"
    else:
        confidence = "low"
        x0, x1 = col_x0, col_x1
        y0 = max(margin, cy0 - 0.45 * page_h)
        y1 = cy0 - 4

    y0 = max(margin, y0 if trimmed_top else y0 - 5)
    y1 = min(cy0 - 3, y1 if trimmed_bottom else y1 + 5)
    x0 = max(margin, x0 - 5)
    x1 = min(page_w - margin, x1 + 5)
    if y1 - y0 < 30 or x1 - x0 < 60:
        confidence = "low"
        x0, x1 = col_x0, col_x1
        y0 = max(margin, cy0 - 0.32 * page_h)
        y1 = max(y0 + 40, cy0 - 4)
    if y1 <= y0 + 10 or x1 <= x0 + 20:
        return None
    safe = re.sub(r"[^A-Za-z0-9]+", "-", cap["label"]).strip("-") or ("figure-%d" % counter[0])
    filename = "fig-%02d-%s-p%d.png" % (counter[0], safe[:28], page_no)
    counter[0] += 1
    out_path = fig_dir / filename
    try:
        clip = fitz.Rect(x0, y0, x1, y1)
        pix = page.get_pixmap(matrix=fitz.Matrix(2.5, 2.5), clip=clip, alpha=False)
        pix.save(str(out_path))
    except Exception:
        return None
    return {
        "path": out_path,
        "bbox": [round(x0, 2), round(y0, 2), round(x1, 2), round(y1, 2)],
        "confidence": confidence,
        "width_px": int(round((x1 - x0) * 2.5)),
        "height_px": int(round((y1 - y0) * 2.5)),
    }


# ---------------------------------------------------------------------------
# tables
# ---------------------------------------------------------------------------

def _clean_cell(value):
    if value is None:
        return ""
    s = str(value).replace("\r", "\n")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def _extract_tables(page, page_no, captions, table_dir, counter, page_h):
    tables = []
    if not hasattr(page, "find_tables"):
        return tables
    try:
        finder = page.find_tables()
        raw_tables = list(finder.tables)
    except Exception:
        return tables
    for table in raw_tables:
        try:
            data = table.extract()
            bbox = [float(v) for v in table.bbox]
        except Exception:
            continue
        rows = [[_clean_cell(c) for c in row] for row in data if row]
        if len(rows) < 2 or max(len(r) for r in rows) < 2:
            continue
        width = max(len(r) for r in rows)
        rows = [r + [""] * (width - len(r)) for r in rows]
        # keep a very wide table from exploding result.json; the CSV keeps all rows we read
        if len(rows) > 80 or width > 20:
            rows = rows[:80]
            rows = [r[:20] for r in rows]
        cap = None
        best_dist = 1e9
        for c in captions:
            if c["kind"] != "table" or not c.get("bbox"):
                continue
            cb = c["bbox"]
            # vertical gap between the table and its caption
            if cb[3] <= bbox[1]:
                dist = bbox[1] - cb[3]
            elif bbox[3] <= cb[1]:
                dist = cb[1] - bbox[3]
            else:
                dist = 0
            if dist < best_dist:
                best_dist = dist
                cap = c
        label = cap["label"] if cap else "Table"
        caption = cap["caption"] if cap else ""
        filename = "table-%02d-p%d.csv" % (counter[0], page_no)
        counter[0] += 1
        path = table_dir / filename
        with path.open("w", encoding="utf-8", newline="") as fh:
            writer = csv.writer(fh)
            writer.writerows(rows)
        tables.append({
            "label": label,
            "page": page_no,
            "caption": caption,
            "path": str(path),
            "bbox": bbox,
            "headers": rows[0],
            "rows": rows[1:],
            "all_rows": rows,
            "header": rows[0],
            "body_rows": rows[1:],
            "caption_distance_pt": None if cap is None else round(best_dist, 1),
            "confidence": "high" if cap and best_dist <= 70 else ("medium" if cap else "low"),
            "xml": None,
        })
    return tables


# ---------------------------------------------------------------------------
# PDF extraction
# ---------------------------------------------------------------------------

def _metadata_title(doc, pages_lines, median_size):
    meta = {}
    try:
        meta = doc.metadata or {}
    except Exception:
        pass
    title = norm_space(meta.get("title", "")) if meta.get("title") else ""
    if len(title) >= 5 and not re.search(r"\.(pdf|docx?|tex)$|untitled|microsoft word|arxiv:|^doi\b|preprint", title, re.I):
        return title, meta, "pdf metadata"
    # largest-font lines on page 1
    if pages_lines:
        cands = []
        for line in pages_lines[0]:
            txt = norm_space(line["text"])
            if len(txt) >= 4:
                cands.append((line["size"], txt))
        if cands:
            top = max(x[0] for x in cands)
            big = [t for s, t in cands if s >= max(top * 0.93, median_size * 1.35)]
            joined = norm_space(_smart_join(big[:3]))
            if 5 <= len(joined) <= 300:
                return joined, meta, "largest font on page 1"
    return "", meta, "not found"


def _authors_from_metadata(meta):
    raw = norm_space(meta.get("author", ""))
    if not raw or len(raw) > 300:
        return ""
    if re.search(r"microsoft|administrator|user|unknown", raw, re.I):
        return ""
    return raw


def _authors_from_first_page(lines, title):
    if not lines or not title:
        return ""
    target = norm_match(title)
    started = False
    acc = ""
    collected = []
    for line in lines:
        txt = norm_space(line.get("text", ""))
        if not txt:
            continue
        if not started:
            acc += norm_match(txt)
            if target and (target in acc or acc in target):
                started = True
                acc = ""
            continue
        if re.match(r"^(abstract|摘要|introduction|1\.?\s*introduction)\b", txt, re.I):
            break
        if "@" in txt:
            continue
        if re.search(r"universit|institute|department|laborator|school of|research|college|academy|公司|大学|学院|研究所|实验室", txt, re.I):
            continue
        if len(txt) < 4 or len(txt) > 220:
            continue
        if not re.search(r"[A-Za-z\u3400-\u9fff]", txt):
            continue
        collected.append(txt)
        if len(collected) >= 8:
            break
    return clip_text(", ".join(collected), 240) if collected else ""


def _page_doi(pages_text):
    if not pages_text:
        return ""
    m = _DOI_RE.search(pages_text[0][:5000])
    return m.group(0).rstrip(".,;") if m else ""


def extract_pdf(pdf_path, out_dir) -> dict:
    pdf_path = Path(pdf_path)
    out_dir = Path(out_dir)
    ensure_dir(out_dir)
    fig_dir = ensure_dir(out_dir / "figures")
    table_dir = ensure_dir(out_dir / "tables")
    page_dir = ensure_dir(out_dir / "pages")
    for d in (fig_dir, table_dir, page_dir):
        for child in d.iterdir():
            if child.is_file():
                try:
                    child.unlink()
                except Exception:
                    pass
    fitz = _fitz()
    status = "complete"
    limitations = []
    fig_counter = [1]
    table_counter = [1]
    page_count = 0
    pages = []
    pages_lines = []
    pages_text = []
    blocks_per_page = []
    all_captions = []
    figures = []
    tables = []
    title = ""
    meta = {}
    title_source = "not found"

    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
        except Exception as exc:
            return _failed_extract(pdf_path, out_dir, "PDF cannot be opened: %s" % exc, "pdf_open_failed", "failed")
        if getattr(doc, "needs_pass", False):
            return _failed_extract(pdf_path, out_dir, "PDF is encrypted and requires a password; no content was invented.", "pdf_encrypted", "failed")
        page_count = doc.page_count
        try:
            for idx in range(page_count):
                page = doc.load_page(idx)
                page_no = idx + 1
                lines, page_text, blocks = _blocks_and_lines(page)
                pages_lines.append(lines)
                pages_text.append(page_text)
                blocks_per_page.append(blocks)
                pages.append({
                    "page": page_no,
                    "width": round(float(page.rect.width), 2),
                    "height": round(float(page.rect.height), 2),
                    "text": page_text,
                    "line_count": len(lines),
                })
                try:
                    (page_dir / ("page-%03d.txt" % page_no)).write_text(page_text, encoding="utf-8")
                except Exception:
                    pass
        except Exception as exc:
            limitations.append("page extraction interrupted: %s" % exc)
            status = "partial"
        median_size = _median_body_size(pages_lines)
        title, meta, title_source = _metadata_title(doc, pages_lines, median_size)
        parsed_authors = _authors_from_metadata(meta) or (_authors_from_first_page(pages_lines[0], title) if pages_lines else "")
        # captions and figures
        for idx in range(min(page_count, len(pages_lines))):
            page = doc.load_page(idx)
            page_no = idx + 1
            caps = _caption_blocks(blocks_per_page[idx])
            caps = _join_detached_captions(caps, blocks_per_page[idx])
            for c in caps:
                c["page"] = page_no
            # de-duplicate per page/label, preferring the longer caption
            dedup = {}
            for c in caps:
                key = (page_no, c["label"])
                if key not in dedup or len(c["caption"]) > len(dedup[key]["caption"]):
                    dedup[key] = c
            caps = list(dedup.values())
            all_captions.extend(caps)
            for cap in caps:
                if cap["kind"] != "figure" or not cap.get("bbox"):
                    continue
                crop = _figure_crop(
                    page, cap, blocks_per_page[idx], page_no, fig_dir, fig_counter, fitz,
                    float(page.rect.width), float(page.rect.height), 24.0,
                )
                if crop:
                    cap_low = cap["caption"].lower()
                    schematic = bool(re.search(r"schematic|diagram|workflow|overview|conceptual|illustration|study design|experimental design|building block|architecture|framework|pipeline|block diagram", cap_low))
                    cited = bool(re.search(r"adapted from|reproduced from|reprinted from|from ref", cap_low))
                    figures.append({
                        "label": cap["label"],
                        "page": page_no,
                        "caption": cap["caption"],
                        "path": str(crop["path"]),
                        "bbox": crop["bbox"],
                        "confidence": crop["confidence"],
                        "width_px": crop["width_px"],
                        "height_px": crop["height_px"],
                        "schematic": schematic,
                        "provenance_hint": "cited" if cited else "this_paper",
                    })
                else:
                    limitations.append("figure %s on page %d could not be cropped" % (cap["label"], page_no))
            extracted_tables = _extract_tables(page, page_no, caps, table_dir, table_counter, float(page.rect.height))
            tables.extend(extracted_tables)
        # Figure-internal labels and table cells are not narrative prose.  Remove
        # lines whose centres fall inside a figure/table crop before sectionizing,
        # while keeping the raw page text available for evidence checks.
        boxes_by_page = {}
        for f in figures:
            if f.get("bbox") and f.get("confidence") in ("high", "medium"):
                boxes_by_page.setdefault(int(f.get("page", 0)), []).append(f["bbox"])
        for t in tables:
            if t.get("bbox"):
                boxes_by_page.setdefault(int(t.get("page", 0)), []).append(t["bbox"])
        body_pages_lines = []
        for page_no, lines in enumerate(pages_lines, 1):
            boxes = boxes_by_page.get(page_no, [])
            keep = []
            for line in lines:
                bb = line.get("bbox")
                if bb and boxes:
                    cx = (bb[0] + bb[2]) / 2.0
                    cy = (bb[1] + bb[3]) / 2.0
                    inside = False
                    for bx in boxes:
                        if bx[0] <= cx <= bx[2] and bx[1] <= cy <= bx[3]:
                            inside = True
                            break
                    if inside:
                        continue
                keep.append(line)
            body_pages_lines.append(keep)
        sections = _sectionize(body_pages_lines, median_size, page_count, title)
        abstract = _find_abstract(sections, pages_text)
        all_segments = []
        for sec in sections:
            for seg in sec["segments"]:
                all_segments.append(seg)
        limitation_sentences = _find_limitation_sentences(all_segments, sections)
        # references and acknowledgements remain in sections but are not used as evidence by default
        if not pages_text or not any(len(t.strip()) > 80 for t in pages_text):
            status = "partial"
            limitations.append("No extractable text layer was found. Scanned-PDF OCR is not available in this offline pipeline.")
        if not figures:
            limitations.append("No figure crops were extracted; text-only slides are used unless the plan supplies external figure files.")
        if not tables:
            limitations.append("No machine-readable tables were found; check the PDF with a table extractor before adding table slides.")
        doc.close()
        backend = "pymupdf"
    else:
        # pypdf or pdftotext text-only fallback
        backend = "none"
        texts = []
        pypdf = _pypdf()
        if pypdf is not None:
            try:
                reader = pypdf.PdfReader(str(pdf_path))
                if getattr(reader, "is_encrypted", False):
                    try:
                        if reader.decrypt("") == 0:
                            return _failed_extract(pdf_path, out_dir, "PDF is encrypted and requires a password; no content was invented.", "pdf_encrypted", "failed")
                    except Exception:
                        return _failed_extract(pdf_path, out_dir, "PDF is encrypted and cannot be decrypted.", "pdf_encrypted", "failed")
                raw_meta = reader.metadata or {}
                meta = {}
                for mk, mv in raw_meta.items():
                    key = str(mk).lstrip("/").lower()
                    meta[key] = mv
                for idx, page in enumerate(reader.pages):
                    try:
                        text = page.extract_text() or ""
                    except Exception:
                        text = ""
                    texts.append(text)
                    pages.append({"page": idx + 1, "width": None, "height": None, "text": text, "line_count": len(text.splitlines())})
                backend = "pypdf"
            except Exception as exc:
                limitations.append("pypdf extraction failed: %s" % exc)
        if backend == "none":
            exe = find_executable(["pdftotext"])
            if exe:
                res = run_command([exe, "-layout", str(pdf_path), "-"], timeout=120)
                if res["ok"]:
                    chunks = res["stdout"].split("\f")
                    if chunks and not chunks[-1].strip():
                        chunks = chunks[:-1]
                    texts = chunks
                    pages = [{"page": i + 1, "width": None, "height": None, "text": t, "line_count": len(t.splitlines())} for i, t in enumerate(texts)]
                    backend = "pdftotext"
            if backend == "none":
                return _failed_extract(pdf_path, out_dir, "No PDF text backend is available (PyMuPDF, pypdf and pdftotext all failed).", "no_pdf_backend", "failed")
        page_count = len(texts)
        pages_text = texts
        for idx, text in enumerate(texts):
            lines = []
            for raw in text.splitlines():
                if raw.strip():
                    norm = norm_space(raw)
                    is_heading = bool(_HEADING_RE.match(norm) or _NUMBERED_HEADING_RE.match(norm))
                    lines.append({"text": raw, "size": 11.5 if is_heading else 10.0, "bold": is_heading, "bbox": None})
            pages_lines.append(lines)
            try:
                (page_dir / ("page-%03d.txt" % (idx + 1))).write_text(text, encoding="utf-8")
            except Exception:
                pass
        median_size = _median_body_size(pages_lines)
        title, meta2, title_source = _metadata_title(type("D", (), {"metadata": meta})(), pages_lines, median_size)
        meta = meta2
        parsed_authors = _authors_from_metadata(meta) or (_authors_from_first_page(pages_lines[0], title) if pages_lines else "")
        # simple caption extraction from lines, no figures/tables
        for idx, lines in enumerate(pages_lines):
            for line in lines:
                m = _CAPTION_RE.match(norm_space(line["text"]))
                if m:
                    label, kind = _canonical_label(m.group(1))
                    all_captions.append({"label": label, "kind": kind, "caption": norm_space(line["text"]), "page": idx + 1, "bbox": None})
        sections = _sectionize(pages_lines, median_size, page_count, title)
        abstract = _find_abstract(sections, pages_text)
        all_segments = [seg for sec in sections for seg in sec["segments"]]
        limitation_sentences = _find_limitation_sentences(all_segments, sections)
        status = "partial"
        limitations.append("PyMuPDF is unavailable; text was extracted with %s. Figure/table layout extraction, crops and rendered geometry checks need PyMuPDF." % backend)
        if not any(p["text"].strip() for p in pages):
            limitations.append("No extractable text layer was found.")

    # attach any captions not already represented by a figure
    fig_labels = {f["label"] for f in figures}
    for c in all_captions:
        if c["kind"] == "figure" and c["label"] not in fig_labels:
            figures.append({
                "label": c["label"],
                "page": c["page"],
                "caption": c["caption"],
                "path": None,
                "bbox": None,
                "confidence": "none",
                "schematic": bool(re.search(r"schematic|diagram|workflow|overview|conceptual", c["caption"].lower())),
                "provenance_hint": "this_paper",
            })
            fig_labels.add(c["label"])
    table_labels = {t["label"] for t in tables}
    for c in all_captions:
        if c["kind"] == "table" and c["label"] not in table_labels:
            tables.append({
                "label": c["label"],
                "page": c["page"],
                "caption": c["caption"],
                "path": None,
                "bbox": None,
                "headers": [],
                "rows": [],
                "all_rows": [],
                "header": [],
                "body_rows": [],
                "confidence": "none",
            })
            table_labels.add(c["label"])

    extract = {
        "schema": SCHEMA_EXTRACT,
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "created_at": now_iso(),
        "source": {
            "path": str(pdf_path.resolve()),
            "filename": pdf_path.name,
            "sha256": sha256_file(pdf_path),
            "bytes": pdf_path.stat().st_size,
            "backend": backend,
        },
        "status": status,
        "title": title,
        "title_source": title_source,
        "authors": parsed_authors,
        "doi": _page_doi(pages_text),
        "abstract": abstract,
        "language": "zh" if is_cjk((title or "") + " " + (abstract or "") + " " + " ".join(pages_text[:2])) else "en",
        "page_count": page_count,
        "pages": pages,
        "sections": sections,
        "captions": all_captions,
        "figures": figures,
        "tables": tables,
        "limitations": limitation_sentences,
        "extraction_limitations": limitations,
        "caption_count": len(all_captions),
        "figure_count": len([f for f in figures if f.get("path")]),
        "table_count": len([t for t in tables if t.get("path")]),
        "metadata": {k: str(v) for k, v in (meta or {}).items() if v is not None},
    }
    # text-friendly view for the agent
    md = []
    md.append("# " + (title or pdf_path.stem))
    md.append("")
    md.append("- Source file: `%s`" % pdf_path.name)
    md.append("- PDF pages: %d (page numbers below are 1-based physical PDF pages)" % page_count)
    if extract["doi"]:
        md.append("- DOI: %s" % extract["doi"])
    md.append("- Extraction status: **%s**" % status)
    md.append("")
    if abstract:
        md.append("## Abstract (extracted)")
        md.append("")
        md.append(abstract)
        md.append("")
    for p in pages:
        md.append("---")
        md.append("")
        md.append("## Page %d" % p["page"])
        md.append("")
        md.append(p["text"].strip() or "_(no extractable text)_")
        md.append("")
    write_text(out_dir / "paper.md", "\n".join(md))
    save_json(out_dir / "extract.json", extract)
    return extract


def _failed_extract(pdf_path, out_dir, message, code, status):
    extract = {
        "schema": SCHEMA_EXTRACT,
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "created_at": now_iso(),
        "source": {"path": str(Path(pdf_path).resolve()), "filename": Path(pdf_path).name, "sha256": sha256_file(pdf_path), "bytes": Path(pdf_path).stat().st_size, "backend": "none"},
        "status": status,
        "title": "",
        "title_source": "not found",
        "authors": "",
        "doi": "",
        "abstract": "",
        "language": "en",
        "page_count": 0,
        "pages": [],
        "sections": [],
        "captions": [],
        "figures": [],
        "tables": [],
        "limitations": [],
        "extraction_limitations": [message],
        "failure_code": code,
        "caption_count": 0,
        "figure_count": 0,
        "table_count": 0,
        "metadata": {},
    }
    write_text(out_dir / "paper.md", "# Paper extraction failed\n\n- %s\n" % message)
    save_json(out_dir / "extract.json", extract)
    return extract


# ---------------------------------------------------------------------------
# text paper fallback
# ---------------------------------------------------------------------------

def extract_text_paper(path, out_dir) -> dict:
    path = Path(path)
    text = path.read_text(encoding="utf-8-sig", errors="replace")
    lines = [l for l in text.splitlines()]
    title = ""
    for line in lines:
        if line.strip().startswith("#"):
            title = re.sub(r"^#+\s*", "", line).strip()
            break
    if not title:
        title = path.stem
    sections = []
    current = {"title": "Body", "page": 1, "segments": [], "pages": [1]}
    for line in lines:
        m = re.match(r"^(#{1,3})\s+(.+)$", line)
        if m:
            if current["segments"]:
                sections.append(current)
            h = m.group(2).strip()
            current = {"title": h, "page": 1, "segments": [], "pages": [1], "text": ""}
        else:
            if not current["segments"]:
                current["segments"].append({"page": 1, "text": ""})
            current["segments"][0]["text"] = norm_space(current["segments"][0]["text"] + " " + line)
    if current["segments"]:
        sections.append(current)
    for sec in sections:
        sec["text"] = norm_space(_smart_join(s["text"] for s in sec["segments"]))
    abstract = ""
    for sec in sections:
        if re.search(r"abstract|摘要", sec["title"], re.I):
            abstract = sec["text"]
            break
    if not abstract:
        abstract = norm_space(_smart_join(sec["text"] for sec in sections if not re.search(r"reference|参考", sec["title"], re.I)))[:1600]
    caps = []
    for line in lines:
        m = _CAPTION_RE.match(line.strip())
        if m:
            label, kind = _canonical_label(m.group(1))
            caps.append({"label": label, "kind": kind, "caption": norm_space(line), "page": 1, "bbox": None})
    extract = {
        "schema": SCHEMA_EXTRACT,
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "created_at": now_iso(),
        "source": {"path": str(path.resolve()), "filename": path.name, "sha256": sha256_file(path), "bytes": path.stat().st_size, "backend": "text"},
        "status": "partial",
        "title": title,
        "title_source": "first markdown heading",
        "authors": "",
        "doi": (_DOI_RE.search(text).group(0) if _DOI_RE.search(text) else ""),
        "abstract": abstract,
        "language": "zh" if is_cjk(text[:4000]) else "en",
        "page_count": 1,
        "pages": [{"page": 1, "width": None, "height": None, "text": text, "line_count": len(lines)}],
        "sections": sections,
        "captions": caps,
        "figures": [],
        "tables": [],
        "limitations": [],
        "extraction_limitations": ["Input is a text/Markdown paper, not a PDF. Page numbers are not physical PDF pages; prefer section locators."],
        "caption_count": len(caps),
        "figure_count": 0,
        "table_count": 0,
        "metadata": {},
    }
    write_text(out_dir / "paper.md", text)
    save_json(out_dir / "extract.json", extract)
    return extract


def extract_paper(path, out_dir) -> dict:
    p = Path(path)
    ensure_dir(out_dir)
    if p.suffix.lower() == ".pdf":
        return extract_pdf(p, out_dir)
    if p.suffix.lower() in (".md", ".txt"):
        return extract_text_paper(p, out_dir)
    if p.suffix.lower() == ".docx":
        try:
            from docx import Document  # type: ignore
        except Exception as exc:
            return _failed_extract(p, out_dir, "python-docx is required to read .docx: %s" % exc, "docx_backend_missing", "failed")
        try:
            doc = Document(str(p))
            lines = []
            for para in doc.paragraphs:
                if para.text.strip():
                    lines.append(para.text.strip())
            for table in doc.tables:
                for row in table.rows:
                    cells = [c.text.strip() for c in row.cells]
                    if any(cells):
                        lines.append(" | ".join(cells))
            tmp_md = Path(out_dir) / "_paper_from_docx.md"
            write_text(tmp_md, "\n\n".join(lines) + "\n")
            result = extract_text_paper(tmp_md, out_dir)
            result.setdefault("source", {})["path"] = str(p.resolve())
            result["source"]["filename"] = p.name
            result["source"]["backend"] = "docx"
            result["source"]["sha256"] = sha256_file(p)
            result["source"]["bytes"] = p.stat().st_size
            if not result.get("title") or str(result.get("title", "")).startswith("_paper_from_docx"):
                result["title"] = lines[0] if lines else p.stem
            result.setdefault("extraction_limitations", []).append("DOCX text was read with python-docx; figures are not extracted and page numbering is synthetic.")
            if result.get("status") == "complete":
                result["status"] = "partial"
            save_json(Path(out_dir) / "extract.json", result)
            return result
        except Exception as exc:
            return _failed_extract(p, out_dir, "DOCX could not be read: %s" % exc, "docx_read_failed", "failed")
    return _failed_extract(p, out_dir, "Unsupported paper file type: %s" % p.suffix, "unsupported_paper_type", "failed")


# ---------------------------------------------------------------------------
# template inspection
# ---------------------------------------------------------------------------

def _geom(shape):
    def inch(v):
        return None if v is None else round(float(v) / 914400.0, 3)
    return {"x": inch(shape.left), "y": inch(shape.top), "w": inch(shape.width), "h": inch(shape.height)}


def _ph_type(ph):
    try:
        val = ph.placeholder_format.type
        return str(val).split()[0].strip()
    except Exception:
        return "UNKNOWN"


def _layout_placeholders(layout):
    out = []
    for ph in layout.placeholders:
        out.append({
            "idx": int(ph.placeholder_format.idx),
            "type": _ph_type(ph),
            "name": ph.name,
            "geometry": _geom(ph),
            "has_text": bool(ph.has_text_frame and ph.text.strip()),
        })
    return out


def _layout_kind(layout_info):
    types = {p["type"] for p in layout_info["placeholders"]}
    names = layout_info["name"].lower()
    has_title = bool(types & {"TITLE", "CENTER_TITLE"})
    if "title" in names and "content" in names and not ("two" in names or "two" in names):
        pass
    if "section" in names or "章节" in names:
        return "section"
    if ("title slide" in names or "cover" in names or "封面" in names) and "CENTER_TITLE" in types:
        return "title"
    if "picture" in names and "caption" in names:
        return "figure_caption"
    if "title only" in names or "仅标题" in names:
        return "title_only"
    if "blank" in names or "空白" in names:
        return "blank"
    if ("two content" in names or "两栏" in names) and "TITLE" in types:
        return "two_content"
    if "comparison" in names or "比较" in names:
        return "comparison"
    if has_title and len(types & {"BODY", "OBJECT"}) >= 2:
        return "two_content"
    if has_title and "PICTURE" in types:
        return "figure_caption"
    if has_title and types & {"BODY", "OBJECT"}:
        return "content"
    if has_title:
        return "title_only"
    if "SUBTITLE" in types and "CENTER_TITLE" in types:
        return "title"
    return "other"


def _theme_info(path):
    out = {"file": None, "major_font": None, "minor_font": None, "ea_font": None, "colors": {}, "fonts": {}}
    try:
        with zipfile.ZipFile(path) as zf:
            themes = sorted(n for n in zf.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n))
            if not themes:
                return out
            out["file"] = themes[0]
            root = ET.fromstring(zf.read(themes[0]))
            fs = root.find(".//a:fontScheme", NS)
            if fs is not None:
                for group in ("majorFont", "minorFont"):
                    node = fs.find("a:" + group, NS)
                    if node is not None:
                        latin = node.find("a:latin", NS)
                        ea = node.find("a:ea", NS)
                        cs = node.find("a:cs", NS)
                        out[group] = latin.get("typeface") if latin is not None else None
                        out["fonts"][group] = {
                            "latin": latin.get("typeface") if latin is not None else None,
                            "ea": ea.get("typeface") if ea is not None else None,
                            "cs": cs.get("typeface") if cs is not None else None,
                        }
                major = out["fonts"].get("majorFont", {})
                minor = out["fonts"].get("minorFont", {})
                out["major_font"] = major.get("latin")
                out["minor_font"] = minor.get("latin")
                out["ea_font"] = major.get("ea") or minor.get("ea")
            clr = root.find(".//a:clrScheme", NS)
            if clr is not None:
                for node in list(clr):
                    name = node.tag.split("}")[-1]
                    child = list(node)[0] if len(node) else None
                    if child is None:
                        continue
                    val = child.get("val") or child.get("lastClr")
                    if val:
                        out["colors"][name] = val.upper()
    except Exception:
        pass
    return out


def inspect_template(pptx_path) -> dict:
    pptx_path = Path(pptx_path)
    try:
        from pptx import Presentation  # type: ignore
    except Exception as exc:
        return {
            "schema": SCHEMA_TEMPLATE,
            "status": "failed",
            "error": "python-pptx is not available: %s" % exc,
            "path": str(pptx_path),
            "sha256": sha256_file(pptx_path) if pptx_path.exists() else None,
        }
    try:
        prs = Presentation(str(pptx_path))
    except Exception as exc:
        return {
            "schema": SCHEMA_TEMPLATE,
            "status": "failed",
            "error": "template cannot be opened: %s" % exc,
            "path": str(pptx_path),
            "sha256": sha256_file(pptx_path) if pptx_path.exists() else None,
        }
    masters = []
    layouts = []
    layout_global = 0
    for mi, master in enumerate(prs.slide_masters):
        m_layouts = []
        for li, layout in enumerate(master.slide_layouts):
            info = {
                "index": layout_global,
                "master_index": mi,
                "master_layout_index": li,
                "name": layout.name,
                "placeholders": _layout_placeholders(layout),
            }
            info["kind"] = _layout_kind(info)
            m_layouts.append(info)
            layouts.append(info)
            layout_global += 1
        masters.append({
            "index": mi,
            "name": getattr(master, "name", None) or ("Master %d" % (mi + 1)),
            "layout_count": len(m_layouts),
            "layouts": [l["name"] for l in m_layouts],
        })
    existing = []
    for idx, slide in enumerate(prs.slides, 1):
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text.strip():
                texts.append(norm_space(shape.text))
        existing.append({
            "index": idx,
            "layout": slide.slide_layout.name if slide.slide_layout else None,
            "text": clip_text(" | ".join(texts), 300),
        })
    width = round(prs.slide_width / 914400.0, 3) if prs.slide_width else None
    height = round(prs.slide_height / 914400.0, 3) if prs.slide_height else None
    theme = _theme_info(pptx_path)
    try:
        with zipfile.ZipFile(pptx_path) as zf:
            notes_master = any(re.match(r"ppt/notesMasters/notesMaster\d+\.xml$", n) for n in zf.namelist())
            notes_slides = len([n for n in zf.namelist() if re.match(r"ppt/notesSlides/", n)])
    except Exception:
        notes_master = False
        notes_slides = 0
    recommended = {}
    for kind in ("title", "section", "content", "figure_caption", "two_content", "title_only", "blank"):
        for l in layouts:
            if l["kind"] == kind:
                recommended[kind] = l["name"]
                break
    result = {
        "schema": SCHEMA_TEMPLATE,
        "status": "complete",
        "created_at": now_iso(),
        "path": str(pptx_path.resolve()),
        "filename": pptx_path.name,
        "sha256": sha256_file(pptx_path),
        "bytes": pptx_path.stat().st_size,
        "slide_size": {"width_in": width, "height_in": height, "aspect": round(width / height, 4) if width and height else None},
        "masters": masters,
        "layouts": layouts,
        "existing_slides": existing,
        "existing_slide_count": len(existing),
        "notes_master": notes_master,
        "existing_notes_slides": notes_slides,
        "theme": theme,
        "recommended": recommended,
        "capabilities": {
            "has_picture_placeholder": any(p["type"] == "PICTURE" for l in layouts for p in l["placeholders"]),
            "has_table_placeholder": any(p["type"] in ("TABLE",) for l in layouts for p in l["placeholders"]),
            "has_two_content": any(l["kind"] == "two_content" for l in layouts),
            "has_section_header": any(l["kind"] == "section" for l in layouts),
            "has_title_slide": any(l["kind"] == "title" for l in layouts),
        },
        "template_part_hashes": _template_part_hashes(pptx_path),
    }
    return result


def _template_part_hashes(pptx_path, prefixes=("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")):
    out = {}
    try:
        with zipfile.ZipFile(pptx_path) as zf:
            for name in sorted(zf.namelist()):
                if any(name.startswith(p) for p in prefixes) and name.endswith(".xml"):
                    out[name] = sha256_file_bytes(zf.read(name))
    except Exception:
        pass
    return out


def sha256_file_bytes(data: bytes) -> str:
    import hashlib
    return hashlib.sha256(data).hexdigest()


# ---------------------------------------------------------------------------
# prepare
# ---------------------------------------------------------------------------

def prepare(input_dir, work_dir) -> dict:
    work = ensure_dir(work_dir)
    inputs = discover_inputs(input_dir)
    if not inputs.get("ok"):
        save_json(work / "inputs.json", inputs)
        save_json(work / "prepared.json", {"ok": False, "created_at": now_iso(), "error": inputs.get("error"), "input_dir": str(input_dir), "work_dir": str(work)})
        return {"ok": False, "inputs": inputs}
    save_json(work / "inputs.json", inputs)
    if inputs.get("task_text"):
        write_text(work / "task.md", inputs.get("task_text") or "")
    paper_path = Path(inputs["paper"]) if inputs.get("paper") else None
    if paper_path and paper_path.exists():
        extract = extract_paper(paper_path, work)
    else:
        extract = {
            "schema": SCHEMA_EXTRACT, "status": "failed",
            "tool": {"name": TOOL_NAME, "version": VERSION},
            "created_at": now_iso(), "source": {"path": None, "filename": None, "sha256": None, "bytes": None, "backend": "none"},
            "title": "", "title_source": "not found", "authors": "", "doi": "", "abstract": "", "language": "en",
            "page_count": 0, "pages": [], "sections": [], "captions": [], "figures": [], "tables": [],
            "limitations": [], "extraction_limitations": ["No paper file was found in the input tree."],
            "caption_count": 0, "figure_count": 0, "table_count": 0, "metadata": {},
            "failure_code": "missing_paper",
        }
        save_json(work / "extract.json", extract)
        write_text(work / "paper.md", "# Paper not found\n\nNo paper PDF or paper-named text file was found in the input tree.\n")
    template_path = Path(inputs["template"]) if inputs.get("template") else None
    starting_path = Path(inputs["starting_deck"]) if inputs.get("starting_deck") else None
    mode = inputs.get("mode") or "generate"
    # In edit mode the starting deck's own masters/layouts/theme are the ones to
    # preserve, so it becomes the template reference for fonts/colours/layouts.
    template_source = None
    if mode == "edit" and starting_path and starting_path.exists():
        template_source = starting_path
    elif template_path and template_path.exists():
        template_source = template_path
    elif starting_path and starting_path.exists():
        template_source = starting_path
    template = {"schema": SCHEMA_TEMPLATE, "status": "missing", "path": None, "sha256": None, "error": "No template was provided in the input tree.", "layouts": [], "masters": [], "existing_slides": []}
    if template_source is not None:
        template = inspect_template(template_source)
    save_json(work / "template.json", template)
    input_template_info = None
    if template_path and template_path.exists() and template_source != template_path:
        input_template_info = inspect_template(template_path)
        save_json(work / "input_template.json", input_template_info)
    # starting-deck inventory (read-only)
    start_deck_info = None
    if starting_path and starting_path.exists():
        try:
            from deck_edit import inspect_deck
            start_deck_info = inspect_deck(starting_path)
        except Exception as exc:
            start_deck_info = {"schema": "tfit-deck/1.0", "status": "failed", "path": str(starting_path), "error": str(exc)}
        save_json(work / "start_deck.json", start_deck_info)
    # template baseline used for edit-mode integrity checks: the edit base's own
    # masters/layouts/theme.  A generate-mode build records the input template
    # hashes in its build manifest separately.
    baseline_source = starting_path if starting_path and starting_path.exists() else template_path
    baseline = {}
    if baseline_source is not None and baseline_source.exists():
        baseline = {
            "source": "starting_deck" if baseline_source == starting_path else "template",
            "path": str(baseline_source.resolve()),
            "sha256": sha256_file(baseline_source),
            "hashes": _template_part_hashes(baseline_source),
        }
    save_json(work / "template_baseline.json", baseline)
    prepared = {
        "ok": True,
        "created_at": now_iso(),
        "input_dir": str(Path(input_dir).resolve()),
        "work_dir": str(work.resolve()),
        "case_id": inputs.get("case_id"),
        "mode": mode,
        "edit_intent": inputs.get("edit_intent"),
        "starting_deck": str(starting_path.resolve()) if starting_path and starting_path.exists() else None,
        "starting_deck_info": {"status": (start_deck_info or {}).get("status"), "slide_count": (start_deck_info or {}).get("slide_count"), "sha256": (start_deck_info or {}).get("sha256")} if start_deck_info else None,
        "template_baseline": baseline,
        "data_files": inputs.get("data_files", []),
        "image_files": inputs.get("image_files", []),
        "paper": {
            "path": inputs.get("paper"),
            "status": extract.get("status"),
            "page_count": extract.get("page_count"),
            "title": extract.get("title"),
            "backend": extract.get("source", {}).get("backend"),
            "sha256": extract.get("source", {}).get("sha256"),
            "figures": extract.get("figure_count"),
            "tables": extract.get("table_count"),
            "limitations": extract.get("extraction_limitations", []),
        },
        "template": {
            "path": inputs.get("template") or (str(starting_path.resolve()) if starting_path and starting_path.exists() else None),
            "effective_inspection_source": str(template_source.resolve()) if template_source is not None else None,
            "status": template.get("status"),
            "sha256": template.get("sha256"),
            "layout_count": len(template.get("layouts", [])),
            "existing_slide_count": template.get("existing_slide_count"),
            "capabilities": template.get("capabilities"),
            "limitations": [template["error"]] if template.get("error") else [],
            "input_template": str(template_path.resolve()) if template_path and template_path.exists() else None,
        },
        "constraints": inputs.get("constraints"),
        "output_contract": inputs.get("output_contract"),
        "notes": inputs.get("notes", []),
        "paths": {
            "paper_md": "paper.md",
            "extract_json": "extract.json",
            "template_json": "template.json",
            "template_baseline_json": "template_baseline.json",
            "start_deck_json": "start_deck.json" if start_deck_info else None,
            "inputs_json": "inputs.json",
            "plan_path": "deck.plan.json",
        },
    }
    save_json(work / "prepared.json", prepared)
    return {"ok": True, "inputs": inputs, "extract": extract, "template": template, "prepared": prepared}


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def selftest_ingest() -> int:
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_label():
        assert _canonical_label("Fig. 2")[0] == "Figure 2"
        assert _canonical_label("Figure 3A")[1] == "figure"
        assert _canonical_label("Table 1")[0] == "Table 1"
        assert _canonical_label("Extended Data Fig. 4")[0] == "Extended Data Figure 4"
        assert _canonical_label("图 2")[1] == "figure"

    def t_heading():
        assert _heading_candidate("2.1 Study design", 12, True, 10, 2, False)
        assert _heading_candidate("Results", 12, True, 10, 3, False) == "Results"
        assert not _heading_candidate("This is a normal sentence that is long enough to fail a heading check.", 10, False, 10, 2, False)

    def t_constraints():
        c = extract_constraints({"constraints": {"max_slides": 10, "duration_minutes": 12}}, "Deck must have at most 10 slides for a 12 minute talk. Audience: first-year PhD students.")
        assert c["max_slides"] == 10, c
        assert c["duration_min"] == 12, c
        assert c["audience"].lower().startswith("first-year")
        c2 = extract_constraints({"output_contract": {"slide_count": 8}}, "Create exactly 8 slides.")
        assert c2["slide_count"] == 8, c2

    def t_caption():
        blocks = [
            {"bbox": [10, 10, 200, 30], "text": "Figure 1 | A synthetic response curve."},
            {"bbox": [10, 40, 200, 60], "text": "Figure 2 shows the response over time."},
        ]
        caps = _caption_blocks(blocks)
        assert len(caps) == 1 and caps[0]["label"] == "Figure 1", caps
        assert _CAPTION_RE.match("Table 2. Cohort characteristics").group(1).lower().startswith("table")

    def t_env_discovery():
        info = environment_info(include_fonts=False)
        assert "pptx" in info["libraries"]

    for name, fn in [
        ("caption label canonicalization", t_label),
        ("heading heuristic", t_heading),
        ("constraint extraction", t_constraints),
        ("caption detection", t_caption),
        ("environment capability report", t_env_discovery),
    ]:
        check(name, fn)
    failed = [c for c in checks if not c[1]]
    for name, ok, detail in checks:
        print(("PASS " if ok else "FAIL ") + name + ((" :: " + detail) if detail else ""))
    print("paper_ingest self-test: %d passed, %d failed" % (len(checks) - len(failed), len(failed)))
    return 1 if failed else 0


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Extract a paper PDF and inspect a PowerPoint template.")
    parser.add_argument("--prepare", action="store_true", help="discover inputs, extract the paper and inspect the template")
    parser.add_argument("--input", help="input directory containing case.json, task.md, paper and template")
    parser.add_argument("--work", help="work directory for extraction outputs")
    parser.add_argument("--pdf", help="explicit paper PDF path")
    parser.add_argument("--pptx", help="explicit template .pptx/.potx path")
    parser.add_argument("--out", help="output directory for --pdf/--pptx direct extraction")
    parser.add_argument("--self-test", action="store_true", help="run built-in checks and exit")
    parser.add_argument("--version", action="store_true", help="print version and exit")
    args = parser.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_ingest()
    if args.prepare:
        if not args.input or not args.work:
            parser.error("--prepare requires --input and --work")
        res = prepare(args.input, args.work)
        if not res.get("ok"):
            print("prepare failed: %s" % res.get("inputs", {}).get("error"))
            return 1
        prep = res["prepared"]
        print("Prepared work dir: %s" % prep["work_dir"])
        print("Paper: %s (%s pages, status=%s)" % (prep["paper"]["path"], prep["paper"]["page_count"], prep["paper"]["status"]))
        print("Template: %s (%s layouts, status=%s)" % (prep["template"]["path"], prep["template"]["layout_count"], prep["template"]["status"]))
        print("Case id: %s" % prep["case_id"])
        print("Next: read work/paper.md, work/extract.json, work/template.json and work/deck.plan.json")
        return 0
    if args.pdf or args.pptx:
        if not args.out:
            parser.error("--pdf/--pptx require --out")
        out = ensure_dir(args.out)
        if args.pdf:
            res = extract_paper(args.pdf, out)
            print("Extracted %s pages; status=%s" % (res.get("page_count"), res.get("status")))
        if args.pptx:
            res = inspect_template(args.pptx)
            save_json(out / "template.json", res)
            print("Template layouts=%d; status=%s" % (len(res.get("layouts", [])), res.get("status")))
        return 0
    parser.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
