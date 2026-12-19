#!/usr/bin/env python3
"""templatefit_batch - whole-deck batch rules applied after the template build.

These rules are intentionally uniform across every slide (not just the first
few), and they only touch slide-level shapes, never the template's masters,
layouts or theme:

  1. a slide-number field on every content slide (cover excluded by policy),
  2. a source-locator strip on every slide, resized so it cannot collide with
     the page number, with its height reduced only when the text truly wraps,
  3. caption boxes sized to their text at a readable 8.5-9.5 pt with the
     manifest's recorded boxes updated so the render audit stays truthful,
  4. an optional, explicitly recorded font fallback: when a theme font is not
     installed, runs that would be substituted silently in export get an
     installed fallback and the mapping is written to font_plan.json.  With
     --font-policy theme the template fonts are left untouched and only
     reported.
"""
from __future__ import annotations

import argparse
import json
import sys
import uuid
from functools import lru_cache
from pathlib import Path

from skill_common import (
    TOOL_NAME,
    VERSION,
    ensure_dir,
    is_cjk,
    load_json,
    make_issue,
    norm_space,
    now_iso,
    save_json,
    sha256_file,
)

try:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # type: ignore
    from pptx.oxml.ns import qn  # type: ignore
    from lxml import etree  # type: ignore
    HAS_PPTX = True
except Exception:  # pragma: no cover
    Presentation = None
    HAS_PPTX = False

from templatefit_extract import est_text_height_in


# ---------------------------------------------------------------------------
# shape helpers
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


def _bbox(shape):
    try:
        return {
            "x": round(float(shape.left) / 914400.0, 3),
            "y": round(float(shape.top) / 914400.0, 3),
            "w": round(float(shape.width) / 914400.0, 3),
            "h": round(float(shape.height) / 914400.0, 3),
        }
    except Exception:
        return None


def _runs_of(shape):
    out = []
    try:
        if getattr(shape, "has_text_frame", False):
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    out.append(r)
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            out.append(r)
    except Exception:
        pass
    return out


def _placeholder_type(shape):
    try:
        if shape.is_placeholder:
            return str(shape.placeholder_format.type)
    except Exception:
        pass
    return ""


def _ensure_ea(rpr, typeface):
    """Set a:ea on a run properties element while keeping schema child order."""
    tag = qn("a:ea")
    for child in list(rpr):
        if child.tag == tag:
            child.set("typeface", typeface)
            return
    ea = etree.SubElement(rpr, tag)
    ea.set("typeface", typeface)
    after = {qn("a:cs"), qn("a:sym"), qn("a:hlinkClick"), qn("a:hlinkMouseOver"),
             qn("a:rtl"), qn("a:extLst")}
    children = list(rpr)
    idx = len(children) - 1
    for i, child in enumerate(children[:-1]):
        if child.tag in after:
            idx = i
            break
    if idx != len(children) - 1:
        rpr.remove(ea)
        rpr.insert(idx, ea)


def _set_ea(run, typeface):
    rpr = run._r.get_or_add_rPr()
    _ensure_ea(rpr, typeface)


def _source_color(slide, template_info):
    try:
        from deck_build import _source_text  # type: ignore
        c = _source_text(slide, template_info)
        return str(c)
    except Exception:
        return "404040"


# ---------------------------------------------------------------------------
# font inventory and fallback
# ---------------------------------------------------------------------------

_CJK_SANS = [
    "Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC", "Source Han Sans CN",
    "Microsoft YaHei", "PingFang SC", "WenQuanYi Zen Hei", "WenQuanYi Micro Hei",
    "SimHei", "Heiti SC", "Arial Unicode MS", "DejaVu Sans",
]
_CJK_SERIF = [
    "Noto Serif CJK SC", "Noto Serif SC", "Source Han Serif SC", "SimSun",
    "Songti SC", "AR PL UMing CN", "DejaVu Serif",
]
_LATIN_SANS = ["Arial", "Liberation Sans", "Helvetica", "DejaVu Sans", "Calibri", "Carlito", "Noto Sans", "Segoe UI"]
_LATIN_SERIF = ["Times New Roman", "Liberation Serif", "DejaVu Serif", "Cambria", "Caladea", "Georgia", "Noto Serif"]


def _available_norm():
    try:
        from render_check import _available_fonts, _clean_font_name  # type: ignore
    except Exception:
        return None, None, None
    fams, source = _available_fonts()
    if not fams:
        return None, source, _clean_font_name
    return {_clean_font_name(x) for x in fams}, source, _clean_font_name


def _aliases():
    try:
        from render_check import _FONT_ALIASES  # type: ignore
        return _FONT_ALIASES
    except Exception:
        return {}


def _has_font(fam, avail, clean, aliases):
    if not fam:
        return True
    if avail is None:
        return None
    n = clean(fam)
    if n in avail:
        return True
    for alias in aliases.get(n, []):
        if clean(alias) in avail:
            return True
    return False


def _is_serif(fam):
    s = (fam or "").lower().replace(" ", "")
    return any(k in s for k in ("serif", "cambria", "georgia", "times", "roman", "garamond",
                                "palatino", "song", "宋", "mincho", "bookman", "century"))


@lru_cache(maxsize=128)
def _font_file(family, cjk=False):
    try:
        from deck_build import _find_font_file  # type: ignore
        p = _find_font_file(family, False, cjk)
        if p and Path(p).exists():
            return str(p)
    except Exception:
        pass
    return None


@lru_cache(maxsize=128)
def _font_codepoints(path):
    try:
        from fontTools.ttLib import TTFont  # type: ignore
        tt = TTFont(str(path), fontNumber=0, lazy=True)
        cmap = tt.getBestCmap() or {}
        out = frozenset(cmap.keys())
        try:
            tt.close()
        except Exception:
            pass
        return out
    except Exception:
        return None


def _missing_chars(font_path, chars):
    cps = _font_codepoints(font_path) if font_path else None
    if not cps:
        return []
    return [ch for ch in chars if ord(ch) not in cps]


def _glyph_coverage(req, slides_text):
    """Check that the theme fonts can actually draw every non-space character.

    When a theme font lacks glyphs (for example CJK text with an empty East
    Asian theme font), the first installed font that covers them is recorded as
    a run-level fallback so the exported deck never shows tofu boxes.
    """
    chars_all = set(str(slides_text or ""))
    cjk_chars = sorted(ch for ch in chars_all if ord(ch) >= 0x2E80 and not ch.isspace())
    latin_chars = sorted(ch for ch in chars_all if 32 <= ord(ch) < 0x2E80 and not ch.isspace())
    coverage = {"checked": False, "roles": {}, "glyph_fallbacks": []}
    for role, fam in (req or {}).items():
        is_ea = str(role).endswith("_ea")
        chars = cjk_chars if is_ea else latin_chars
        if not chars or not fam:
            continue
        path = _font_file(fam, is_ea)
        if not path:
            coverage["roles"][role] = {"font": fam, "font_file": None, "checked_chars": len(chars),
                                       "status": "font_file_unknown"}
            continue
        coverage["checked"] = True
        missing = _missing_chars(path, chars)
        coverage["roles"][role] = {
            "font": fam, "font_file": Path(path).name, "checked_chars": len(chars),
            "missing": "".join(missing), "status": "ok" if not missing else "missing_glyphs",
        }
        if not missing:
            continue
        if is_ea:
            pool = (_CJK_SERIF + _CJK_SANS) if _is_serif(fam) else (_CJK_SANS + _CJK_SERIF)
        else:
            pool = (_LATIN_SERIF + _LATIN_SANS + _CJK_SANS) if _is_serif(fam) else (_LATIN_SANS + _LATIN_SERIF + _CJK_SANS)
        picked = None
        for cand in pool:
            cpath = _font_file(cand, is_ea)
            if not cpath:
                continue
            if not _missing_chars(cpath, missing):
                picked = cand
                break
        coverage["glyph_fallbacks"].append({
            "role": role, "requested": fam, "fallback": picked,
            "missing": "".join(missing),
            "reason": ("theme font lacks required glyphs; affected runs use an installed covering font"
                       if picked else "theme font lacks required glyphs and no installed fallback covers them"),
        })
    return coverage


def _pick_fallback(requested, avail, clean, aliases, kind="latin"):
    if avail is None:
        return None
    pool = []
    if kind == "ea":
        pool = _CJK_SERIF + _CJK_SANS if _is_serif(requested) else _CJK_SANS
        pool += _CJK_SERIF + _CJK_SANS
        pool += _LATIN_SERIF if _is_serif(requested) else _LATIN_SANS
    else:
        pool = _LATIN_SERIF + _CJK_SERIF if _is_serif(requested) else _LATIN_SANS + _CJK_SANS
    for name in pool:
        if clean(name) in avail:
            return name
    return None


def build_font_plan(template_info, slides_text, font_policy="auto"):
    theme = (template_info or {}).get("theme") or {}
    fonts = theme.get("fonts") or {}
    major = fonts.get("majorFont") or {}
    minor = fonts.get("minorFont") or {}
    req = {
        "major_latin": major.get("latin") or theme.get("major_font") or "",
        "minor_latin": minor.get("latin") or theme.get("minor_font") or "",
        "major_ea": major.get("ea") or theme.get("ea_font") or "",
        "minor_ea": minor.get("ea") or theme.get("ea_font") or "",
    }
    avail, source, clean = _available_norm()
    aliases = _aliases()
    plan = {
        "schema": "tfit-fonts/1.0",
        "created_at": now_iso(),
        "policy": font_policy,
        "inventory_source": source,
        "inventory_available": avail is not None,
        "theme_fonts": req,
        "has_cjk_text": is_cjk(slides_text),
        "checks": {},
        "fallbacks": {},
        "applied": False,
        "applied_runs": 0,
        "note": "",
    }
    for role, fam in req.items():
        state = _has_font(fam, avail, clean, aliases) if clean else None
        plan["checks"][role] = {"font": fam, "status": {True: "available", False: "not_installed", None: "unknown"}[state]}
        if state is False:
            fallback = _pick_fallback(fam, avail, clean, aliases, "ea" if role.endswith("_ea") else "latin")
            if fallback:
                plan["fallbacks"][role] = {"requested": fam, "fallback": fallback}
            else:
                plan["fallbacks"][role] = {"requested": fam, "fallback": None,
                                           "reason": "no installed fallback found"}
    if avail is None:
        plan["note"] = "No font inventory tool (fc-list) was available; theme fonts were not changed and export substitution is reported by the render audit."
    elif not plan["fallbacks"]:
        plan["note"] = "All theme fonts are installed; no font override was written."
    elif font_policy == "theme":
        plan["note"] = "Theme fonts are not installed, but policy=theme keeps them unchanged; the render audit reports any substitution."
    else:
        plan["note"] = "Missing theme fonts are replaced at run level with installed fallbacks so the exported PDF does not substitute silently; the theme part itself is untouched."
    coverage = _glyph_coverage(req, slides_text)
    plan["coverage"] = coverage
    plan["glyph_fallbacks"] = coverage.get("glyph_fallbacks") or []
    if coverage.get("glyph_fallbacks"):
        parts = []
        for g in coverage["glyph_fallbacks"]:
            miss = g.get("missing") or ""
            shown = miss if len(miss) <= 24 else miss[:24] + "…"
            parts.append("%s: %s -> %s (missing %d glyph(s): %s)" % (
                g.get("role"), g.get("requested") or "(empty)", g.get("fallback") or "NONE",
                len(miss), shown))
        if font_policy == "auto":
            plan["note"] = ("Theme fonts are installed but lack required glyphs; run-level glyph fallbacks "
                            "were applied so no tofu boxes appear. " + "; ".join(parts) + ".")
        else:
            plan["note"] = (plan.get("note") or "") + " Glyph coverage check: " + "; ".join(parts) + "."
    return plan


def apply_font_plan(prs, plan):
    """Write planned theme/glyph fallbacks into runs and charts; count affected runs."""
    if plan.get("policy") != "auto":
        return 0
    fb = plan.get("fallbacks") or {}
    glyph = plan.get("glyph_fallbacks") or []
    if not fb and not glyph:
        return 0
    major_latin = (fb.get("major_latin") or {}).get("fallback")
    minor_latin = (fb.get("minor_latin") or {}).get("fallback")
    major_ea = (fb.get("major_ea") or {}).get("fallback")
    minor_ea = (fb.get("minor_ea") or {}).get("fallback")
    theme = plan.get("theme_fonts") or {}
    glyph_latin, glyph_ea = {}, {}
    for g in glyph:
        if not g.get("fallback"):
            continue
        key = g.get("role") or ""
        miss = set(g.get("missing") or "")
        if key.endswith("_ea"):
            glyph_ea[key] = (miss, g["fallback"])
        elif key.endswith("_latin"):
            glyph_latin[key] = (miss, g["fallback"])
    count = 0
    for slide in prs.slides:
        for shape in _iter_all(slide.shapes):
            ptype = _placeholder_type(shape)
            is_title = ptype in ("TITLE (13)", "CENTER_TITLE (13)", "TITLE", "CENTER_TITLE") or "TITLE" in ptype
            if getattr(shape, "has_text_frame", False):
                for p in shape.text_frame.paragraphs:
                    for run in p.runs:
                        text = run.text or ""
                        if not text.strip():
                            continue
                        role_latin = major_latin if is_title else minor_latin
                        role_ea = major_ea if is_title else minor_ea
                        explicit = run.font.name
                        if explicit:
                            # only override an explicit font when it is one of the
                            # missing theme fonts (never a deliberate local choice)
                            if any(explicit == v.get("requested") for v in fb.values()):
                                target = role_latin if explicit == theme.get("major_latin") else minor_latin
                                if target:
                                    run.font.name = target
                                    count += 1
                        elif role_latin:
                            run.font.name = role_latin
                            count += 1
                        key_l = "major_latin" if is_title else "minor_latin"
                        key_e = "major_ea" if is_title else "minor_ea"
                        gl = glyph_latin.get(key_l)
                        if gl and any(ch in gl[0] for ch in text):
                            run.font.name = gl[1]
                            count += 1
                        if is_cjk(text) and role_ea:
                            rpr = run._r.get_or_add_rPr()
                            ea = rpr.find(qn("a:ea"))
                            if ea is None:
                                _set_ea(run, role_ea)
                                count += 1
                            elif ea.get("typeface") in (theme.get("major_ea"), theme.get("minor_ea")):
                                ea.set("typeface", role_ea)
                                count += 1
                        ge = glyph_ea.get(key_e)
                        if ge and any(ch in ge[0] for ch in text):
                            _set_ea(run, ge[1])
                            count += 1
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        for p in cell.text_frame.paragraphs:
                            for run in p.runs:
                                if not (run.text or "").strip():
                                    continue
                                if minor_latin and (run.font.name is None or any(run.font.name == v.get("requested") for v in fb.values())):
                                    run.font.name = minor_latin
                                    count += 1
                                gl = glyph_latin.get("minor_latin")
                                if gl and any(ch in gl[0] for ch in run.text):
                                    run.font.name = gl[1]
                                    count += 1
                                if is_cjk(run.text) and minor_ea:
                                    rpr = run._r.get_or_add_rPr()
                                    ea = rpr.find(qn("a:ea"))
                                    if ea is None:
                                        _set_ea(run, minor_ea)
                                        count += 1
                                ge = glyph_ea.get("minor_ea")
                                if ge and any(ch in ge[0] for ch in run.text):
                                    _set_ea(run, ge[1])
                                    count += 1
            if getattr(shape, "has_chart", False):
                try:
                    chart = shape.chart
                    cur = chart.font.name
                    target = minor_latin
                    if cur is None and target:
                        chart.font.name = target
                        count += 1
                    elif cur and any(cur == v.get("requested") for v in fb.values()) and minor_latin:
                        chart.font.name = minor_latin
                        count += 1
                except Exception:
                    pass
    return count


# ---------------------------------------------------------------------------
# page numbers, source strip, captions
# ---------------------------------------------------------------------------

def _add_page_number(slide, number, sw, sh, color, minor):
    tb = slide.shapes.add_textbox(Inches(sw - 1.15), Inches(sh - 0.34), Inches(0.62), Inches(0.24))
    tb.name = "PageNumber"
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    try:
        tf.vertical_anchor = MSO_ANCHOR.BOTTOM
    except Exception:
        pass
    p = tf.paragraphs[0]
    try:
        p.alignment = PP_ALIGN.RIGHT
    except Exception:
        pass
    fld = etree.SubElement(p._p, qn("a:fld"))
    fld.set("id", "{%s}" % str(uuid.uuid4()).upper())
    fld.set("type", "slidenum")
    rpr = etree.SubElement(fld, qn("a:rPr"))
    rpr.set("lang", "en-US")
    rpr.set("sz", "900")
    fill = etree.SubElement(rpr, qn("a:solidFill"))
    clr = etree.SubElement(fill, qn("a:srgbClr"))
    clr.set("val", color)
    latin = etree.SubElement(rpr, qn("a:latin"))
    latin.set("typeface", minor or "+mn-lt")
    t = etree.SubElement(fld, qn("a:t"))
    t.text = str(number)
    return tb


def _fit_source_locator(shape, sw, sh, force_pt=None, force_height=None):
    """Resize the source strip so the page number gets its own corner."""
    text = norm_space(shape.text) if getattr(shape, "has_text_frame", False) else ""
    width = max(2.0, sw - 1.9)
    try:
        shape.left = Inches(0.5)
        shape.width = Inches(width)
    except Exception:
        pass
    current_pt = 8.5
    for r in _runs_of(shape):
        if r.font.size is not None:
            try:
                current_pt = float(r.font.size.pt)
                break
            except Exception:
                pass
    lines = 1
    for pt in (current_pt, 8.0, 7.5):
        lines = 0
        em_cap = max(1.0, (width * 72.0) / max(6.0, pt))
        for seg in text.split("\n"):
            em = len([c for c in seg if ord(c) > 0x2E7F]) * 1.0 + len([c for c in seg if ord(c) <= 0x2E7F]) * 0.55
            lines += max(1, int(-(-em // em_cap)))
        if lines <= 1:
            current_pt = pt
            break
        current_pt = pt
    if force_pt is not None:
        current_pt = float(force_pt)
    height = 0.24 if lines <= 1 else 0.38
    if force_height is not None:
        height = float(force_height)
    try:
        shape.height = Inches(height)
        shape.top = Inches(max(0.4, sh - 0.10 - height))
    except Exception:
        pass
    for r in _runs_of(shape):
        try:
            r.font.size = Pt(current_pt)
        except Exception:
            pass
    return {"width": width, "height": height, "font_pt": current_pt, "lines": lines}


def _source_required_style(shapes, sw, sh):
    """One font size and one height for every source strip in the deck."""
    width = max(2.0, sw - 1.9)
    texts = [norm_space(s.text) if getattr(s, "has_text_frame", False) else "" for s in shapes]
    for pt in (8.5, 8.0, 7.5):
        em_cap = max(1.0, (width * 72.0) / max(6.0, pt))
        ok = True
        for text in texts:
            for seg in text.split("\n"):
                em = len([c for c in seg if ord(c) > 0x2E7F]) * 1.0 + len([c for c in seg if ord(c) <= 0x2E7F]) * 0.55
                if em > em_cap:
                    ok = False
                    break
            if not ok:
                break
        if ok:
            return {"font_pt": pt, "height": 0.24, "width": width, "lines": 1}
    return {"font_pt": 7.5, "height": 0.38, "width": width, "lines": 2}


def _fit_caption(shape, sh):
    text = norm_space(shape.text) if getattr(shape, "has_text_frame", False) else ""
    if not text:
        return None
    try:
        width = float(shape.width) / 914400.0
        height = float(shape.height) / 914400.0
        top = float(shape.top) / 914400.0
    except Exception:
        return None
    pt = 9.5
    for r in _runs_of(shape):
        if r.font.size is not None:
            try:
                pt = float(r.font.size.pt)
                break
            except Exception:
                pass
    for candidate in (pt, 9.0, 8.5, 8.0):
        needed = est_text_height_in([text], width, candidate, para_gap=0.02) + 0.03
        if needed <= height + 0.001:
            if candidate != pt:
                for r in _runs_of(shape):
                    try:
                        r.font.size = Pt(candidate)
                    except Exception:
                        pass
            return {"font_pt": candidate, "height": round(height, 3), "needed": round(needed, 3)}
    # still too tall: grow downward, capped by the bottom safe area
    max_h = max(0.2, sh - 0.42 - top)
    new_h = min(max_h, max(height, needed))
    try:
        shape.height = Inches(new_h)
    except Exception:
        pass
    for r in _runs_of(shape):
        try:
            r.font.size = Pt(8.0)
        except Exception:
            pass
    return {"font_pt": 8.0, "height": round(new_h, 3), "needed": round(needed, 3)}


def _update_manifest_targets(manifest, prs, plan):
    by_slide = {s.get("index"): s for s in manifest.get("slides", [])}
    updated = 0
    for i, slide in enumerate(prs.slides, 1):
        rec = by_slide.get(i)
        if not rec:
            continue
        # map shapes by name + text prefix
        shapes = list(_iter_all(slide.shapes))
        for target in rec.get("text_targets", []):
            role = target.get("role")
            if role not in ("source_locator", "caption"):
                continue
            text = target.get("text", "")
            match = None
            for sh in shapes:
                if not getattr(sh, "has_text_frame", False):
                    continue
                if role == "source_locator" and getattr(sh, "name", "") == "SourceLocator":
                    match = sh
                    break
                if role == "caption" and getattr(sh, "name", "") in ("FigureCaption", "TableCaption", "ChartCaption"):
                    if norm_space(sh.text)[:60] == norm_space(text)[:60]:
                        match = sh
                        break
            if match is not None:
                b = _bbox(match)
                if b:
                    target["bbox"] = b
                    updated += 1
    return updated


def apply_batch_rules(work, out, font_policy="auto"):
    work = Path(work)
    out = Path(out)
    if not HAS_PPTX:
        raise RuntimeError("python-pptx is required to apply the batch rules")
    deck_path = out / "deck.pptx"
    if not deck_path.exists():
        raise RuntimeError("deck.pptx was not found in %s; run adapt first" % out)
    template_info = load_json(work / "template.json", {}) or {}
    prepared = load_json(work / "prepared.json", {}) or {}
    manifest = load_json(out / "build_manifest.json", {}) or {}
    plan = load_json(out / "outline.json", {}) or load_json(work / "adapt_plan.json", {}) or {}
    prs = Presentation(str(deck_path))
    sw = float(prs.slide_width) / 914400.0
    sh = float(prs.slide_height) / 914400.0
    theme = template_info.get("theme") or {}
    minor = theme.get("minor_font") or ""
    lang = ((prepared.get("constraints") or {}).get("language") or (plan.get("meta") or {}).get("language") or "en")
    lang = "zh" if str(lang).lower().startswith("zh") else "en"
    slides = list(prs.slides)
    total = len(slides)
    page_policy = "skip_cover" if total > 1 else "number_all"
    rules = []
    source_shapes = 0
    caption_shapes = 0
    numbers = []
    all_source_shapes = []
    for slide in slides:
        for shape in _iter_all(slide.shapes):
            if getattr(shape, "name", "") == "SourceLocator":
                all_source_shapes.append(shape)
    source_style = _source_required_style(all_source_shapes, sw, sh) if all_source_shapes else None
    for i, slide in enumerate(slides, 1):
        color = _source_color(slide, template_info)
        for shape in list(_iter_all(slide.shapes)):
            name = getattr(shape, "name", "")
            if name == "SourceLocator":
                info = _fit_source_locator(shape, sw, sh,
                                           force_pt=(source_style or {}).get("font_pt"),
                                           force_height=(source_style or {}).get("height"))
                source_shapes += 1
                rules.append({"slide": i, "rule": "source_strip_fit", **info})
            elif name in ("FigureCaption", "TableCaption", "ChartCaption"):
                info = _fit_caption(shape, sh)
                if info:
                    caption_shapes += 1
                    rules.append({"slide": i, "rule": "caption_fit", "name": name, **info})
        include_number = not (page_policy == "skip_cover" and i == 1)
        if include_number:
            if not any(getattr(s, "name", "") == "PageNumber" for s in slide.shapes):
                _add_page_number(slide, i, sw, sh, color, minor)
            numbers.append({"slide": i, "number": i})
    # font fallback policy
    all_text = []
    for slide in slides:
        for shape in _iter_all(slide.shapes):
            if getattr(shape, "has_text_frame", False):
                all_text.append(shape.text)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        all_text.append(cell.text)
    font_plan = build_font_plan(template_info, "\n".join(all_text), font_policy=font_policy)
    applied_runs = 0
    if font_plan.get("policy") == "auto" and (font_plan.get("fallbacks") or font_plan.get("glyph_fallbacks")):
        applied_runs = apply_font_plan(prs, font_plan)
        font_plan["applied"] = applied_runs > 0
        font_plan["applied_runs"] = applied_runs
    save_json(work / "font_plan.json", font_plan)
    prs.save(str(deck_path))
    # refresh manifest boxes for the shapes we resized
    updated = _update_manifest_targets(manifest, prs, plan)
    manifest["batch"] = {
        "applied_at": now_iso(),
        "page_number_policy": page_policy,
        "page_numbers": len(numbers),
        "source_strips": source_shapes,
        "source_style": source_style,
        "captions_fitted": caption_shapes,
        "font_policy": font_plan.get("policy"),
        "font_fallbacks": font_plan.get("fallbacks") or {},
        "glyph_fallbacks": font_plan.get("glyph_fallbacks") or [],
        "font_applied_runs": applied_runs,
        "manifest_targets_updated": updated,
        "rules": rules,
    }
    save_json(out / "build_manifest.json", manifest)
    report = {
        "schema": "tfit-batch/1.0",
        "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "deck": str(deck_path.resolve()),
        "deck_sha256": sha256_file(deck_path),
        "slide_count": total,
        "page_number_policy": page_policy,
        "page_numbers": numbers,
        "source_strips": source_shapes,
        "source_style": source_style,
        "captions_fitted": caption_shapes,
        "font_plan": font_plan,
        "rules": rules,
        "manifest_targets_updated": updated,
    }
    save_json(out / "batch_report.json", report)
    if (out / "font_plan.json").exists() or True:
        save_json(out / "font_plan.json", font_plan)
    return report


def selftest_batch():
    import tempfile
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_ea_order():
        if not HAS_PPTX:
            return
        from pptx import Presentation
        from pptx.util import Inches
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = "中文 abc"
        r.font.name = "Arial"
        _set_ea(r, "Noto Sans CJK SC")
        rpr = r._r.rPr
        tags = [c.tag.split("}")[-1] for c in rpr]
        assert "ea" in tags and "latin" in tags
        assert tags.index("latin") < tags.index("ea"), tags

    def t_font_plan():
        tinfo = {"theme": {"major_font": "Cambria", "minor_font": "Calibri",
                           "fonts": {"majorFont": {"latin": "Cambria", "ea": "SimSun"},
                                     "minorFont": {"latin": "Calibri", "ea": "SimSun"}}}}
        plan = build_font_plan(tinfo, "中文 text", "auto")
        assert "checks" in plan and "fallbacks" in plan

    def t_rules():
        if not HAS_PPTX:
            return
        from pptx import Presentation
        from pptx.util import Inches
        with tempfile.TemporaryDirectory(prefix="tfit_batch_") as td:
            work = Path(td) / "work"
            out = Path(td) / "out"
            ensure_dir(work)
            ensure_dir(out)
            prs = Presentation()
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
            s1 = prs.slides.add_slide(prs.slide_layouts[0])
            s1.shapes.title.text = "Cover"
            s2 = prs.slides.add_slide(prs.slide_layouts[1])
            s2.shapes.title.text = "Content"
            tb = s2.shapes.add_textbox(Inches(0.5), Inches(7.16), Inches(12.33), Inches(0.24))
            tb.name = "SourceLocator"
            tb.text_frame.text = "Source: p. 2, Figure 1"
            cap = s2.shapes.add_textbox(Inches(1), Inches(5.5), Inches(6), Inches(0.36))
            cap.name = "FigureCaption"
            cap.text_frame.text = "Figure 1 | " + "A caption sentence that is long enough to wrap. " * 2
            prs.save(str(out / "deck.pptx"))
            save_json(work / "template.json", {"theme": {"minor_font": "Calibri", "major_font": "Cambria"}})
            save_json(work / "prepared.json", {"constraints": {"language": "en"}})
            save_json(out / "build_manifest.json", {"slides": [{"index": 1, "text_targets": []},
                                                               {"index": 2, "text_targets": [
                                                                   {"role": "source_locator", "text": "Source: p. 2, Figure 1", "bbox": {}},
                                                                   {"role": "caption", "text": cap.text_frame.text, "bbox": {}}]}]})
            save_json(out / "outline.json", {"meta": {"language": "en"}, "slides": [{}, {}]})
            rep = apply_batch_rules(work, out, font_policy="auto")
            assert rep["page_number_policy"] == "skip_cover"
            assert rep["page_numbers"] == [{"slide": 2, "number": 2}]
            prs2 = Presentation(str(out / "deck.pptx"))
            names = [sh.name for sh in prs2.slides[1].shapes]
            assert "PageNumber" in names, names
            assert "SourceLocator" in names
            assert (out / "font_plan.json").exists()

    check("east-asian font element order", t_ea_order)
    check("font plan construction", t_font_plan)
    check("batch rules on a synthetic deck", t_rules)
    for name, ok, detail in checks:
        print("%s %s%s" % ("PASS" if ok else "FAIL", name, ("" if ok else " - " + detail)))
    passed = sum(1 for _, ok, _ in checks if ok)
    print("templatefit_batch self-test: %d passed, %d failed" % (passed, len(checks) - passed))
    return 0 if passed == len(checks) else 1


def main(argv=None):
    ap = argparse.ArgumentParser(description="Apply whole-deck batch consistency rules to the adapted deck.")
    ap.add_argument("--work", help="work directory")
    ap.add_argument("--out", help="output directory containing deck.pptx")
    ap.add_argument("--font-policy", choices=["auto", "theme"], default="auto",
                    help="auto: write an installed fallback for missing theme fonts; theme: keep theme fonts untouched")
    ap.add_argument("--self-test", action="store_true", help="run the built-in tests and exit")
    ap.add_argument("--version", action="store_true", help="print version and exit")
    args = ap.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_batch()
    if not args.work or not args.out:
        ap.error("--work and --out are required (or use --self-test)")
    try:
        rep = apply_batch_rules(args.work, args.out, font_policy=args.font_policy)
    except Exception as exc:
        print("BATCH FAILED: %s" % exc)
        return 1
    print("Batch rules applied: %d slides, %d page number(s), %d source strip(s), %d caption(s), %d font run(s)."
          % (rep["slide_count"], len(rep["page_numbers"]), rep["source_strips"], rep["captions_fitted"],
             rep["font_plan"].get("applied_runs", 0)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
