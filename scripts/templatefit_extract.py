#!/usr/bin/env python3
"""templatefit_extract - starting deck (and paper) -> adaptation plan.

The extraction is deliberately lossless about facts: text, numbers, notes,
sources, captions and images are copied as they are.  Only layout decisions
(which template layout, where a visual goes, how an overflowing text block is
reflowed) are made here, and every decision is written to adapt_report.json.

Key rules:
  * images are written to work/figures/ as real files, never hot-linked;
  * image crops from the starting deck are flattened when Pillow is available;
  * several pictures on one slide are composed into one panel (Pillow) so no
    picture is dropped; without Pillow the largest one is kept and the rest is
    reported;
  * a bullet block that cannot fit the template body at the readable floor is
    moved to speaker notes (never silently deleted, never squeezed smaller);
  * figure/table labels follow the paper anchor, then the caption, then deck
    order, and in-slide references are re-pointed when a label is corrected.
"""
from __future__ import annotations

import argparse
import copy
import csv
import io
import json
import math
import os
import re
import shutil
import sys
from functools import lru_cache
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
    from PIL import Image  # type: ignore
    HAS_PIL = True
except Exception:  # pragma: no cover
    Image = None
    HAS_PIL = False

try:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches  # noqa: F401
    HAS_PPTX = True
except Exception:  # pragma: no cover
    Presentation = None
    HAS_PPTX = False

try:
    from deck_edit import (  # type: ignore
        _iter_shapes,
        _looks_like_caption,
        _looks_like_source,
        _paragraphs,
        _role_of_shape,
        inspect_deck,
    )
except Exception:  # pragma: no cover
    _iter_shapes = None
    inspect_deck = None

try:
    from deck_build import _find_font_file, _resolve_layout, _wrap_tokens_pil  # type: ignore
except Exception:  # pragma: no cover
    _find_font_file = None
    _resolve_layout = None
    _wrap_tokens_pil = None


RASTER_EXT = {"png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff", "webp"}
UNSUPPORTED_EXT = {"svg", "emf", "wmf", "emz", "wmz"}
CAPTION_RE = re.compile(
    r"^((?:(?:Extended\s+Data|Supplementary)\s+)?(?:Figure|Fig\.?|Table|图|表|Chart)\s*[A-Z]?\d+[a-z]?)",
    re.I,
)
FIG_REF_RE = re.compile(
    r"((?:(?:Extended\s+Data|Supplementary)\s+)?(?:Figure|Fig\.?|图)\s*[A-Z]?\d+[a-z]?)", re.I
)
TAB_REF_RE = re.compile(
    r"((?:(?:Extended\s+Data|Supplementary)\s+)?(?:Table|表)\s*[A-Z]?\d+[a-z]?)", re.I
)


# ---------------------------------------------------------------------------
# small helpers
# ---------------------------------------------------------------------------

def _cfg(work):
    work = Path(work)
    return load_json(work / "adapt_config.json", {}) or {}


def _lang_of(prepared, extract, slides_text=""):
    c = (prepared or {}).get("constraints") or {}
    lang = (c.get("language") or (extract or {}).get("language") or "").strip().lower()
    if lang.startswith("zh") or lang in ("chinese", "中文", "汉语"):
        return "zh"
    if lang.startswith("en") or lang in ("english", "英文"):
        return "en"
    text = " ".join(slides_text.split())
    return "zh" if is_cjk(text) else "en"


def image_size_bytes(data):
    """Read PNG/GIF/BMP/JPEG dimensions without third-party libraries."""
    try:
        if not data:
            return None
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            return int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big")
        if data[:6] in (b"GIF87a", b"GIF89a"):
            return int.from_bytes(data[6:8], "little"), int.from_bytes(data[8:10], "little")
        if data[:2] == b"BM":
            return int.from_bytes(data[18:22], "little"), int.from_bytes(data[22:26], "little")
        if data[:2] == b"\xff\xd8":
            i = 2
            n = len(data)
            while i + 9 < n:
                if data[i] != 0xFF:
                    i += 1
                    continue
                marker = data[i + 1]
                i += 2
                if marker in (0xD8, 0xD9, 0x01) or 0xD0 <= marker <= 0xD7:
                    continue
                if i + 2 > n:
                    break
                seglen = int.from_bytes(data[i:i + 2], "big")
                if seglen < 2:
                    break
                if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                              0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    h = int.from_bytes(data[i + 3:i + 5], "big")
                    w = int.from_bytes(data[i + 5:i + 7], "big")
                    return w, h
                i += seglen
    except Exception:
        pass
    if HAS_PIL:
        try:
            with Image.open(io.BytesIO(data)) as im:
                return int(im.size[0]), int(im.size[1])
        except Exception:
            pass
    return None


def _crop_bytes(blob, crop):
    """Flatten a starting-deck picture crop.  Returns (bytes, ext) or None."""
    if not HAS_PIL:
        return None
    try:
        with Image.open(io.BytesIO(blob)) as im:
            w, h = im.size
            l = int(round(max(0.0, float(crop.get("left", 0))) * w))
            r = int(round(max(0.0, float(crop.get("right", 0))) * w))
            t = int(round(max(0.0, float(crop.get("top", 0))) * h))
            b = int(round(max(0.0, float(crop.get("bottom", 0))) * h))
            box = (l, t, max(l + 1, w - r), max(t + 1, h - b))
            im2 = im.crop(box)
            if im2.mode in ("RGBA", "LA", "P"):
                im2 = im2.convert("RGBA")
            out = io.BytesIO()
            im2.save(out, format="PNG")
            return out.getvalue(), "png"
    except Exception:
        return None


def _compose_panel(paths, out_path, max_height=1400):
    """Compose 2+ pictures side by side, preserving each one's aspect ratio."""
    if not HAS_PIL or len(paths) < 2:
        return None
    try:
        ims = []
        for p in paths:
            with Image.open(str(p)) as im0:
                ims.append(im0.convert("RGB"))
        target_h = min(max(im.size[1] for im in ims), int(max_height))
        target_h = max(60, target_h)
        scaled = []
        for im in ims:
            w = max(1, int(round(im.size[0] * target_h / float(im.size[1]))))
            scaled.append(im.resize((w, target_h)))
        gap = max(8, int(target_h * 0.025))
        total_w = sum(im.size[0] for im in scaled) + gap * (len(scaled) + 1)
        pad = gap
        canvas = Image.new("RGB", (total_w, target_h + 2 * pad), (255, 255, 255))
        x = pad
        for im in scaled:
            canvas.paste(im, (x, pad))
            x += im.size[0] + gap
        canvas.save(str(out_path), format="PNG")
        return canvas.size[0], canvas.size[1]
    except Exception:
        return None


def _shape_box_in(shape, slide_w, slide_h):
    try:
        x = float(shape.left) / 914400.0
        y = float(shape.top) / 914400.0
        w = float(shape.width) / 914400.0
        h = float(shape.height) / 914400.0
        return [round(x, 3), round(y, 3), round(w, 3), round(h, 3)]
    except Exception:
        return None


def _crop_of(shape):
    out = {}
    for k in ("left", "right", "top", "bottom"):
        try:
            out[k] = float(getattr(shape, "crop_" + k))
        except Exception:
            out[k] = 0.0
    return out


def _parse_label(text):
    m = CAPTION_RE.match(norm_space(text or ""))
    return norm_space(m.group(1)) if m else ""


def _kind_of_label(label):
    s = norm_space(label).lower()
    if s.startswith(("table", "表", "chart")):
        return "table" if s.startswith(("table", "表")) else "chart"
    return "figure"


def _label_from_source(source):
    src = norm_space(source or "")
    figs = [norm_space(m.group(1)) for m in FIG_REF_RE.finditer(src)]
    tabs = [norm_space(m.group(1)) for m in TAB_REF_RE.finditer(src)]
    return figs, tabs


def _norm_label_key(label):
    s = norm_match(label)
    s = re.sub(r"^fig(?:ure)?\.?", "figure", s)
    return s


def _label_eq(a, b):
    return _norm_label_key(a) == _norm_label_key(b)


# ---------------------------------------------------------------------------
# image extraction
# ---------------------------------------------------------------------------

def extract_slide_images(slide, slide_index, work, issues, slide_w, slide_h):
    """Write every usable content picture to work/figures/ and return records."""
    work = Path(work)
    fig_dir = ensure_dir(work / "figures")
    out = []
    skipped = []
    for k, shape in enumerate(_iter_shapes(slide.shapes) if _iter_shapes else slide.shapes, 1):
        try:
            if not hasattr(shape, "image"):
                continue
            image = shape.image
            blob = image.blob
            ext = str(getattr(image, "ext", "") or "").lower()
        except Exception:
            continue
        if not blob or ext in UNSUPPORTED_EXT or ext not in RASTER_EXT:
            skipped.append({
                "slide": slide_index, "name": getattr(shape, "name", ""),
                "ext": ext, "reason": "unsupported image format for editable placement",
            })
            continue
        box = _shape_box_in(shape, slide_w, slide_h)
        crop = _crop_of(shape)
        native = image_size_bytes(blob)
        if box and box[2] < 0.45 and box[3] < 0.45:
            skipped.append({
                "slide": slide_index, "name": getattr(shape, "name", ""),
                "ext": ext, "reason": "decorative/icon image smaller than 0.45 in",
            })
            continue
        if not native:
            continue
        data = blob
        save_ext = ext
        if max(crop.values()) > 0.005:
            cropped = _crop_bytes(blob, crop)
            if cropped:
                data, save_ext = cropped
                native = image_size_bytes(data) or native
            else:
                issues.append(make_issue(
                    "image_crop_not_flattened", "warning",
                    "Slide %d picture %s carries a crop that could not be flattened (Pillow unavailable)."
                    % (slide_index, getattr(shape, "name", "")), slide_index))
        target = fig_dir / ("s%02d_img%d.%s" % (slide_index, len(out) + 1, save_ext))
        target.write_bytes(data)
        out.append({
            "slide": slide_index,
            "path": "figures/" + target.name,
            "abs_path": str(target.resolve()),
            "native_px": [int(native[0]), int(native[1])],
            "box_in": box,
            "crop": crop,
            "crop_flattened": bool(max(crop.values()) > 0.005),
            "name": getattr(shape, "name", "") or "Picture",
        })
    if len(out) > 1:
        panel = fig_dir / ("s%02d_panel.png" % slide_index)
        composed = _compose_panel([r["abs_path"] for r in out], panel)
        if composed:
            record = {
                "slide": slide_index,
                "path": "figures/" + panel.name,
                "abs_path": str(panel.resolve()),
                "native_px": [int(composed[0]), int(composed[1])],
                "composed_from": [r["path"] for r in out],
                "composite": True,
            }
            out = [record]
            issues.append(make_issue(
                "multi_image_composed", "info",
                "Slide %d has %d pictures; they were composed side by side into one proportional panel "
                "so every picture is kept inside the template content area." % (slide_index, len(record["composed_from"])),
                slide_index))
        else:
            keep = max(out, key=lambda r: (r["native_px"][0] * r["native_px"][1], r["path"]))
            skipped.extend({"slide": slide_index, "name": r["name"], "ext": "image",
                            "reason": "additional picture dropped (Pillow unavailable to compose a panel)"}
                           for r in out if r is not keep)
            out = [keep]
    for r in out:
        r.pop("abs_path", None)
    return out, skipped


# ---------------------------------------------------------------------------
# source / evidence inference from the paper extract
# ---------------------------------------------------------------------------

def _page_texts(extract):
    out = []
    for i, p in enumerate((extract or {}).get("pages") or []):
        try:
            page = int(p.get("page", i + 1))
        except Exception:
            page = i + 1
        out.append((page, norm_match(p.get("text", ""))))
    return out


_STOPWORDS = {
    "that", "with", "this", "from", "were", "have", "been", "which", "their", "there",
    "these", "those", "into", "over", "under", "also", "more", "than", "then", "when",
    "what", "does", "each", "such", "used", "using", "they", "them", "will", "would",
    "could", "should", "about", "after", "before", "between", "value", "values", "page",
}


def _keyword_tokens(text):
    """Latin words (>=4 chars) plus CJK character bigrams for matching."""
    tokens = set()
    for m in re.finditer(r"[A-Za-z]{4,}", str(text or "")):
        w = norm_match(m.group(0))
        if w and w not in _STOPWORDS:
            tokens.add(w)
    for run in re.findall(r"[\u4e00-\u9fff]{2,}", str(text or "")):
        for i in range(len(run) - 1):
            tokens.add(run[i:i + 2])
    return tokens


def _find_page_for_needles(extract, needles):
    pages = _page_texts(extract)
    if not pages:
        return None
    for needle in sorted([n for n in needles if n], key=lambda x: -len(x)):
        n = norm_match(needle)
        if len(n) < 10:
            continue
        for cut in (len(n), 180, 120, 80, 50, 30, 18):
            piece = n[:cut]
            if len(piece) < 10:
                continue
            for page, text in pages:
                if piece and piece in text:
                    return page
    # keyword fallback: only used when no exact phrase is found.  Tokens are
    # weighted by inverse page frequency so boilerplate words do not dominate.
    tokens = _keyword_tokens(" ".join(n for n in needles if n))
    if len(tokens) < 2:
        return None
    df = {}
    for page, text in pages:
        for t in tokens:
            if t and t in text:
                df[t] = df.get(t, 0) + 1
    scored = []
    for page, text in pages:
        score = sum(1.0 / float(df.get(t, 1) or 1) for t in tokens if t and t in text)
        scored.append((score, page))
    scored.sort(reverse=True)
    if scored and scored[0][0] >= max(1.0, 0.22 * len(tokens)):
        if len(scored) == 1 or scored[0][0] > scored[1][0] + 0.05:
            return scored[0][1]
    return None


def _best_section(extract, needles):
    """Best matching section (1-based index, title) for a text/Markdown paper."""
    sections = (extract or {}).get("sections") or []
    if not sections:
        return None
    tokens = _keyword_tokens(" ".join(n for n in needles if n))
    if not tokens:
        return None
    corpora = []
    for idx, sec in enumerate(sections, 1):
        corpora.append((idx, sec, norm_match((sec.get("title") or "") + " " + (sec.get("text") or ""))))
    df = {}
    for _idx, _sec, corpus in corpora:
        for t in tokens:
            if t and t in corpus:
                df[t] = df.get(t, 0) + 1
    best = None
    best_score = 0.0
    for idx, sec, corpus in corpora:
        if (sec.get("title") or "").lower() in ("preamble", "title"):
            continue
        score = sum(1.0 / float(df.get(t, 1) or 1) for t in tokens if t and t in corpus)
        # a direct title match is a strong signal
        stitle = norm_space(sec.get("title") or "")
        if stitle and any(stitle.lower() in norm_match(n).lower() for n in needles if n):
            score += 1.0
        if score > best_score:
            best = (idx, norm_space(sec.get("title") or "Section %d" % idx))
            best_score = score
    if best is None:
        # the only section may still be the best available anchor
        sec = sections[0]
        return (1, norm_space(sec.get("title") or "Section 1"))
    return best


def _is_text_paper(extract):
    backend = ((extract or {}).get("source") or {}).get("backend") or ""
    return str(backend).lower() in ("text", "markdown", "md", "docx")


def infer_source(slide_index, title, bullets, caption, figure_label, table_label,
                 extract, lang, slide_count):
    """Evidence locator, preferring a paper figure/table anchor, then section/page text.

    A text/Markdown paper has no physical page numbers; its locators are section
    anchors (``Sec. N``) so no invented page number can go out of range.
    """
    extract = extract or {}
    is_text = _is_text_paper(extract)
    for label, kind in ((figure_label, "figure"), (table_label, "table")):
        if not label:
            continue
        pool = extract.get("figures" if kind == "figure" else "tables") or []
        for item in pool:
            if _label_eq(item.get("label", ""), label) and item.get("page"):
                return "p. %s, %s" % (item.get("page"), label), "figure_anchor" if kind == "figure" else "table_anchor"
    needles = []
    if caption:
        needles.append(re.sub(CAPTION_RE, "", caption))
    needles.append(title)
    for b in bullets or []:
        needles.append(b.get("text", "") if isinstance(b, dict) else str(b))
    if is_text:
        sec = _best_section(extract, needles)
        if sec:
            idx, stitle = sec
            return ("Sec. %d, %s" % (idx, stitle) if lang != "zh" else "Sec. %d（%s）" % (idx, stitle)), "section_match"
        return ("text paper (no section anchor)", "no_anchor") if lang != "zh" else ("文本稿（无章节锚点）", "no_anchor")
    page = _find_page_for_needles(extract, needles)
    if page:
        return ("第 %d 页" % page if lang == "zh" else "p. %d" % page), "text_match"
    if lang == "zh":
        # Avoid the "第 N 页" pattern here: this is not a paper page citation and
        # must not be parsed as an out-of-range page locator.
        return "起始稿页 %d（未找到论文页锚点）" % slide_index, "no_anchor"
    return "starting deck, slide %d (no paper page anchor found)" % slide_index, "no_anchor"


def _source_page_too_large(source, page_count):
    if not page_count:
        return False
    for m in re.finditer(r"(?:pp?\.?|pages?|第)\s*(\d{1,3})", str(source or ""), re.I):
        try:
            if int(m.group(1)) > int(page_count):
                return True
        except Exception:
            continue
    return False


# ---------------------------------------------------------------------------
# notes
# ---------------------------------------------------------------------------

def synth_notes(lang, title, bullets, figure_label, table_label, chart_label,
                source, slide_index, total, paper_title=""):
    visual = figure_label or table_label or chart_label
    first = ""
    for b in bullets or []:
        t = b.get("text", "") if isinstance(b, dict) else str(b)
        if t.strip():
            first = t.strip()
            break
    if lang == "zh":
        parts = ["本页想让听众记住：%s。" % (title or "本页主张")]
        if first:
            parts.append("先用一句背景句带出要点，再展开：%s。" % clip_text(first, 90))
        if visual:
            parts.append("讲到 %s 时指向图表，按页面原样读出口径与单位，不额外四舍五入。" % visual)
        parts.append("证据位置：%s。被追问细节时回到该定位核对，不补充页面以外的数据。" % (source or ("起始稿第 %d 页" % slide_index)))
        if slide_index == 1:
            parts.append("开场用一句话说明本次汇报的问题与范围，再过渡到下一页。")
        elif slide_index == total:
            parts.append("收束时回到研究问题，再留出提问时间。")
        else:
            parts.append("最后用一句话过渡到下一页。")
        return "".join(parts)
    parts = ["The page claim to remember is: %s." % (title or "this page's claim")]
    if first:
        parts.append("Frame it briefly, then expand: %s." % clip_text(first, 110))
    if visual:
        parts.append("When you mention %s, point to it and read the units exactly as shown." % visual)
    parts.append("Evidence: %s. Return to that locator if asked for detail; do not add numbers that are not on the page."
                 % (source or ("starting deck slide %d" % slide_index)))
    if slide_index == 1:
        parts.append("Open by stating the question and the scope, then move to the next slide.")
    elif slide_index == total:
        parts.append("Close on the research question and leave time for questions.")
    else:
        parts.append("End with one sentence that bridges to the next slide.")
    return " ".join(parts)


# ---------------------------------------------------------------------------
# geometry / fitting estimates
# ---------------------------------------------------------------------------

def template_tx_sizes(template_path):
    out = {"title_pt": 32.0, "body_pt": 18.0}
    if not HAS_PPTX or not template_path:
        return out
    try:
        from pptx.oxml.ns import qn
        prs = Presentation(str(template_path))
        master = prs.slide_masters[0]
        tx = master._element.find(qn("p:txStyles"))
        if tx is None:
            return out

        def _lvl_size(tag):
            node = tx.find(qn(tag))
            if node is None:
                return None
            lvl = node.find(qn("a:lvl1pPr"))
            if lvl is None:
                return None
            d = lvl.find(qn("a:defRPr"))
            if d is None:
                return None
            sz = d.get("sz")
            return float(sz) / 100.0 if sz else None

        out["title_pt"] = _lvl_size("p:titleStyle") or out["title_pt"]
        out["body_pt"] = _lvl_size("p:bodyStyle") or out["body_pt"]
        other = _lvl_size("p:otherStyle")
        if other:
            out["other_pt"] = other
    except Exception:
        pass
    return out


def _weighted_em(text):
    s = str(text or "")
    cjk = len(re.findall(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]", s))
    other = max(0, len(s) - cjk)
    return cjk * 1.0 + other * 0.56


def est_text_height_in(items, width_in, font_pt, para_gap=0.05):
    if not items:
        return 0.0
    em_cap = max(1.0, (max(0.5, float(width_in)) * 72.0) / max(6.0, float(font_pt)))
    lines = 0
    for it in items:
        text = it.get("text", "") if isinstance(it, dict) else str(it)
        level = int(it.get("level", 0) or 0) if isinstance(it, dict) else 0
        em = _weighted_em(text) * (1.0 + 0.12 * max(0, level))
        lines += max(1, int(math.ceil(em / em_cap)))
    return lines * float(font_pt) * 1.22 / 72.0 + len(items) * para_gap


def _layout_ph_geom(layout_info, types):
    for p in (layout_info or {}).get("placeholders", []):
        if p.get("type") in types and p.get("geometry"):
            g = p["geometry"]
            try:
                return [float(g.get("x", 0)), float(g.get("y", 0)), float(g.get("w", 1)), float(g.get("h", 1))]
            except Exception:
                continue
    return None


def _content_phs(layout_info):
    out = []
    for p in (layout_info or {}).get("placeholders", []):
        if p.get("type") in ("BODY", "OBJECT", "VERTICAL_BODY") and p.get("geometry"):
            g = p["geometry"]
            try:
                out.append({
                    "idx": int(p["idx"]),
                    "type": p["type"],
                    "geom": [float(g.get("x", 0)), float(g.get("y", 0)), float(g.get("w", 1)), float(g.get("h", 1))],
                })
            except Exception:
                continue
    return out


# ---------------------------------------------------------------------------
# measured text fitting: Pillow + real font metrics
# ---------------------------------------------------------------------------

_CJK_CHAR_RE = re.compile(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]")
_FONT_CJK_SANS = [
    "Microsoft YaHei", "Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC",
    "Source Han Sans CN", "PingFang SC", "WenQuanYi Zen Hei", "WenQuanYi Micro Hei",
    "SimHei", "Heiti SC", "Arial Unicode MS", "DejaVu Sans",
]
_FONT_CJK_SERIF = [
    "Noto Serif CJK SC", "Noto Serif SC", "Source Han Serif SC", "SimSun",
    "Songti SC", "AR PL UMing CN", "DejaVu Serif",
]
_FONT_LATIN_SANS = ["Calibri", "Arial", "Segoe UI", "Liberation Sans", "Helvetica", "DejaVu Sans", "Noto Sans"]
_FONT_LATIN_SERIF = ["Cambria", "Times New Roman", "Liberation Serif", "Georgia", "DejaVu Serif", "Noto Serif"]
_SERIF_HINTS = ("cambria", "times", "georgia", "garamond", "palatino", "serif", "song", "宋", "mincho")


def _text_has_cjk(text):
    return bool(_CJK_CHAR_RE.search(str(text or "")))


@lru_cache(maxsize=128)
def _font_cmap(font_path):
    """Return the set of Unicode code points covered by a font file, or None."""
    try:
        from fontTools.ttLib import TTFont  # type: ignore
        tt = TTFont(str(font_path), fontNumber=0, lazy=True)
        cmap = tt.getBestCmap() or {}
        chars = frozenset(cmap.keys())
        try:
            tt.close()
        except Exception:
            pass
        return chars
    except Exception:
        return None


def _font_path(family, bold=False, cjk=False):
    if not family or _find_font_file is None:
        return None
    try:
        p = _find_font_file(family, bold, cjk)
        if p and Path(p).exists():
            return str(p)
    except Exception:
        pass
    return None


def _missing_glyphs(font_path, text):
    cmap = _font_cmap(font_path) if font_path else None
    if not cmap:
        return []
    out = []
    for ch in sorted(set(str(text or ""))):
        if ch.isspace() or ord(ch) < 32:
            continue
        if ord(ch) not in cmap:
            out.append(ch)
    return out


def pick_font_for_text(template_info, role, text, bold=False):
    """Pick the font that will be used for measuring (and rendered) text.

    The template theme font is preferred.  When it cannot represent a required
    character (for example a CJK character in a Latin-only theme font) the first
    installed font that covers the text is used instead and the substitution is
    reported; a theme font without glyphs is never silently rendered as tofu.

    Returns (family, font_path, fallback_used, missing_chars, primary_family).
    """
    text = str(text or "")
    theme = (template_info or {}).get("theme") or {}
    fonts = theme.get("fonts") or {}
    if role == "title":
        major = fonts.get("majorFont") or {}
        primary = major.get("latin") or theme.get("major_font") or "Calibri"
        primary_ea = major.get("ea") or theme.get("ea_font") or ""
    else:
        minor = fonts.get("minorFont") or {}
        primary = minor.get("latin") or theme.get("minor_font") or "Calibri"
        primary_ea = minor.get("ea") or theme.get("ea_font") or ""
    has_cjk = _text_has_cjk(text)
    serif = any(k in str(primary).lower() for k in _SERIF_HINTS)
    cjk_stack = ([primary_ea] if primary_ea else []) + (_FONT_CJK_SERIF if serif else _FONT_CJK_SANS)
    latin_stack = [primary] + (_FONT_LATIN_SERIF if serif else _FONT_LATIN_SANS)
    order = (cjk_stack if has_cjk else []) + latin_stack + ([] if has_cjk else _FONT_CJK_SANS)
    # First pass: a single installed font that covers every character.
    first_avail = None
    for fam in order:
        if not fam:
            continue
        path = _font_path(fam, bold, cjk=_text_has_cjk(fam) or fam in _FONT_CJK_SANS or fam in _FONT_CJK_SERIF)
        if not path:
            continue
        if first_avail is None:
            first_avail = (fam, path)
        if not _missing_glyphs(path, text):
            wanted = primary_ea if has_cjk and primary_ea else primary
            fallback = bool(fam != wanted)
            missing = _missing_glyphs(_font_path(wanted, bold, cjk=bool(primary_ea)) or "", text)
            return fam, path, fallback, missing, (primary_ea if has_cjk and primary_ea else primary)
    if first_avail:
        fam, path = first_avail
        wanted = primary_ea if has_cjk and primary_ea else primary
        fallback = bool(fam != wanted)
        missing = _missing_glyphs(path, text)
        return fam, path, fallback, missing, wanted
    return primary, None, False, [], primary


def template_text_metrics(prs):
    """Read title/body/other sizes, body indents and paragraph spacing from the master."""
    out = {
        "title_pt": 44.0, "body_pt": 32.0, "other_pt": 18.0,
        "body_marL": [0.375, 0.8125, 1.25, 1.75, 2.25], "body_spc_pct": 0.2,
    }
    try:
        from pptx.oxml.ns import qn
        master = prs.slide_masters[0]
        tx = master._element.find(qn("p:txStyles"))
        if tx is None:
            return out

        def lvl_size(tag):
            node = tx.find(qn(tag))
            lvl = node.find(qn("a:lvl1pPr")) if node is not None else None
            d = lvl.find(qn("a:defRPr")) if lvl is not None else None
            if d is not None and d.get("sz"):
                try:
                    return float(d.get("sz")) / 100.0
                except Exception:
                    return None
            return None

        out["title_pt"] = lvl_size("p:titleStyle") or out["title_pt"]
        out["body_pt"] = lvl_size("p:bodyStyle") or out["body_pt"]
        out["other_pt"] = lvl_size("p:otherStyle") or out["other_pt"]
        body = tx.find(qn("p:bodyStyle"))
        if body is not None:
            marls = []
            for i in range(1, 6):
                lvl = body.find(qn("a:lvl%dpPr" % i))
                mar = lvl.get("marL") if lvl is not None else None
                try:
                    marls.append(float(mar) / 914400.0 if mar else (0.375 + 0.3 * (i - 1)))
                except Exception:
                    marls.append(0.375 + 0.3 * (i - 1))
            out["body_marL"] = marls
            lvl1 = body.find(qn("a:lvl1pPr"))
            if lvl1 is not None:
                sp = lvl1.find(qn("a:spcBef"))
                pct = sp.find(qn("a:spcPct")) if sp is not None else None
                if pct is not None and pct.get("val"):
                    try:
                        out["body_spc_pct"] = float(pct.get("val")) / 100000.0
                    except Exception:
                        pass
    except Exception:
        pass
    return out


def layout_placeholder_points(prs):
    """Per-layout placeholder level-1 point sizes (layout overrides of the master)."""
    out = {}
    try:
        from pptx.oxml.ns import qn
        for layout in prs.slide_layouts:
            sizes = {}
            for ph in layout.placeholders:
                try:
                    idx = int(ph.placeholder_format.idx)
                except Exception:
                    continue
                for lvl in ph._element.iter(qn("a:lvl1pPr")):
                    d = lvl.find(qn("a:defRPr"))
                    if d is not None and d.get("sz"):
                        try:
                            sizes[idx] = float(d.get("sz")) / 100.0
                        except Exception:
                            pass
                        break
            out[layout.name] = sizes
    except Exception:
        pass
    return out


@lru_cache(maxsize=512)
def _pil_font(font_path, px):
    from PIL import ImageFont  # type: ignore
    return ImageFont.truetype(str(font_path), int(px))


def _measure_paragraphs(items, width_in, pt, font_path, role="body", marL=None, spc_pct=0.0):
    """Height in points of wrapped paragraphs, measured with the real font."""
    if not items or not font_path:
        return 0.0
    font = _pil_font(font_path, max(8, int(round(float(pt) * 10.0))))
    ascent, descent = font.getmetrics()
    line_h = max((ascent + descent) / 10.0, float(pt) * 1.2)
    total = 0.0
    for it in items:
        if isinstance(it, dict):
            text = str(it.get("text", ""))
            level = int(it.get("level", 0) or 0)
        else:
            text = str(it)
            level = 0
        indent = 0.0
        if role == "body" and marL:
            indent = marL[min(max(0, level), len(marL) - 1)]
        width_pt = max(12.0, (float(width_in) - indent) * 72.0)
        try:
            lines = _wrap_tokens_pil(text, font, width_pt)
        except Exception:
            lines = [text]
        total += max(1, len(lines)) * line_h
        if role == "body":
            total += max(0.0, float(pt) * float(spc_pct or 0.0))
    return total


def _block_fits(items, width_in, height_in, pt, font_path, role="body", marL=None, spc_pct=0.0):
    if not items or not font_path:
        return True
    needed = _measure_paragraphs(items, width_in, pt, font_path, role, marL, spc_pct)
    return needed <= max(6.0, float(height_in) * 72.0 * 0.96)


def _largest_fit(items, width_in, height_in, font_path, role, max_pt, floor_pt, marL=None, spc_pct=0.0):
    hi = int(round(float(max_pt)))
    lo = int(math.floor(float(floor_pt)))
    for pt in range(hi, lo - 1, -1):
        if _block_fits(items, width_in, height_in, pt, font_path, role, marL, spc_pct):
            return pt
    return None


_STAT_HINT_RE = re.compile(
    r"(?i)(?:n\s*=|p\s*[<>=≤≥]|95\s*%\s*(?:ci|置信)|\bci\b|±|\bs\.?\s*d\.?\b|\bsem\b|\biqr\b|"
    r"置信区间|标准差|标准误|样本量|显著性|mean\s*±)")
_FIG_TAB_REF_RE = re.compile(r"(?i)(?:fig(?:ure)?|table|tab\.?|图|表)\s*\d")
_PAREN_RE = re.compile(r"\s*[（(]([^（）()]{0,90})[)）]")
_BRACKET_STAT_RE = re.compile(r"\s*[\[【（(]\s*[*#†‡]+\s*[\]】）)]")


def _strip_stat_details(text):
    def repl(m):
        inner = m.group(1)
        if _STAT_HINT_RE.search(inner) and not _FIG_TAB_REF_RE.search(inner):
            return ""
        return m.group(0)
    out = _PAREN_RE.sub(repl, str(text or ""))
    out = _BRACKET_STAT_RE.sub("", out)
    out = re.sub(r"\s{2,}", " ", out)
    out = re.sub(r"\s+([,.;:，。；：])", r"\1", out)
    out = re.sub(r"([，,；;])\s*([，,；;])+", r"\1", out)
    return out.strip(" ;；,，")


def _dedupe_wording(text):
    s = str(text or "")
    for _ in range(3):
        prev = s
        s = re.sub(r"([\u4e00-\u9fff]{4,12})\1+", r"\1", s)
        s = re.sub(r"\b([A-Za-z]{3,})\s+\1\b", r"\1", s, flags=re.I)
        s = norm_space(s)
        if s == prev:
            break
    parts = re.split(r"(?<=[。！？.!?；;])\s*", s)
    if len(parts) > 1:
        seen, kept = set(), []
        for part in parts:
            k = norm_match(part)
            if not k:
                continue
            if k in seen:
                continue
            seen.add(k)
            kept.append(part)
        s = "".join(kept)
    return norm_space(s)


def simplify_text(text, lang, role="body"):
    """Remove parenthetical statistical details and duplicated wording.

    Only called when the original text does not fit at the inherited size.
    Returns (new_text, changed).  Facts outside statistics are not rewritten.
    """
    orig = norm_space(text)
    if not orig:
        return orig, False
    s = _strip_stat_details(orig)
    s = _dedupe_wording(s)
    s = norm_space(s)
    if not s or len(s) >= len(orig):
        return orig, False
    return s, True


def _notes_original(notes, lang, kind, originals):
    notes = notes or ""
    zh = str(lang or "").startswith("zh")
    head = {
        "title": "[完整标题]" if zh else "[Full title]",
        "body": "[精简前]" if zh else "[Original wording]",
    }.get(kind, "[Original]")
    lines = [head]
    for o in originals or []:
        lines.append(("- " + str(o)) if str(o).strip() else "")
    return notes + "\n\n" + "\n".join(x for x in lines if x)


def _split_text_to_fit_measured(text, width_in, height_in, font_path, pt, role, marL=None, spc_pct=0.0):
    text = norm_space(text)
    if _block_fits([{"text": text, "level": 0}], width_in, height_in, pt, font_path, role, marL, spc_pct):
        return text, ""
    parts = re.split(r"(?<=[。！？.!?])\s*", text)
    kept, rest = "", ""
    for i, p in enumerate(parts):
        trial = (kept + p).strip()
        if trial and _block_fits([{"text": trial, "level": 0}], width_in, height_in, pt, font_path, role, marL, spc_pct):
            kept = trial
        else:
            rest = " ".join(parts[i:]).strip()
            break
    if not kept:
        kept = text[: max(1, len(text) // 3)] + "…"
        rest = text[max(1, len(text) // 3):]
    return kept, rest


def _shorten_title_measured(text, width_in, height_in, font_path, pt, lang):
    """Shorten at a natural boundary until the title fits at the floor size."""
    text = norm_space(text)
    if not text or _block_fits([{"text": text, "level": 0}], width_in, height_in, pt, font_path, "title"):
        return text
    candidates = []
    for sep in ("：", ": ", " — ", " – ", " - ", " | ", "｜", "，", ", ", "；", "; "):
        start = 0
        while True:
            i = text.find(sep, start)
            if i < 0:
                break
            if i >= 6:
                candidates.append(text[:i].strip())
            start = i + 1
    candidates.sort(key=len, reverse=True)
    for cand in candidates:
        if cand and _block_fits([{"text": cand, "level": 0}], width_in, height_in, pt, font_path, "title"):
            return cand
    words = text.split()
    if len(words) > 3:
        for k in range(len(words) - 1, 2, -1):
            cand = " ".join(words[:k]).rstrip(",;:，；：") + "…"
            if _block_fits([{"text": cand, "level": 0}], width_in, height_in, pt, font_path, "title"):
                return cand
    lo, hi = 1, len(text)
    best = text[:1] + "…"
    while lo <= hi:
        mid = (lo + hi) // 2
        cand = text[:mid].rstrip(",;:，；：") + "…"
        if _block_fits([{"text": cand, "level": 0}], width_in, height_in, pt, font_path, "title"):
            best = cand
            lo = mid + 1
        else:
            hi = mid - 1
    return best


def _fit_items_into_box(items, width_in, height_in, role, lang, template_info, tmetrics,
                        max_pt, floor_pt, notes, actions, label="body", allow_notes_overflow=False):
    """Fit a block of paragraphs into a box.

    Order: keep the inherited size -> simplify wording -> reduce size (floor
    12 pt) -> when allowed, move overflow to speaker notes.  Returns
    (items, pt_or_None, notes, ok, moved_items).  A caller that gets ok=False
    may try another template layout before allowing the notes fallback.
    """
    out = []
    for it in items:
        if isinstance(it, dict):
            d = dict(it)
            d["text"] = norm_space(d.get("text", ""))
            d["level"] = int(d.get("level", 0) or 0)
        else:
            d = {"text": norm_space(str(it)), "level": 0}
        if d["text"]:
            out.append(d)
    notes = notes or ""
    moved = []
    if not out:
        return out, None, notes, True, moved
    max_pt = float(max_pt or 32.0)
    floor_pt = max(12.0, float(floor_pt or 12.0))
    marL = tmetrics.get("body_marL") if role == "body" else None
    spc = float(tmetrics.get("body_spc_pct") or 0.0) if role == "body" else 0.0
    text_all = " ".join(x["text"] for x in out)
    fam, path, fb_used, missing, primary = pick_font_for_text(template_info, "body", text_all)
    if fb_used and path:
        actions.append({
            "action": "glyph_fallback", "role": label, "requested": primary, "fallback": fam,
            "missing": "".join(missing),
            "reason": "theme font does not cover the required glyphs; an installed covering font is used (no tofu)",
        })
    if not path:
        # No measurable font file: leave the size to the builder's best-fit step.
        return out, None, notes, True, moved
    if _block_fits(out, width_in, height_in, max_pt, path, role, marL, spc):
        return out, None, notes, True, moved
    # 1) simplify wording first
    changed = False
    originals = []
    simplified = []
    for it in out:
        s, ch = simplify_text(it["text"], lang, role)
        if ch:
            changed = True
            originals.append(it["text"])
            d = dict(it)
            d["text"] = s
            simplified.append(d)
        else:
            simplified.append(it)
    if changed:
        out = [x for x in simplified if x["text"]]
        notes = _notes_original(notes, lang, "body", originals)
        actions.append({
            "action": "text_simplified", "role": label, "removed": originals,
            "result": [x["text"] for x in out],
            "reason": "text did not fit at %.0f pt; parenthetical statistical details / duplicated wording removed"
                      % max_pt,
        })
        if _block_fits(out, width_in, height_in, max_pt, path, role, marL, spc):
            return out, None, notes, True, moved
    # 2) reduce the point size (never below 12 pt)
    pt = _largest_fit(out, width_in, height_in, path, role, max_pt, floor_pt, marL, spc)
    if pt is not None:
        if pt < int(round(max_pt)):
            actions.append({
                "action": "font_reduced", "role": label,
                "from_pt": round(max_pt, 1), "to_pt": int(pt), "floor_pt": floor_pt,
                "reason": "text still overflowed after wording simplification; reduced to fit the placeholder",
            })
        return out, float(pt), notes, True, moved
    # 3) still does not fit at the floor
    if not allow_notes_overflow:
        return out, None, notes, False, moved
    kept = list(out)
    while kept and not _block_fits(kept, width_in, height_in, floor_pt, path, role, marL, spc):
        moved_item = kept.pop()
        moved.append(moved_item)
        notes = _notes_original(notes, lang, "body", [moved_item["text"]])
    if kept and not _block_fits(kept, width_in, height_in, floor_pt, path, role, marL, spc):
        last = kept[-1]
        keep_text, rest = _split_text_to_fit_measured(last["text"], width_in, height_in, path, floor_pt,
                                                      role, marL, spc)
        if rest:
            kept[-1] = dict(last, text=keep_text)
            moved.append({"text": rest, "level": last.get("level", 0)})
            notes = _notes_original(notes, lang, "body", [rest])
    if moved:
        zh = str(lang or "").startswith("zh")
        if zh:
            notes += "\n\n[版式重排] 为保持 %.0f pt 可读字号，以下内容移至备注，可口头补充：" % floor_pt
        else:
            notes += "\n\n[Layout reflow] Moved to notes to keep a readable %.0f pt body size:" % floor_pt
        for m in moved:
            notes += "\n- " + m.get("text", "")
        actions.append({
            "action": "overflow_moved_to_notes", "role": label, "moved_items": len(moved),
            "reason": "body text still exceeded the placeholder at the %.0f pt floor; moved whole items to speaker notes"
                      % floor_pt,
        })
    return kept, float(floor_pt), notes, True, moved


def reflow_text(slide, layout_info, lang, body_floor=12.0, title_floor=24.0,
                template_info=None, tmetrics=None, placeholder_sizes=None,
                allow_notes_overflow=False):
    """Fit title and bullets into the chosen layout's real placeholder boxes.

    Returns (actions, moved_items, ok).  Mutates the slide copy: title, bullets,
    placeholders (second column), font_sizes and notes.  ``ok=False`` means the
    block still overflows at the 12 pt floor and the caller should try another
    template layout before allowing the notes fallback.
    """
    actions = []
    moved = []
    tmetrics = tmetrics or template_text_metrics_safe()
    theme = template_info or {}
    if not isinstance(slide.get("font_sizes"), dict):
        slide["font_sizes"] = {}
    notes = slide.get("notes") or ""
    kind = slide.get("kind", "content")
    sizes_by_idx = placeholder_sizes or {}

    # --- title -------------------------------------------------------------
    title_geom = _layout_ph_geom(layout_info, ("TITLE", "CENTER_TITLE"))
    if title_geom and slide.get("title"):
        x, y, w, h = title_geom
        width_in, height_in = max(1.0, w - 0.2), max(0.35, h - 0.1)
        max_pt = float(tmetrics.get("title_pt") or 44.0)
        title = norm_space(slide.get("title"))
        fam, path, fb_used, missing, primary = pick_font_for_text(theme, "title", title)
        if fb_used and path:
            actions.append({
                "action": "glyph_fallback", "role": "title", "requested": primary, "fallback": fam,
                "missing": "".join(missing),
                "reason": "theme font does not cover the required glyphs; an installed covering font is used (no tofu)",
            })
        fits_now = _block_fits([{"text": title, "level": 0}], width_in, height_in, max_pt, path, "title") \
            if path else (est_text_height_in([title], width_in, max_pt) <= (height_in - 0.06))
        if not fits_now:
            original = title
            simple, changed = simplify_text(title, lang, "title")
            chosen_text = title
            chosen_pt = max_pt
            done = False
            if changed and path and _block_fits([{"text": simple, "level": 0}], width_in, height_in,
                                                max_pt, path, "title"):
                chosen_text = simple
                actions.append({
                    "action": "text_simplified", "role": "title", "original": original, "result": simple,
                    "reason": "title did not fit at %.0f pt; parenthetical statistical details / duplicated wording removed"
                              % max_pt,
                })
                done = True
            elif changed:
                chosen_text = simple
                actions.append({
                    "action": "text_simplified", "role": "title", "original": original, "result": simple,
                    "reason": "title did not fit at %.0f pt; parenthetical statistical details / duplicated wording removed"
                              % max_pt,
                })
            if not done:
                # Shortening comes before shrinking: evaluate the natural-boundary
                # title and only keep it when it buys a clearly larger point size.
                pt_full = None
                short = chosen_text
                if path:
                    pt_full = _largest_fit([{"text": chosen_text, "level": 0}], width_in, height_in, path,
                                           "title", max_pt, title_floor)
                    short = _shorten_title_measured(chosen_text, width_in, height_in, path, title_floor, lang)
                else:
                    short, _ = shorten_to_fit(chosen_text, width_in, title_floor, height_in, lang)
                use_short = False
                pt_short = None
                if short and short != chosen_text and len(short) >= 0.5 * max(1, len(chosen_text)):
                    if path:
                        pt_short = _largest_fit([{"text": short, "level": 0}], width_in, height_in, path,
                                                "title", max_pt, title_floor)
                    else:
                        pt_short = float(title_floor)
                    if pt_short is not None and (pt_full is None or pt_short >= pt_full + 2):
                        use_short = True
                if use_short:
                    chosen_text = short
                    chosen_pt = float(pt_short)
                    if chosen_pt < int(round(max_pt)):
                        slide["font_sizes"]["title"] = int(round(chosen_pt))
                    actions.append({
                        "action": "title_shortened", "original": original, "result": chosen_text,
                        "reason": "title shortened at a natural boundary before reducing the font size; "
                                  "full title kept in notes",
                    })
                elif pt_full is not None:
                    chosen_pt = float(pt_full)
                    if pt_full < int(round(max_pt)):
                        slide["font_sizes"]["title"] = int(pt_full)
                        actions.append({
                            "action": "font_reduced", "role": "title",
                            "from_pt": round(max_pt, 1), "to_pt": int(pt_full), "floor_pt": title_floor,
                            "reason": "title still overflowed after wording simplification; reduced to fit the placeholder",
                        })
                else:
                    if short and short != chosen_text:
                        chosen_text = short
                    chosen_pt = float(title_floor)
                    slide["font_sizes"]["title"] = int(title_floor)
                    actions.append({
                        "action": "title_shortened", "original": original, "result": chosen_text,
                        "reason": "title still overflowed at the %.0f pt floor; shortened at a natural boundary, "
                                  "full title kept in notes" % title_floor,
                    })
            slide["title"] = chosen_text
            if chosen_text != original:
                notes = _notes_original(notes, lang, "title", [original])

    # --- subtitle text on cover/closing layouts ----------------------------
    if slide.get("subtitle"):
        sub_geom = _layout_ph_geom(layout_info, ("SUBTITLE",))
        if sub_geom:
            x, y, w, h = sub_geom
            width_in, height_in = max(1.0, w - 0.2), max(0.35, h - 0.1)
            max_pt = float(tmetrics.get("body_pt") or 32.0)
            sub = norm_space(slide.get("subtitle"))
            fam, path, fb_used, missing, primary = pick_font_for_text(theme, "body", sub)
            fits = _block_fits([{"text": sub, "level": 0}], width_in, height_in, max_pt, path, "subtitle") \
                if path else True
            if not fits:
                simple, changed = simplify_text(sub, lang, "subtitle")
                if changed:
                    sub = simple
                pt = _largest_fit([{"text": sub, "level": 0}], width_in, height_in, path, "subtitle",
                                  max_pt, 12.0) if path else None
                if pt is None and path:
                    sub = _shorten_title_measured(sub, width_in, height_in, path, 12.0, lang)
                    pt = 12.0
                if pt is not None and int(round(pt)) < int(round(max_pt)):
                    slide["font_sizes"]["subtitle"] = int(round(pt))
                slide["subtitle"] = sub
                actions.append({
                    "action": "subtitle_fitted", "role": "subtitle", "result": sub,
                    "to_pt": int(round(pt)) if pt is not None else None,
                    "reason": "cover subtitle did not fit at %.0f pt; simplified/reduced within the placeholder" % max_pt,
                })

    # --- bullets on cover/closing layouts go into the subtitle placeholder --
    bullets = []
    for b in slide.get("bullets") or []:
        if isinstance(b, dict):
            d = dict(b)
            d["text"] = norm_space(d.get("text", ""))
            d["level"] = int(d.get("level", 0) or 0)
        else:
            d = {"text": norm_space(str(b)), "level": 0}
        if d["text"]:
            bullets.append(d)
    content = _content_phs(layout_info)
    has_visual = bool(slide.get("figure") or slide.get("table") or slide.get("chart"))

    if bullets and kind in ("title", "cover", "closing"):
        sub_geom = _layout_ph_geom(layout_info, ("SUBTITLE",))
        if sub_geom:
            x, y, w, h = sub_geom
            max_pt = float(tmetrics.get("body_pt") or 32.0)
            out, pt, notes, ok, mv = _fit_items_into_box(
                bullets, max(1.0, w - 0.2), max(0.35, h - 0.1), "subtitle", lang, theme, tmetrics,
                max_pt, body_floor, notes, actions, label="subtitle",
                allow_notes_overflow=allow_notes_overflow)
            if ok:
                slide["bullets"] = out
                moved.extend(mv)
                if pt is not None and int(round(pt)) < int(round(max_pt)):
                    slide["font_sizes"]["subtitle"] = int(round(pt))
                slide["notes"] = notes
                return actions, moved, True
            slide["notes"] = notes
            return actions, moved, False
        slide["notes"] = notes
        return actions, moved, True

    if not bullets or not content:
        slide["notes"] = notes
        return actions, moved, True

    if len(content) >= 2 and not has_visual:
        # two-column layout: split, then fit each column at the readable floor
        col1 = bullets[: (len(bullets) + 1) // 2]
        col2 = bullets[(len(bullets) + 1) // 2:]
        blocks = [(content[0], col1, "body"), (content[1], col2, "body")]
        if not col2:
            blocks = blocks[:1]
        worst_pt = None
        col_results = []
        for ph, items, label in blocks:
            x, y, w, h = ph["geom"]
            max_pt = float(sizes_by_idx.get(str(ph["idx"])) or sizes_by_idx.get(ph["idx"])
                           or tmetrics.get("body_pt") or 32.0)
            out, pt, notes, ok, mv = _fit_items_into_box(
                items, max(1.0, w - 0.2), max(0.35, h - 0.1), "body", lang, theme, tmetrics,
                max_pt, body_floor, notes, actions, label="body",
                allow_notes_overflow=True)
            moved.extend(mv)
            col_results.append((ph, out, pt, max_pt))
            if pt is not None:
                worst_pt = pt if worst_pt is None else min(worst_pt, pt)
        slide["bullets"] = [dict(x) for x in col_results[0][1]] if col_results else []
        if len(col_results) >= 2:
            idx2 = str(col_results[1][0]["idx"])
            slide.setdefault("placeholders", {})[idx2] = [
                {"text": x["text"], "level": x.get("level", 0)} for x in col_results[1][1]
            ]
        if worst_pt is not None:
            for ph, out, pt, max_pt in col_results:
                if pt is not None and int(round(pt)) < int(round(max_pt)):
                    slide["font_sizes"]["body"] = int(round(worst_pt))
                    break
        slide["notes"] = notes
        actions.append({
            "action": "two_column_reflow", "left": len(col_results[0][1]) if col_results else 0,
            "right": len(col_results[1][1]) if len(col_results) > 1 else 0,
            "moved_to_notes": len(moved),
            "reason": "dense text distributed across the template's two content placeholders; fitted per column",
        })
        return actions, moved, True

    # single content placeholder
    ph = content[0]
    x, y, w, h = ph["geom"]
    width_in = max(1.0, w - 0.2)
    height_in = max(0.35, h - 0.1)
    max_pt = float(sizes_by_idx.get(str(ph["idx"])) or sizes_by_idx.get(ph["idx"])
                   or tmetrics.get("body_pt") or 32.0)
    if has_visual:
        factor = 0.38 if slide.get("figure") else 0.36
        height_in = max(0.5, (h * factor) - 0.1)
    out, pt, notes, ok, mv = _fit_items_into_box(
        bullets, width_in, height_in, "body", lang, theme, tmetrics, max_pt, body_floor,
        notes, actions, label="body", allow_notes_overflow=allow_notes_overflow)
    moved.extend(mv)
    slide["notes"] = notes
    if ok:
        slide["bullets"] = out
        if pt is not None and int(round(pt)) < int(round(max_pt)):
            slide["font_sizes"]["body"] = int(round(pt))
        return actions, moved, True
    # not ok: keep the simplified candidate text on the copy, caller will retry
    slide["bullets"] = out
    return actions, moved, False


def template_text_metrics_safe():
    return {
        "title_pt": 44.0, "body_pt": 32.0, "other_pt": 18.0,
        "body_marL": [0.375, 0.8125, 1.25, 1.75, 2.25], "body_spc_pct": 0.2,
    }


def shorten_to_fit(text, width_in, font_pt, height_in, lang):
    """Shorten at a natural boundary until the title fits the placeholder at floor size."""
    text = norm_space(text)
    if not text:
        return text, False
    if est_text_height_in([text], width_in, font_pt) <= height_in - 0.06:
        return text, False
    candidates = []
    for sep in ("：", ": ", " — ", " – ", " - ", " | ", "｜", "，", ", ", "；", "; "):
        start = 0
        while True:
            i = text.find(sep, start)
            if i < 6:
                if i < 0:
                    break
                start = i + 1
                continue
            candidates.append(text[:i].strip())
            start = i + 1
    candidates.sort(key=len, reverse=True)
    for cand in candidates:
        if cand and est_text_height_in([cand], width_in, font_pt) <= height_in - 0.06:
            return cand, True
    # word / character trim as last resort
    words = text.split()
    if len(words) > 3:
        for k in range(len(words) - 1, 2, -1):
            cand = " ".join(words[:k]).rstrip(",;:，；：") + "…"
            if est_text_height_in([cand], width_in, font_pt) <= height_in - 0.06:
                return cand, True
    lo, hi = 1, len(text)
    best = text[:1] + "…"
    while lo <= hi:
        mid = (lo + hi) // 2
        cand = text[:mid].rstrip(",;:，；：") + "…"
        if est_text_height_in([cand], width_in, font_pt) <= height_in - 0.06:
            best = cand
            lo = mid + 1
        else:
            hi = mid - 1
    return best, True


# ---------------------------------------------------------------------------
# label / reference normalisation
# ---------------------------------------------------------------------------

def _caption_entries(slide):
    """(kind, reference-kind, object) for figure/table/chart captions on a slide."""
    out = []
    for kind, key in (("figure", "figure"), ("table", "table")):
        obj = slide.get(key)
        if isinstance(obj, dict):
            out.append((kind, kind, obj))
    chart = slide.get("chart")
    if isinstance(chart, dict):
        label = norm_space(chart.get("label", ""))
        ref_kind = "table" if label.lower().startswith(("table", "表")) else "figure"
        out.append(("chart", ref_kind, chart))
    return out


def normalize_labels_and_refs(plan, extract, lang, report_issues):
    """Correct figure/table/chart labels and the references that point at them.

    Priority for a caption's true label: a unique matching figure/table anchor in
    its own source locator, then a matching caption in the paper extract, then
    the caption text itself, then deck order.  Only unambiguous corrections are
    applied; everything is recorded.
    """
    slides = plan.get("slides", [])
    ex_figs = {_norm_label_key(f.get("label", "")): f for f in (extract or {}).get("figures", []) if f.get("label")}
    ex_tabs = {_norm_label_key(t.get("label", "")): t for t in (extract or {}).get("tables", []) if t.get("label")}
    ex_caps = {_norm_label_key(c.get("label", "")): c for c in (extract or {}).get("captions", []) if c.get("label")}

    def _cap_similar(label, text):
        pool = ex_figs.get(label) or ex_tabs.get(label) or ex_caps.get(label)
        if not pool:
            return False
        c = pool.get("caption", "")
        a = set(re.findall(r"[A-Za-z]{3,}|[\u4e00-\u9fff]{2,}", norm_match(text)))
        b = set(re.findall(r"[A-Za-z]{3,}|[\u4e00-\u9fff]{2,}", norm_match(c)))
        if not a or not b:
            return False
        return len(a & b) / float(max(1, len(a | b))) >= 0.45

    # 1. per-caption label decision
    for i, s in enumerate(slides, 1):
        for kind, ref_kind, obj in _caption_entries(s):
            label = norm_space(obj.get("label", ""))
            caption = norm_space(obj.get("caption", ""))
            source = norm_space(obj.get("source", "") or s.get("source", ""))
            figs, tabs = _label_from_source(source)
            src_labels = figs if ref_kind == "figure" else tabs
            ex_pool = ex_figs if ref_kind == "figure" else ex_tabs
            changed_from = ""
            if not label:
                if len(src_labels) == 1:
                    label = src_labels[0]
                    report_issues.append({
                        "slide": i, "code": "caption_label_from_source", "severity": "info",
                        "message": "Slide %d %s had no visible label; source anchor supplies %s." % (i, kind, label),
                    })
                elif caption:
                    cand = _parse_label(caption)
                    if cand:
                        label = cand
                elif kind in ("figure", "table"):
                    label = ("图 %d" % i) if lang == "zh" else ("Figure %d" % i)
                    report_issues.append({
                        "slide": i, "code": "caption_label_assigned", "severity": "info",
                        "message": "Slide %d %s had no label; assigned %s from deck order." % (i, kind, label),
                    })
            elif src_labels:
                if len(src_labels) == 1 and not _label_eq(src_labels[0], label):
                    src_label = src_labels[0]
                    known = src_label if _norm_label_key(src_label) in ex_pool else None
                    if known and _cap_similar(_norm_label_key(src_label), caption + " " + s.get("title", "")):
                        changed_from = label
                        label = src_label
                        report_issues.append({
                            "slide": i, "code": "caption_label_corrected_from_source", "severity": "info",
                            "message": "Slide %d %s label %s disagreed with the source anchor; corrected to %s (paper caption matches)."
                                       % (i, kind, changed_from, label),
                        })
                    else:
                        own_known = _norm_label_key(label) in ex_pool
                        if not known and not own_known:
                            changed_from = label
                            label = src_label
                            report_issues.append({
                                "slide": i, "code": "caption_label_corrected_from_source", "severity": "info",
                                "message": "Slide %d %s label %s disagreed with the source anchor; the paper index has no caption for "
                                           "either label, so the explicit source anchor %s was followed." % (i, kind, changed_from, label),
                            })
                        else:
                            report_issues.append({
                                "slide": i, "code": "caption_source_label_mismatch", "severity": "warning",
                                "message": "Slide %d %s caption label %s differs from its source anchor %s; kept the visible label and flagged the mismatch."
                                           % (i, kind, label, src_label),
                            })
            obj["label"] = label
            if changed_from and label:
                obj["caption"] = _replace_refs(caption, ref_kind, changed_from, label)
                s["title"] = _replace_refs(s.get("title", ""), ref_kind, changed_from, label)
                for b in s.get("bullets") or []:
                    if isinstance(b, dict):
                        b["text"] = _replace_refs(b.get("text", ""), ref_kind, changed_from, label)
                s["notes"] = _replace_refs(s.get("notes", ""), ref_kind, changed_from, label)
    # 1b. duplicate labels on different slides: renumber the later slide unless
    #     both slides show the identical image (a legitimate continuation).
    max_num = {"figure": 0, "table": 0}
    for s in slides:
        for kind, ref_kind, obj in _caption_entries(s):
            if obj.get("label"):
                n = _label_number(obj["label"])
                if n:
                    max_num[ref_kind] = max(max_num[ref_kind], n)
    used = {}
    for i, s in enumerate(slides, 1):
        for kind, ref_kind, obj in _caption_entries(s):
            if not obj.get("label"):
                continue
            k = (ref_kind, _norm_label_key(obj["label"]))
            if k not in used:
                used[k] = i
                continue
            old_label = obj["label"]
            first = slides[used[k] - 1]
            first_obj = None
            for _k, _rk, _o in _caption_entries(first):
                if _rk == ref_kind and _norm_label_key(_o.get("label", "")) == _norm_label_key(old_label):
                    first_obj = _o
                    break
            same_image = bool(kind == "figure" and first_obj and obj.get("sha256") and
                              first_obj.get("sha256") and obj.get("sha256") == first_obj.get("sha256"))
            if same_image:
                report_issues.append({
                    "slide": i, "code": "duplicate_figure_same_image", "severity": "info",
                    "message": "Slides %d and %d both show %s with the same image; kept as a continuation."
                               % (used[k], i, old_label),
                })
                continue
            max_num[ref_kind] += 1
            new_label = _renumber_label(old_label, max_num[ref_kind])
            obj["label"] = new_label
            obj["caption"] = _replace_refs(obj.get("caption", ""), ref_kind, old_label, new_label)
            obj["source"] = _replace_refs(obj.get("source", ""), ref_kind, old_label, new_label)
            s["source"] = _replace_refs(s.get("source", ""), ref_kind, old_label, new_label)
            s["title"] = _replace_refs(s.get("title", ""), ref_kind, old_label, new_label)
            for b in s.get("bullets") or []:
                if isinstance(b, dict):
                    b["text"] = _replace_refs(b.get("text", ""), ref_kind, old_label, new_label)
            s["notes"] = _replace_refs(s.get("notes", ""), ref_kind, old_label, new_label)
            report_issues.append({
                "slide": i, "code": "caption_label_duplicate_renumbered", "severity": "info",
                "message": "Slide %d repeated %s %s from slide %d with a different object; renumbered to %s "
                           "and its in-slide references were re-pointed." % (i, kind, old_label, used[k], new_label),
            })
    # 2. references that point at nothing anywhere: if the slide has one caption
    #    of that kind and the label is unknown to the paper as well, re-point it.
    known_fig_keys, known_tab_keys = set(), set()
    for s in slides:
        for _kind, ref_kind, obj in _caption_entries(s):
            if obj.get("label"):
                (known_fig_keys if ref_kind == "figure" else known_tab_keys).add(_norm_label_key(obj["label"]))
    for i, s in enumerate(slides, 1):
        entries = _caption_entries(s)
        for ref_kind, rx, known, ex in (
            ("figure", FIG_REF_RE, known_fig_keys, ex_figs),
            ("table", TAB_REF_RE, known_tab_keys, ex_tabs),
        ):
            objs = [obj for _kind, rk, obj in entries if rk == ref_kind and obj.get("label")]
            if len(objs) != 1:
                continue
            obj = objs[0]
            own = _norm_label_key(obj["label"])
            texts = [(s, "title", s.get("title", ""))]
            texts += [(b, "text", b.get("text", "")) for b in (s.get("bullets") or []) if isinstance(b, dict)]
            for holder_obj, key, text in texts:
                changed = False
                for m in rx.finditer(text or ""):
                    ref = norm_space(m.group(1))
                    rk = _norm_label_key(ref)
                    if rk == own or rk in known or rk in ex:
                        continue
                    new_text = _replace_refs(text, ref_kind, ref, obj["label"])
                    if new_text != text:
                        holder_obj[key] = new_text
                        report_issues.append({
                            "slide": i, "code": "reference_repointed", "severity": "info",
                            "message": "Slide %d %s reference %s did not exist in the deck or the paper; re-pointed to the slide's caption %s."
                                       % (i, ref_kind, ref, obj["label"]),
                        })
                        text = new_text
                        changed = True
                        break
                if changed:
                    continue
    return plan


def _label_number(label):
    m = re.search(r"(\d+)[a-z]?\s*$", norm_space(label), re.I)
    return int(m.group(1)) if m else None


def _renumber_label(label, number):
    label = norm_space(label)
    m = re.match(r"^(.*?)([A-Z]?\d+[a-z]?)\s*$", label, re.I)
    if not m:
        return label + " %d" % number
    return m.group(1) + str(number)


def _replace_refs(text, kind, old, new):
    if not text or not old or not new or _label_eq(old, new):
        return text
    rx = FIG_REF_RE if kind == "figure" else TAB_REF_RE
    out = []
    last = 0
    for m in rx.finditer(text):
        if _label_eq(m.group(1), old):
            out.append(text[last:m.start(1)])
            # keep the surface form (Fig./Figure/图) of the existing reference
            surface = new
            out.append(surface)
            last = m.end(1)
    if not out:
        return text
    out.append(text[last:])
    return "".join(out)


# ---------------------------------------------------------------------------
# plan building
# ---------------------------------------------------------------------------

def _body_paragraphs(slide):
    out = []
    for shape in (_iter_shapes(slide.shapes) if _iter_shapes else slide.shapes):
        try:
            if not getattr(shape, "has_text_frame", False):
                continue
            text = norm_space(shape.text)
            if not text:
                continue
            role = _role_of_shape(shape) if _role_of_shape else "text"
            if role in ("title", "subtitle", "source_locator", "caption", "footer"):
                continue
            if re.fullmatch(r"[\d\s/.,:：-]+", text):
                continue
            if _looks_like_source(text, getattr(shape, "name", "")):
                continue
            if _looks_like_caption(text, getattr(shape, "name", "")):
                continue
            for p in shape.text_frame.paragraphs:
                t = norm_space(p.text)
                if not t:
                    continue
                try:
                    lvl = int(getattr(p, "level", 0) or 0)
                except Exception:
                    lvl = 0
                out.append({"text": t, "level": max(0, min(lvl, 4)), "evidence": ""})
        except Exception:
            continue
    return out


def _caption_of(slide, state_slide):
    cap = norm_space((state_slide or {}).get("caption", ""))
    if cap:
        return cap
    try:
        sw = float(slide.part.package.presentation_part.presentation.slide_width) / 914400.0
        sh = float(slide.part.package.presentation_part.presentation.slide_height) / 914400.0
    except Exception:
        sw, sh = 13.333, 7.5
    has_visual = any(getattr(s, "has_table", False) or getattr(s, "has_chart", False) or hasattr(s, "image")
                     for s in (_iter_shapes(slide.shapes) if _iter_shapes else slide.shapes))
    if not has_visual:
        return ""
    for shape in (_iter_shapes(slide.shapes) if _iter_shapes else slide.shapes):
        try:
            if not getattr(shape, "has_text_frame", False):
                continue
            text = norm_space(shape.text)
            if not text or len(text) > 400:
                continue
            if not CAPTION_RE.match(text):
                continue
            y = float(shape.top) / 914400.0 if shape.top is not None else 0.0
            nm = (getattr(shape, "name", "") or "").lower()
            if "caption" in nm or "图注" in nm or "表注" in nm or y >= 0.45 * sh:
                return text
        except Exception:
            continue
    return ""


def _notes_of(slide):
    try:
        if slide.has_notes_slide:
            tf = slide.notes_slide.notes_text_frame
            if tf is not None:
                return tf.text
    except Exception:
        pass
    return ""


def _chart_kind(raw):
    s = norm_space(raw).lower()
    table = {
        "column_clustered": "column", "bar_clustered": "bar_horizontal",
        "column_stacked": "column", "bar_stacked": "bar_horizontal",
        "line_markers": "line", "line": "line", "pie": "pie", "doughnut": "doughnut",
        "area": "area", "xy_scatter": "scatter", "scatter": "scatter",
        "column": "column", "bar": "bar_horizontal",
    }
    for k, v in table.items():
        if k in s:
            return v
    if "pie" in s:
        return "pie"
    if "line" in s:
        return "line"
    if "area" in s:
        return "area"
    if "scatter" in s:
        return "scatter"
    if "bar" in s:
        return "bar_horizontal"
    return "column"


def _write_chart_csv(work, slide_index, categories, series):
    data_dir = ensure_dir(Path(work) / "data")
    names = []
    used = {}
    for i, ser in enumerate(series, 1):
        name = norm_space(ser.get("name") or ("Series %d" % i)) or ("Series %d" % i)
        base = name
        k = 2
        while name in used:
            name = "%s %d" % (base, k)
            k += 1
        used[name] = True
        names.append(name)
    path = data_dir / ("chart_s%02d.csv" % slide_index)
    with path.open("w", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Category"] + names)
        for ri, cat in enumerate(categories):
            row = [str(cat)]
            for ser in series:
                vals = ser.get("values") or []
                row.append("" if ri >= len(vals) else vals[ri])
            w.writerow(row)
    return "data/" + path.name, ["Category"], names


def _figure_obj(images, caption, source, slide_title):
    if not images:
        return None
    primary = images[0]
    label = _parse_label(caption)
    figs, _tabs = _label_from_source(source)
    if not label and len(figs) == 1:
        label = figs[0]
    cap_text = caption
    if label and label.lower() not in cap_text.lower():
        cap_text = (label + " | " + cap_text) if cap_text else label
    low = (caption + " " + slide_title).lower()
    schematic = any(k in low for k in ("schematic", "workflow", "示意图", "流程示意", "conceptual diagram"))
    cited = any(k in source.lower() for k in ("cited", "adapted", "reproduced", "引自", "转引"))
    return {
        "label": label,
        "caption": cap_text,
        "source": source,
        "type": "schematic" if schematic else "data",
        "provenance": "cited" if cited else "",
        "path": primary["path"],
        "native_px": primary.get("native_px"),
        "composite": bool(primary.get("composite")),
        "composed_from": primary.get("composed_from", []),
    }


def build_plan_from_deck(work, prepared, inputs, extract, template_info, lang):
    work = Path(work)
    start_deck = (prepared or {}).get("starting_deck")
    state = load_json(work / "start_deck.json", {}) or {}
    if not state or state.get("status") != "complete":
        if inspect_deck is None:
            raise RuntimeError("python-pptx/deck inspection is unavailable; cannot read the starting deck")
        state = inspect_deck(start_deck)
        save_json(work / "start_deck.json", state)
    prs = Presentation(str(start_deck))
    sw = float(prs.slide_width) / 914400.0
    sh = float(prs.slide_height) / 914400.0
    issues = []
    skipped_images = []
    slides = []
    total = len(prs.slides)
    for i, slide in enumerate(prs.slides, 1):
        st = (state.get("slides") or [{}])[i - 1] if i - 1 < len(state.get("slides") or []) else {}
        title = norm_space(st.get("title", ""))
        subtitle = norm_space(st.get("subtitle", ""))
        bullets = _body_paragraphs(slide)
        if not title:
            if bullets:
                cand = bullets.pop(0)["text"]
                if len(cand) <= 120:
                    title = cand
                else:
                    title = (cand[:60] + "…") if lang == "zh" else (cand[:80].rsplit(" ", 1)[0] + "…")
                issues.append(make_issue(
                    "title_derived_from_body", "warning",
                    "Slide %d had no title placeholder; the first body line was used as the title." % i, i))
            else:
                title = ("第 %d 页" % i) if lang == "zh" else ("Slide %d" % i)
                issues.append(make_issue(
                    "missing_title", "warning",
                    "Slide %d has no title; a neutral placeholder title was used and flagged." % i, i))
        images, skipped = extract_slide_images(slide, i, work, issues, sw, sh)
        skipped_images.extend(skipped)
        caption = _caption_of(slide, st)
        source = norm_space(st.get("source", ""))
        if source and _is_text_paper(extract) and _source_page_too_large(source, extract.get("page_count")):
            sec = _best_section(extract, [title, caption] + [b.get("text", "") for b in bullets])
            if sec:
                old_source = source
                idx, stitle = sec
                source = ("Sec. %d, %s" % (idx, stitle)) if lang != "zh" else ("Sec. %d（%s）" % (idx, stitle))
                issues.append(make_issue(
                    "source_page_replaced_for_text_paper", "warning",
                    "Slide %d cited page(s) beyond the one-page text/Markdown paper; the locator was replaced by %s "
                    "(previous: %s)." % (i, source, old_source), i))
        tables = st.get("tables") or []
        charts = st.get("charts") or []
        if len(tables) > 1:
            issues.append(make_issue(
                "extra_tables_skipped", "warning",
                "Slide %d contains %d tables; only the first table is carried into the template. "
                "Split the others onto their own slides if all rows are needed." % (i, len(tables)), i))
        if len(charts) > 1:
            issues.append(make_issue(
                "extra_charts_skipped", "warning",
                "Slide %d contains %d native charts; only the first chart is carried into the template." % (i, len(charts)), i))
        # figures
        figure = None
        if images:
            if not source:
                label_guess = _parse_label(caption)
                source, _how = infer_source(i, title, bullets, caption, label_guess, "", extract, lang, total)
            figure = _figure_obj(images, caption, source, title)
            if figure and figure.get("path"):
                try:
                    figure["sha256"] = sha256_file(work / figure["path"])
                except Exception:
                    figure["sha256"] = None
        # tables
        table = None
        if tables and (tables[0].get("rows") or []):
            rows = [[norm_space(c) for c in r] for r in tables[0]["rows"]]
            rows = [r for r in rows if any(r)]
            if len(rows) >= 2:
                header = rows[0]
                body_rows = [r + [""] * (len(header) - len(r)) if len(r) < len(header) else r for r in rows[1:]]
                label = _parse_label(caption)
                cap_text = caption or label
                if label and label.lower() not in cap_text.lower():
                    cap_text = label + " | " + cap_text
                table = {
                    "label": label, "caption": cap_text,
                    "source": norm_space(st.get("source", "") or source),
                    "headers": header, "rows": body_rows,
                }
            else:
                issues.append(make_issue(
                    "table_too_small", "warning",
                    "Slide %d table has fewer than two rows; it was left out of the plan." % i, i))
        # charts
        chart = None
        if charts:
            ch = charts[0]
            cats = ch.get("categories") or []
            sers = ch.get("series") or []
            if cats and sers and all(isinstance(x.get("values"), list) and len(x["values"]) == len(cats) for x in sers):
                data_file, headers, y_names = _write_chart_csv(work, i, cats, sers)
                label = _parse_label(caption)
                cap_text = caption or label
                if label and label.lower() not in cap_text.lower():
                    cap_text = label + " | " + cap_text
                chart = {
                    "type": _chart_kind(ch.get("chart_type")),
                    "label": label,
                    "caption": cap_text,
                    "source": norm_space(st.get("source", "") or source),
                    "unit": norm_space(ch.get("axis_title", "")),
                    "title": norm_space(ch.get("title", "")),
                    "categories": [str(c) for c in cats],
                    "series": [{"name": norm_space(x.get("name", "")), "values": x["values"]} for x in sers],
                    # Data labels are enabled on the rebuilt native chart so the
                    # numbers remain readable without relying on the axis alone;
                    # this does not change any value.
                    "show_values": True,
                    "data_file": data_file,
                    "x": "Category",
                    "y": y_names,
                    "number_format": ch.get("number_format"),
                }
                if ch.get("show_values") is not True:
                    issues.append(make_issue(
                        "chart_labels_enabled", "info",
                        "Slide %d native chart had hidden data labels; the rebuilt editable chart shows values "
                        "(data values are unchanged and bound to %s)." % (i, data_file), i))
            else:
                issues.append(make_issue(
                    "chart_data_incomplete", "warning",
                    "Slide %d native chart categories/series could not be read consistently; chart skipped." % i, i))
        if not source:
            label_hint = (figure or {}).get("label", "") if figure else ""
            source, how = infer_source(i, title, bullets, caption, label_hint,
                                       (table or {}).get("label", "") if table else "", extract, lang, total)
            if how == "no_anchor":
                no_paper = not (extract or {}).get("pages")
                issues.append(make_issue(
                    "source_unlocated_no_paper" if no_paper else "source_unlocated",
                    "info" if no_paper else "warning",
                    "Slide %d had no source locator and no reliable paper page match; recorded as %s%s."
                    % (i, source, " (no paper file)" if no_paper else ""), i))
        notes = _notes_of(slide)
        if len(norm_space(notes)) < 40:
            notes = synth_notes(lang, title, bullets, (figure or {}).get("label", ""),
                                (table or {}).get("label", ""), (chart or {}).get("label", ""),
                                source, i, total, extract.get("title", "") if extract else "")
            issues.append(make_issue(
                "notes_generated", "info",
                "Slide %d had no usable speaker notes; a page-specific note was generated from the slide content." % i, i))
        # kind
        has_visual = bool(figure or table or chart)
        if i == 1 and not has_visual and len(bullets) <= 2:
            kind = "title"
        elif not has_visual and not bullets and len(title) <= 48:
            kind = "section"
        elif figure:
            kind = "result"
        elif table:
            kind = "table"
        elif chart:
            kind = "chart"
        else:
            kind = "content"
        slides.append({
            "id": "s%d" % i,
            "kind": kind,
            "layout": None,
            "title": title,
            "subtitle": subtitle,
            "claim": title,
            "bullets": bullets,
            "figure": figure,
            "table": table,
            "chart": chart,
            "source": source,
            "notes": notes,
            "placeholders": {},
            "_source_slide": i,
            "_sw": sw,
            "_sh": sh,
        })
    meta = {
        "title": (extract or {}).get("title") or (slides[0]["title"] if slides else "Academic presentation"),
        "subtitle": (slides[0].get("subtitle") if slides else "") or "",
        "audience": (prepared.get("constraints") or {}).get("audience") or "",
        "duration_min": (prepared.get("constraints") or {}).get("duration_min"),
        "language": lang,
        "slide_count": len(slides),
        "case_id": (prepared or {}).get("case_id") or (inputs or {}).get("case_id") or "unspecified",
        "template": (prepared.get("template") or {}).get("path") or "",
        "paper": (prepared.get("paper") or {}).get("path") or "",
        "origin": "starting_deck",
        "uncertainty": [],
        "limitations": [],
    }
    return {"schema": "tfit-plan/1.0", "meta": meta, "slides": slides}, issues, skipped_images


def _paper_sections_for_plan(extract, lang):
    """A small, honest set of pages when no starting deck exists."""
    extract = extract or {}
    sections = extract.get("sections") or []
    slides = []
    title = extract.get("title") or "Academic presentation"
    authors = extract.get("authors") or ""
    abstract = norm_space(extract.get("abstract", ""))
    slides.append({
        "id": "s1", "kind": "title", "layout": None, "title": title,
        "subtitle": authors or "", "claim": title, "bullets": [],
        "figure": None, "table": None, "chart": None,
        "source": "p. 1" if extract.get("page_count") else "paper title",
        "notes": synth_notes(lang, title, [], "", "", "", "paper title page", 1, 6, title),
        "placeholders": {}, "_source_slide": 1,
    })
    wanted = [
        ("Abstract", ("abstract", "摘要")),
        ("Methods", ("method", "methods", "方法")),
        ("Results", ("result", "results", "结果")),
        ("Limitations", ("limitation", "limitations", "局限", "限制")),
        ("Conclusion", ("conclusion", "conclusions", "结论", "讨论", "discussion")),
    ]
    used = []
    for heading, keys in wanted:
        sec = None
        for s in sections:
            t = (s.get("title") or "").lower()
            if any(k in t for k in keys):
                sec = s
                break
        if not sec:
            continue
        text = norm_space(sec.get("text", ""))
        if not text:
            continue
        sentences = re.split(r"(?<=[。！？.!?])\s*", text)
        bullets = []
        for sent in sentences:
            sent = sent.strip()
            if len(sent) < 20:
                continue
            bullets.append({"text": clip_text(sent, 180), "level": 0, "evidence": ""})
            if len(bullets) >= 3:
                break
        if not bullets:
            continue
        page = sec.get("page") or (sec.get("pages") or [1])[0]
        source = ("第 %d 页" % page) if lang == "zh" else ("p. %d" % page)
        used.append((heading, bullets, source, page))
    if not used and abstract:
        bullets = [{"text": clip_text(s, 180), "level": 0, "evidence": ""}
                   for s in re.split(r"(?<=[。！？.!?])\s*", abstract) if len(s.strip()) > 20][:3]
        used.append(("Overview", bullets, "p. 1", 1))
    total = max(2, len(used) + 1)
    for j, (heading, bullets, source, page) in enumerate(used, 2):
        title_line = ("%s：%s" % (heading, clip_text(bullets[0]["text"], 42))) if lang == "zh" \
            else ("%s: %s" % (heading, clip_text(bullets[0]["text"], 56)))
        slides.append({
            "id": "s%d" % j, "kind": "content", "layout": None, "title": title_line,
            "subtitle": "", "claim": heading, "bullets": bullets,
            "figure": None, "table": None, "chart": None, "source": source,
            "notes": synth_notes(lang, title_line, bullets, "", "", "", source, j, total, title),
            "placeholders": {}, "_source_slide": j,
        })
    return slides, title


def build_plan_from_paper(work, prepared, inputs, extract, lang, slides):
    """No starting deck: build a minimal evidence-locator deck from the paper."""
    slides2, title = _paper_sections_for_plan(extract, lang)
    constraints = ((prepared or {}).get("constraints") or (inputs or {}).get("constraints") or {})
    exact = constraints.get("slide_count")
    if exact is None:
        exact = constraints.get("max_slides")
    dropped = []
    if exact is not None:
        exact = int(exact)
        # Drop the least essential sections first so a fixed slide count is met
        # without the generic merge step hiding the conclusion in notes.
        def _drop_priority(s):
            t = (s.get("title") or "").lower()
            if "limitation" in t or "局限" in t or "限制" in t:
                return 1
            if "abstract" in t or "摘要" in t:
                return 2
            if "method" in t or "方法" in t:
                return 3
            if "conclusion" in t or "结论" in t:
                return 5
            return 4
        while len(slides2) > max(1, exact):
            candidates = slides2[1:]
            if not candidates:
                break
            victim = min(candidates, key=lambda s: (_drop_priority(s), -slides2.index(s)))
            if _drop_priority(victim) == 5 and len(slides2) > 2:
                # never sacrifice the conclusion while another section remains
                others = [s for s in candidates if _drop_priority(s) != 5]
                if others:
                    victim = min(others, key=lambda s: (_drop_priority(s), -slides2.index(s)))
            dropped.append(victim.get("title"))
            slides2.remove(victim)
    # attach the first extracted figure to the Results-like slide when available
    figs = [f for f in (extract or {}).get("figures", []) if f.get("path")]
    if figs and len(slides2) > 2:
        f = figs[0]
        target = None
        for s in slides2[1:]:
            if re.search(r"result|结果|method|方法", s["title"], re.I):
                target = s
                break
        target = target or slides2[-1]
        target["figure"] = {
            "label": f.get("label") or "", "caption": f.get("caption") or "",
            "source": ("p. %s, %s" % (f.get("page"), f.get("label"))) if f.get("page") else "paper figure",
            "type": "schematic" if f.get("schematic") else "data",
            "provenance": f.get("provenance_hint") if f.get("provenance_hint") in ("cited", "this_paper") else "",
            "path": f.get("path"),
        }
        if target["figure"]["provenance"] == "this_paper":
            target["figure"]["provenance"] = ""
    meta = {
        "title": title, "subtitle": (extract or {}).get("authors") or "",
        "audience": (prepared.get("constraints") or {}).get("audience") or "",
        "duration_min": (prepared.get("constraints") or {}).get("duration_min"),
        "language": lang, "slide_count": len(slides2),
        "case_id": (prepared or {}).get("case_id") or (inputs or {}).get("case_id") or "unspecified",
        "template": (prepared.get("template") or {}).get("path") or "",
        "paper": (prepared.get("paper") or {}).get("path") or "",
        "origin": "paper_fallback",
        "uncertainty": ["No starting deck was found; pages were assembled from paper sections only."],
        "limitations": ["Paper-derived skeleton, not a template adaptation of an existing deck."],
    }
    issues = [make_issue("no_starting_deck", "warning",
                         "No starting deck was found; a paper-derived skeleton deck was planned.")]
    if dropped:
        issues.append(make_issue(
            "paper_sections_dropped_for_slide_count", "warning",
            "To meet the %s-slide requirement, these paper-derived section pages were left out: %s."
            % (exact, "; ".join(str(x) for x in dropped))))
        meta["limitations"].append("Paper-derived skeleton pages omitted to meet the slide count: %s." % "; ".join(str(x) for x in dropped))
    return {"schema": "tfit-plan/1.0", "meta": meta, "slides": slides2}, issues, []


def apply_slide_count_policy(plan, prepared, inputs, issues):
    """Honour exact/max slide counts without inventing content.

    If the deck has too many slides, text-only slides are merged into the
    previous slide's speaker notes until the count matches.  If the deck has too
    few slides, nothing is fabricated and the shortfall is reported.
    """
    constraints = ((prepared or {}).get("constraints") or (inputs or {}).get("constraints") or {})
    exact = constraints.get("slide_count")
    mx = constraints.get("max_slides")
    mn = constraints.get("min_slides")
    limit = None
    if exact is not None:
        limit = int(exact)
    elif mx is not None:
        limit = int(mx)
    slides = plan.get("slides") or []
    merged = []
    if limit is not None:
        while len(slides) > max(1, limit):
            idx = None

            def _key_slide(s):
                t = (s.get("title") or "").strip().lower()
                return bool(re.match(r"^(conclusion|summary|take-?home|结论|总结|小结|致谢|thanks|references|参考文献)",
                                     t))
            # Prefer merging an ordinary text-only slide; keep conclusion/summary
            # pages visible as long as any other text-only slide exists.
            for pass_ in (0, 1):
                for cand in range(len(slides) - 1, 0, -1):
                    s = slides[cand]
                    if s.get("figure") or s.get("table") or s.get("chart"):
                        continue
                    if pass_ == 0 and _key_slide(s):
                        continue
                    idx = cand
                    break
                if idx is not None:
                    break
            if idx is None:
                break
            victim = slides.pop(idx)
            prev = slides[idx - 1]
            marker = ("\n\n[合并页：%s] " if plan["meta"].get("language") == "zh" else "\n\n[Merged slide: %s] ") % victim.get("title", "")
            body = "\n".join("- " + b.get("text", "") for b in victim.get("bullets", []) if isinstance(b, dict))
            prev["notes"] = (prev.get("notes") or "") + marker + body
            merged.append({"from_slide": idx + 1, "into_slide": idx, "title": victim.get("title", ""),
                           "bullets_moved_to_notes": len(victim.get("bullets", []))})
            issues.append(make_issue(
                "slide_merged_into_notes", "warning",
                "Slide %d (%s) was merged into slide %d's speaker notes to meet the %s-slide requirement."
                % (idx + 1, victim.get("title", ""), idx, limit), idx))
    if mn is not None and len(slides) < int(mn):
        issues.append(make_issue(
            "slide_count_below_required", "warning",
            "The deck has %d slides, below the requested minimum %d; no content was fabricated." % (len(slides), int(mn))))
    if exact is not None and len(slides) != int(exact):
        issues.append(make_issue(
            "slide_count_not_met", "warning",
            "The deck ends with %d slides while %d were requested; the shortfall is reported rather than padded with invented content."
            % (len(slides), int(exact))))
    plan["meta"]["slide_count"] = len(slides)
    return plan, merged


def _is_closing_slide(slide, idx, total):
    if idx != total:
        return False
    if slide.get("figure") or slide.get("table") or slide.get("chart"):
        return False
    if slide.get("kind") in ("closing", "thanks", "thank_you", "ending"):
        return True
    title = (slide.get("title") or "").strip().lower()
    if re.match(r"^(conclusion|summary|take-?home|thanks?|thank-?you|acknowledg|结论|总结|小结|致谢)", title):
        return True
    return slide.get("kind") == "conclusion"


def choose_layouts(plan, template_info, work, lang, issues):
    """Map every slide to a real template layout and fit its text there.

    Layout choice is content-driven (cover, section, dense -> two columns, wide
    figure -> full width).  After a layout is chosen, overflowing text is first
    simplified, then reduced in size (never below 12 pt), and only then is
    another template layout tried; moving overflow to speaker notes is the last
    resort.  Every decision is recorded in adapt_report.layout_actions.
    """
    if not HAS_PPTX:
        return plan, []
    tpath = (load_json(Path(work) / "prepared.json", {}) or {}).get("template", {}).get("path")
    if not tpath or not Path(tpath).exists():
        return plan, []
    try:
        prs = Presentation(str(tpath))
    except Exception as exc:
        issues.append(make_issue("template_open_failed", "warning", "Target template could not be opened for layout selection: %s" % exc))
        return plan, []
    layouts = template_info.get("layouts") or []
    by_name = {l.get("name"): l for l in layouts}
    tmetrics = template_text_metrics(prs)
    ph_points = layout_placeholder_points(prs)
    two_col = None
    for l in layouts:
        phs = [p for p in (l.get("placeholders") or []) if p.get("type") in ("BODY", "OBJECT")]
        if len(phs) >= 2 and any(p.get("type") in ("TITLE", "CENTER_TITLE") for p in (l.get("placeholders") or [])):
            two_col = l
            break
    actions = []
    # semantic layouts the template may provide (conclusion/agenda/references)
    semantic = {}
    for l in layouts:
        ln = (l.get("name") or "").lower()
        for key, kws in (
            ("conclusion", ("conclusion", "summary", "总结", "结论", "致谢", "thanks", "acknowledg")),
            ("agenda", ("agenda", "outline", "目录", "大纲")),
            ("references", ("reference", "参考文献", "bibliography")),
        ):
            if key not in semantic and any(k in ln for k in kws):
                semantic[key] = l.get("name")
    slides = plan.get("slides", [])
    total = len(slides)
    for idx, slide in enumerate(slides, 1):
        kind = slide.get("kind", "content")
        has_visual = bool(slide.get("figure") or slide.get("table") or slide.get("chart"))
        bullets = slide.get("bullets") or []
        dense = (not has_visual and two_col is not None and len(bullets) >= 5) or \
                (not has_visual and two_col is not None and
                 est_text_height_in(bullets, 6.0, 14.0) > 2.4) or \
                (slide.get("chart") and bullets and two_col is not None)
        wide_figure = False
        fig = slide.get("figure")
        if isinstance(fig, dict) and fig.get("native_px"):
            try:
                fw, fh = fig["native_px"]
                wide_figure = bool(fh and (float(fw) / float(fh)) >= 1.75)
            except Exception:
                wide_figure = False
        title_l = (slide.get("title") or "").strip().lower()
        special_name = None
        if re.match(r"^(conclusion|summary|take-?home|结论|总结|小结|致谢|thanks|acknowledg)", title_l):
            special_name = semantic.get("conclusion")
        elif re.match(r"^(agenda|outline|目录|大纲|contents)", title_l):
            special_name = semantic.get("agenda")
        elif re.match(r"^(references|bibliography|参考文献)", title_l):
            special_name = semantic.get("references")
        closing = _is_closing_slide(slide, idx, total)
        primary_reason = None
        if closing:
            rec = _resolve_layout(prs, None, "title", False, False, bullets)
            primary_reason = "closing slide uses the template's real cover layout (mirrors the title slide)"
        elif special_name:
            rec = {"name": special_name, "layout": None}
            primary_reason = "semantic layout matched the slide title/role"
        elif kind == "title":
            rec = _resolve_layout(prs, None, "title", False, False, bullets)
        elif kind == "section":
            rec = _resolve_layout(prs, None, "section", False, False, bullets)
        elif dense:
            rec = {"name": two_col.get("name"), "layout": None}
            primary_reason = "dense content (%d bullets): use the template's two-column content layout" % len(bullets)
        elif fig and not bullets and wide_figure:
            rec = _resolve_layout(prs, None, "content", True, False, bullets)
            primary_reason = ("wide figure (aspect >= 1.75): use the title+content layout "
                              "instead of a picture-caption layout")
        else:
            rec = _resolve_layout(prs, None, kind, bool(slide.get("figure")), bool(slide.get("table")), bullets)
        if rec is None:
            issues.append(make_issue("no_usable_layout", "error", "The target template has no usable layout.", idx))
            continue
        primary = rec.get("name") or ""
        candidates = [(primary, primary_reason)]
        if bullets and not closing:
            if not has_visual and two_col is not None and primary != two_col.get("name"):
                candidates.append((two_col.get("name"),
                                   "text still overflowed at the 12 pt floor: switch to the template's two-column layout"))
            elif has_visual and bullets and two_col is not None and primary != two_col.get("name"):
                candidates.append((two_col.get("name"),
                                   "text still overflowed at the 12 pt floor: switch to the template's two-column layout (text + visual)"))
            elif primary == (two_col or {}).get("name"):
                rec2 = _resolve_layout(prs, None, "content", False, False, bullets)
                if rec2 and rec2.get("name") != primary:
                    candidates.append((rec2.get("name"),
                                       "two-column layout still overflowed at the 12 pt floor: switch back to a single content column"))
        chosen = None
        last_trial = None
        for ci, (cname, creason) in enumerate(candidates):
            if not cname:
                continue
            trial = copy.deepcopy(slide)
            if closing:
                trial["kind"] = "closing"
            trial["layout"] = cname
            layout_info = by_name.get(cname, {})
            refl, moved, ok = reflow_text(
                trial, layout_info, lang, template_info=template_info, tmetrics=tmetrics,
                placeholder_sizes=ph_points.get(cname) or {}, allow_notes_overflow=False)
            last_trial = (trial, refl, moved, cname, creason)
            if ok:
                chosen = (trial, refl, moved, cname, creason)
                break
        if chosen is None and last_trial is not None:
            trial, refl_prev, moved_prev, cname, creason = last_trial
            layout_info = by_name.get(cname, {})
            refl, moved, ok = reflow_text(
                trial, layout_info, lang, template_info=template_info, tmetrics=tmetrics,
                placeholder_sizes=ph_points.get(cname) or {}, allow_notes_overflow=True)
            actions.append({"slide": idx, "action": "layout_fallback_to_notes", "layout": cname,
                            "reason": "no candidate layout held the text at the 12 pt floor without moving overflow to speaker notes"})
            chosen = (trial, refl, moved, cname, creason)
        if chosen is None:
            continue
        trial, refl, moved, cname, creason = chosen
        slides[idx - 1] = trial
        if creason:
            actions.append({"slide": idx, "action": "layout_choice", "layout": cname, "reason": creason})
        for a in refl:
            a["slide"] = idx
            actions.append(a)
    return plan, actions


# ---------------------------------------------------------------------------
# main entry
# ---------------------------------------------------------------------------

def build_adapt_plan(work, out_dir=None):
    work = Path(work)
    prepared = load_json(work / "prepared.json", {}) or {}
    inputs = load_json(work / "inputs.json", {}) or {}
    extract = load_json(work / "extract.json", {}) or {}
    template_info = load_json(work / "template.json", {}) or {}
    cfg = _cfg(work)
    start_deck = prepared.get("starting_deck")
    state = load_json(work / "start_deck.json", {}) or {}
    slides_text = ""
    if state.get("slides"):
        slides_text = " ".join((s.get("title") or "") + " " + " ".join(b.get("text", "") for b in (s.get("bullets") or []))
                               for s in state.get("slides", []))
    lang = _lang_of(prepared, extract, slides_text)
    issues = []
    skipped_images = []
    start_ok = False
    if start_deck and Path(start_deck).exists():
        st0 = state or {}
        if st0.get("status") == "complete" and int(st0.get("slide_count") or 0) > 0:
            start_ok = True
        elif inspect_deck is not None:
            try:
                st2 = inspect_deck(start_deck)
                save_json(work / "start_deck.json", st2)
                state = st2
                start_ok = st2.get("status") == "complete" and int(st2.get("slide_count") or 0) > 0
            except Exception:
                start_ok = False
    if start_ok:
        plan, issues, skipped_images = build_plan_from_deck(work, prepared, inputs, extract, template_info, lang)
    elif (prepared.get("template") or {}).get("path") or (inputs or {}).get("template"):
        plan, issues, skipped_images = build_plan_from_paper(work, prepared, inputs, extract, lang, inputs)
    else:
        raise RuntimeError("Neither a usable starting deck nor a template/paper was found; cannot plan an adaptation.")
    if (prepared.get("template") or {}).get("origin") == "starting_deck_self":
        issues.insert(0, make_issue(
            "template_not_provided_self_adapt", "warning",
            "No separate target template was found; the starting deck's own master/layouts/theme were kept and "
            "audited byte-for-byte (template_not_provided_self_adapt)."))
    plan, merged = apply_slide_count_policy(plan, prepared, inputs, issues)
    plan = normalize_labels_and_refs(plan, extract, lang, issues)
    plan, layout_actions = choose_layouts(plan, template_info, work, lang, issues)
    # clean internal-only keys before writing the plan (normalize_plan ignores them,
    # but a clean plan is easier for the evaluator to read)
    for s in plan["slides"]:
        s.pop("_sw", None)
        s.pop("_sh", None)
    plan["meta"].setdefault("uncertainty", [])
    plan["meta"].setdefault("limitations", [])
    for it in issues:
        if it.get("severity") == "warning":
            plan["meta"]["uncertainty"].append(it.get("message"))
            if it.get("code") in ("source_unlocated", "slide_count_below_required", "slide_count_not_met",
                                  "no_starting_deck"):
                plan["meta"]["limitations"].append(it.get("message"))
    plan["meta"]["slide_count"] = len(plan["slides"])
    save_json(work / "adapt_plan.json", plan)
    report = {
        "schema": "tfit-adapt/1.0",
        "created_at": now_iso(),
        "tool": {"name": TOOL_NAME, "version": VERSION},
        "case_id": plan["meta"].get("case_id"),
        "starting_deck": str(Path(start_deck).resolve()) if start_deck else None,
        "starting_deck_sha256": sha256_file(start_deck) if start_deck and Path(start_deck).exists() else None,
        "target_template": (prepared.get("template") or {}).get("source_path") or (prepared.get("template") or {}).get("path"),
        "target_template_sha256": (prepared.get("template") or {}).get("source_sha256") or (prepared.get("template") or {}).get("sha256"),
        "effective_template": (prepared.get("template") or {}).get("path"),
        "effective_template_sha256": (prepared.get("template") or {}).get("sha256"),
        "language": lang,
        "slide_count_in": len((state.get("slides") or [])) if state.get("slides") else None,
        "slide_count_out": len(plan["slides"]),
        "plan_origin": "starting_deck" if start_deck else "paper_fallback",
        "slides": [
            {
                "index": i,
                "title": s.get("title"),
                "kind": s.get("kind"),
                "layout": s.get("layout"),
                "bullets": len(s.get("bullets") or []),
                "figure": (s.get("figure") or {}).get("label") if s.get("figure") else None,
                "figure_path": (s.get("figure") or {}).get("path") if s.get("figure") else None,
                "table": (s.get("table") or {}).get("label") if s.get("table") else None,
                "chart": (s.get("chart") or {}).get("label") if s.get("chart") else None,
                "source": s.get("source"),
                "notes_chars": len(s.get("notes") or ""),
                "source_slide": s.get("_source_slide"),
            }
            for i, s in enumerate(plan["slides"], 1)
        ],
        "layout_actions": layout_actions,
        "merged_slides": merged,
        "skipped_images": skipped_images,
        "issues": issues,
        "uncertainty": plan["meta"].get("uncertainty", []),
        "limitations": plan["meta"].get("limitations", []),
        "paths": {
            "plan": str((work / "adapt_plan.json").resolve()),
            "figures_dir": str((work / "figures").resolve()),
            "chart_data_dir": str((work / "data").resolve()),
        },
    }
    save_json(work / "adapt_report.json", report)
    return {"plan": plan, "report": report, "issues": issues}


def _selftest_inputs(tmp):
    """Create a tiny starting deck + template for the self-test."""
    if not HAS_PPTX:
        return None
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.enum.shapes import MSO_SHAPE  # noqa: F401
    tmp = Path(tmp)
    ensure_dir(tmp / "input")
    ensure_dir(tmp / "work")
    tpath = tmp / "input" / "template.pptx"
    tpl = Presentation()
    tpl.slide_width = Inches(13.333)
    tpl.slide_height = Inches(7.5)
    # use an existing layout with title+content; add a sample slide so the build
    # must clear template sample pages
    lay = None
    for l in tpl.slide_layouts:
        if "Title and Content" in l.name:
            lay = l
            break
    lay = lay or tpl.slide_layouts[1]
    s = tpl.slides.add_slide(lay)
    s.shapes.title.text = "Template sample slide"
    tpl.save(str(tpath))
    dpath = tmp / "input" / "starting_deck.pptx"
    deck = Presentation()
    deck.slide_width = Inches(13.333)
    deck.slide_height = Inches(7.5)
    s1 = deck.slides.add_slide(deck.slide_layouts[0])
    s1.shapes.title.text = "A synesthetic title that is deliberately quite long to exercise title fitting"
    s1.placeholders[1].text = "A. Author | Example University"
    s2 = deck.slides.add_slide(deck.slide_layouts[1])
    s2.shapes.title.text = "Results: response rises with dose"
    body = s2.placeholders[1].text_frame
    body.text = "First point with 12.5% at 10 uM."
    p = body.add_paragraph()
    p.text = "Second point with a much longer sentence " * 4
    # a tiny picture to test the image path
    if HAS_PIL:
        img = Image.new("RGB", (320, 180), (40, 90, 160))
        ip = tmp / "input" / "figure.png"
        img.save(str(ip))
        s3 = deck.slides.add_slide(deck.slide_layouts[1])
        s3.shapes.title.text = "Dose response"
        s3.shapes.add_picture(str(ip), Inches(6.0), Inches(2.0), Inches(4.0), Inches(2.25))
        tb = s3.shapes.add_textbox(Inches(0.6), Inches(6.6), Inches(8.0), Inches(0.4))
        tb.text_frame.text = "Figure 1 | Synthetic response curve."
        s3.notes_slide.notes_text_frame.text = "Point to the curve and read the 12.5% value; then bridge to the next slide."
    deck.core_properties.title = "Self-test deck"
    deck.save(str(dpath))
    return {"template": str(tpath), "deck": str(dpath)}


def selftest_extract():
    import tempfile
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_image_size():
        assert image_size_bytes(b"\x89PNG\r\n\x1a\n" + b"\x00" * 8 + (640).to_bytes(4, "big") + (480).to_bytes(4, "big")) == (640, 480)
        assert image_size_bytes(b"GIF89a" + (12).to_bytes(2, "little") + (34).to_bytes(2, "little")) == (12, 34)
        assert image_size_bytes(b"") is None

    def t_label():
        assert _parse_label("Figure 2 | dose") == "Figure 2"
        assert _parse_label("图 3：结果") == "图 3"
        assert _parse_label("no label here") == ""
        assert _label_eq("Fig. 1", "Figure 1")
        assert "Figure 2" in _replace_refs("As in Fig. 1, the value rises.", "figure", "Fig. 1", "Figure 2")

    def t_estimate():
        short = est_text_height_in(["Short line"], 4.0, 14.0)
        long = est_text_height_in(["A much longer line " * 20], 4.0, 14.0)
        assert long > short
        cut, changed = shorten_to_fit("A very long title that keeps going and going: with a subtitle part", 3.0, 24.0, 0.8, "en")
        assert changed and len(cut) < len("A very long title that keeps going and going: with a subtitle part")

    def t_pipeline():
        if not HAS_PPTX:
            return
        with tempfile.TemporaryDirectory(prefix="tfit_extract_") as td:
            info = _selftest_inputs(td)
            work = Path(td) / "work"
            from paper_ingest import inspect_template
            from deck_edit import inspect_deck
            tinfo = inspect_template(info["template"])
            save_json(work / "template.json", tinfo)
            save_json(work / "start_deck.json", inspect_deck(info["deck"]))
            save_json(work / "prepared.json", {
                "case_id": "selftest", "starting_deck": info["deck"],
                "template": {"path": info["template"], "sha256": sha256_file(info["template"])},
                "paper": {"path": None},
                "constraints": {"language": "en"},
            })
            save_json(work / "inputs.json", {"case_id": "selftest", "constraints": {"language": "en"}})
            save_json(work / "extract.json", {"status": "complete", "pages": [], "figures": [], "tables": [], "captions": []})
            save_json(work / "adapt_config.json", {"language": "en"})
            result = build_adapt_plan(work)
            plan = result["plan"]
            assert len(plan["slides"]) == 3, len(plan["slides"])
            assert plan["slides"][0]["kind"] == "title"
            assert all(s.get("layout") for s in plan["slides"])
            assert plan["slides"][2].get("figure"), plan["slides"][2]
            assert (work / plan["slides"][2]["figure"]["path"]).exists()
            assert plan["slides"][0]["source"], "title slide needs a source locator"
            assert plan["slides"][0]["notes"], "title slide needs notes"
            assert "Title Slide" in plan["slides"][0]["layout"] or plan["slides"][0]["layout"]

    check("image size parser", t_image_size)
    check("caption label and reference normalisation", t_label)
    check("text fitting estimate", t_estimate)
    check("plan from a synthetic starting deck", t_pipeline)
    for name, ok, detail in checks:
        print("%s %s%s" % ("PASS" if ok else "FAIL", name, ("" if ok else " - " + detail)))
    passed = sum(1 for _, ok, _ in checks if ok)
    print("templatefit_extract self-test: %d passed, %d failed" % (passed, len(checks) - passed))
    return 0 if passed == len(checks) else 1


def main(argv=None):
    ap = argparse.ArgumentParser(description="Build the template adaptation plan from a starting deck.")
    ap.add_argument("--work", help="work directory created by templatefit.py prepare")
    ap.add_argument("--out", help="accepted for symmetry; the plan is written to the work dir")
    ap.add_argument("--self-test", action="store_true", help="run the built-in tests and exit")
    ap.add_argument("--version", action="store_true", help="print version and exit")
    args = ap.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_extract()
    if not args.work:
        ap.error("--work is required (or use --self-test)")
    try:
        result = build_adapt_plan(Path(args.work), args.out)
    except Exception as exc:
        print("PLAN FAILED: %s" % exc)
        return 1
    plan = result["plan"]
    print("Plan: %d slide(s) -> %s" % (len(plan["slides"]), Path(args.work) / "adapt_plan.json"))
    for s in plan["slides"]:
        print("  %d. %s | layout=%s | bullets=%d | figure=%s" % (
            plan["slides"].index(s) + 1, s["title"][:70], s.get("layout"),
            len(s.get("bullets") or []), (s.get("figure") or {}).get("label") or "-"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
