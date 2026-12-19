#!/usr/bin/env python3
"""Shared utilities for tfit.

This module uses only the Python standard library. Optional third-party
libraries are imported lazily by the modules that need them so that a missing
package produces an explicit capability report instead of an import crash.
"""
from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

VERSION = "2.0.0"
TOOL_NAME = "tfit"
SCHEMA_PLAN = "tfit-plan/1.0"
SCHEMA_EXTRACT = "paper-extract/1.0"
SCHEMA_TEMPLATE = "pptx-template/1.0"
SCHEMA_RESULT = "tfit-result/1.0"

_ABBREVIATIONS = {
    "fig", "figs", "eq", "eqs", "ref", "refs", "al", "e.g", "i.e", "vs",
    "etc", "dr", "prof", "mr", "ms", "no", "vol", "pp", "approx", "ca",
    "cf", "resp", "sec", "sect", "tab", "suppl",
}


def now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def ensure_dir(path) -> Path:
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p


def load_json(path, default=None):
    p = Path(path)
    try:
        with p.open("r", encoding="utf-8-sig") as fh:
            return json.load(fh)
    except Exception:
        return default


def save_json(path, obj) -> None:
    p = Path(path)
    ensure_dir(p.parent)
    tmp = p.with_suffix(p.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8", newline="\n") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)
        fh.write("\n")
    os.replace(tmp, p)


def read_text(path, default="") -> str:
    try:
        return Path(path).read_text(encoding="utf-8-sig")
    except Exception:
        return default


def write_text(path, text) -> None:
    p = Path(path)
    ensure_dir(p.parent)
    p.write_text(text, encoding="utf-8", newline="\n")


def sha256_file(path) -> str:
    h = hashlib.sha256()
    with Path(path).open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 128), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def relpath(path, start) -> str:
    try:
        return os.path.relpath(str(Path(path).resolve()), str(Path(start).resolve())).replace("\\", "/")
    except Exception:
        return str(path).replace("\\", "/")


def resolve_path(value, base_dirs=()) -> Path | None:
    if not value:
        return None
    p = Path(str(value)).expanduser()
    if p.is_absolute():
        return p if p.exists() else None
    for base in base_dirs:
        if base is None:
            continue
        q = Path(base) / p
        if q.exists():
            return q.resolve()
    return None


def norm_space(text) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def norm_match(text) -> str:
    """Normalize for cross-renderer text comparisons."""
    s = unicodedata.normalize("NFKC", str(text or ""))
    s = s.replace("\u00ad", "").replace("\u2010", "-").replace("\u2011", "-")
    s = re.sub(r"[\u2022\u25aa\u25e6\u25cf\u00b7\u2023\u2043]", "", s)
    s = re.sub(r"\s+", "", s)
    return s.lower()


def is_cjk(text) -> bool:
    s = str(text or "")
    cjk = len(re.findall(r"[\u3400-\u9fff]", s))
    return cjk >= max(2, len(re.findall(r"[A-Za-z]", s)) // 4)


def slugify(text, max_len=48) -> str:
    s = unicodedata.normalize("NFKC", str(text or ""))
    s = re.sub(r"[^\w\u3400-\u9fff.-]+", "-", s, flags=re.UNICODE).strip("-_.")
    s = re.sub(r"-+", "-", s)
    return (s or "item")[:max_len].strip("-_.") or "item"


def split_sentences(text, max_chars=20000):
    """Sentence splitter for English and Chinese, keeping common abbreviations intact."""
    s = norm_space(text)[:max_chars]
    if not s:
        return []
    if is_cjk(s):
        # Chinese sentence-final punctuation does not need a following space.
        # Split it first, then run the English-aware splitter inside each chunk.
        out = []
        for chunk in re.split(r"(?<=[。！？])", s):
            chunk = chunk.strip()
            if chunk:
                out.extend(_split_sentences_english(chunk))
        return out
    return _split_sentences_english(s)


def _split_sentences_english(s):
    if not s:
        return []
    out = []
    start = 0
    for m in re.finditer(r"([.!?])(\s+)(?=[A-Z0-9\u3400-\u9fff(\[])", s):
        end = m.end(1)
        chunk = s[start:end].strip()
        if not chunk:
            start = m.end()
            continue
        tail = chunk.rsplit(" ", 1)[-1].rstrip(".!?")
        tail = re.sub(r"^[\(\[\"'“”‘’]+|[\)\]\"'“”‘’]+$", "", tail).lower()
        if tail in _ABBREVIATIONS or re.fullmatch(r"[A-Z]", tail):
            continue
        out.append(chunk)
        start = m.end()
    tail = s[start:].strip()
    if tail:
        out.append(tail)
    return out


def clip_text(text, limit=180, ellipsis="...") -> str:
    s = norm_space(text)
    if len(s) <= limit:
        return s
    cut = s[: limit - len(ellipsis)]
    if " " in cut:
        cut = cut.rsplit(" ", 1)[0]
    return cut.rstrip(" ,;:.") + ellipsis


def first_sentence(text, limit=240) -> str:
    parts = split_sentences(text)
    return clip_text(parts[0], limit) if parts else ""


def import_state(name: str) -> dict:
    """Report whether an optional module is importable without importing it."""
    try:
        spec = importlib.util.find_spec(name)
    except Exception:
        spec = None
    return {"available": spec is not None}


def find_executable(names, env_names=(), extra_paths=()):
    for env_name in env_names:
        val = os.environ.get(env_name)
        if val and Path(val).exists():
            return str(Path(val))
    for name in names:
        hit = shutil.which(name)
        if hit:
            return hit
    for p in extra_paths:
        if Path(p).exists():
            return str(p)
    return None


def run_command(cmd, timeout=300, cwd=None, env=None):
    """Run a command without shell=True; returns a JSON-friendly result."""
    try:
        proc = subprocess.run(
            [str(x) for x in cmd],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            cwd=str(cwd) if cwd else None,
            env=env,
            timeout=timeout,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        return {
            "ok": proc.returncode == 0,
            "returncode": proc.returncode,
            "stdout": proc.stdout[-4000:],
            "stderr": proc.stderr[-4000:],
            "cmd": [str(x) for x in cmd],
        }
    except subprocess.TimeoutExpired as exc:
        return {"ok": False, "returncode": None, "stdout": "", "stderr": "timeout: %s" % exc, "cmd": [str(x) for x in cmd]}
    except Exception as exc:
        return {"ok": False, "returncode": None, "stdout": "", "stderr": "%s: %s" % (type(exc).__name__, exc), "cmd": [str(x) for x in cmd]}


def environment_info(include_fonts=True) -> dict:
    exe = {
        "soffice": find_executable(
            ["soffice", "libreoffice"],
            env_names=("SOFFICE_BIN", "LIBREOFFICE_BIN"),
            extra_paths=(
                "C:/Program Files/LibreOffice/program/soffice.exe",
                "C:/Program Files (x86)/LibreOffice/program/soffice.exe",
                "/usr/bin/soffice",
                "/usr/bin/libreoffice",
                "/opt/libreoffice/program/soffice",
            ),
        ),
        "pdftoppm": find_executable(["pdftoppm"]),
        "pdftotext": find_executable(["pdftotext"]),
        "fc_list": find_executable(["fc-list"]),
    }
    libs = {
        "fitz": import_state("fitz")["available"] or import_state("pymupdf")["available"],
        "pypdf": import_state("pypdf")["available"],
        "pdfplumber": import_state("pdfplumber")["available"],
        "pptx": import_state("pptx")["available"],
        "PIL": import_state("PIL")["available"],
        "lxml": import_state("lxml")["available"],
        "reportlab": import_state("reportlab")["available"],
        "matplotlib": import_state("matplotlib")["available"],
    }
    info = {
        "python": sys.version.split()[0],
        "executable": sys.executable,
        "platform": platform.platform(),
        "libraries": libs,
        "executables": exe,
    }
    if include_fonts:
        info["font_count"] = None
        if exe.get("fc_list"):
            res = run_command([exe["fc_list"], ":lang=en", "family"], timeout=20)
            if res["ok"]:
                info["font_count"] = len([x for x in res["stdout"].splitlines() if x.strip()])
    return info


def make_issue(code, severity, message, slide=None, detail=None) -> dict:
    issue = {"code": code, "severity": severity, "message": message}
    if slide is not None:
        issue["slide"] = slide
    if detail is not None:
        issue["detail"] = detail
    return issue


def selftest_common() -> int:
    checks = []

    def check(name, fn):
        try:
            fn()
            checks.append((name, True, ""))
        except Exception as exc:
            checks.append((name, False, "%s: %s" % (type(exc).__name__, exc)))

    def t_split():
        s = "The value was 12.5 mg/L (Fig. 2). It increased by 3.1%. We did not test this."
        parts = split_sentences(s)
        assert len(parts) == 3, parts
        assert parts[0].endswith("(Fig. 2).")
        assert split_sentences("e.g. this stays together. Then split.")[0] == "e.g. this stays together."

    def t_norm():
        assert norm_match("A  B\nC") == "abc"
        assert is_cjk("这是中文论文摘要")
        assert not is_cjk("This is an English abstract")

    def t_json():
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "x.json"
            save_json(p, {"a": 1, "b": "中文"})
            assert load_json(p)["b"] == "中文"
            assert "b" in p.read_text(encoding="utf-8")

    def t_clip():
        assert clip_text("one two three four", 12).endswith("...")
        assert clip_text("short", 12) == "short"

    def t_env():
        e = environment_info(include_fonts=False)
        assert "libraries" in e and "executables" in e

    for name, fn in [
        ("sentence splitter", t_split),
        ("text normalization", t_norm),
        ("json round trip", t_json),
        ("clip helper", t_clip),
        ("environment probe", t_env),
    ]:
        check(name, fn)

    failed = [c for c in checks if not c[1]]
    for name, ok, detail in checks:
        print(("PASS " if ok else "FAIL ") + name + ((" :: " + detail) if detail else ""))
    print("skill_common self-test: %d passed, %d failed" % (len(checks) - len(failed), len(failed)))
    return 1 if failed else 0


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="tfit shared utilities")
    parser.add_argument("--self-test", action="store_true", help="run built-in checks and exit")
    parser.add_argument("--version", action="store_true", help="print version and exit")
    args = parser.parse_args(argv)
    if args.version:
        print("%s %s" % (TOOL_NAME, VERSION))
        return 0
    if args.self_test:
        return selftest_common()
    parser.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
