"""Small dependency-free helpers shared by the SlideLedger tools."""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path


def now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def read_json(path) -> object:
    p = Path(path)
    with p.open("r", encoding="utf-8-sig") as fh:
        return json.load(fh)


def write_json(path, data, indent: int = 2) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=indent, allow_nan=False)
        fh.write("\n")
    os.replace(tmp, p)


def write_text(path, text: str) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    os.replace(tmp, p)


def read_text(path) -> str:
    return Path(path).read_text(encoding="utf-8-sig", errors="replace")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path) -> str:
    h = hashlib.sha256()
    with Path(path).open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def file_record(path) -> dict:
    p = Path(path)
    return {
        "path": str(p),
        "name": p.name,
        "bytes": p.stat().st_size,
        "sha256": sha256_file(p),
    }


def norm_space(text) -> str:
    if text is None:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip()


def normalize_for_match(text) -> str:
    """Normalize whitespace, soft hyphens and common typographic variants."""
    s = str(text or "")
    s = s.replace("\u00ad", "")
    s = s.replace("\ufb01", "fi").replace("\ufb02", "fl")
    s = s.replace("\u2019", "'").replace("\u2018", "'")
    s = s.replace("\u201c", '"').replace("\u201d", '"')
    s = s.replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    s = s.replace("\u00a0", " ")
    # remove end-of-line hyphenation, then whitespace
    s = re.sub(r"-\s*\n\s*", "", s)
    s = re.sub(r"\s+", " ", s)
    s = s.replace(" ", "")
    return s.lower()


def text_units(text) -> float:
    """Approximate relative width: CJK/full-width characters are ~1, Latin ~0.55."""
    total = 0.0
    for ch in str(text or ""):
        o = ord(ch)
        if ch == "\t":
            total += 2.0
        elif ch in "\r\n":
            continue
        elif (0x4E00 <= o <= 0x9FFF or 0x3400 <= o <= 0x4DBF or
              0x3000 <= o <= 0x303F or 0xFF00 <= o <= 0xFF60 or
              0x2E80 <= o <= 0x2FDF or 0x20000 <= o <= 0x2FA1F):
            total += 1.0
        elif o < 128:
            total += 0.55 if ch not in "ilI.,:;'|! " else 0.28
        else:
            total += 0.70
    return total


def estimate_lines(text, width_pt: float, size_pt: float) -> int:
    if not str(text).strip():
        return 1
    width_pt = max(20.0, float(width_pt))
    size_pt = max(4.0, float(size_pt))
    capacity = width_pt / size_pt
    units = text_units(text)
    return max(1, int((units + capacity * 0.92) // capacity))


def parse_page_ranges(spec):
    """Accept '1,3,5-7' and return a sorted list of 1-based page numbers."""
    if spec is None or str(spec).strip() == "":
        return []
    out = []
    for part in str(spec).split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            out.extend(range(int(a), int(b) + 1))
        else:
            out.append(int(part))
    return sorted(dict.fromkeys(out))


def find_executable(names, extra_paths=()):
    names = [names] if isinstance(names, str) else list(names)
    for name in names:
        found = shutil.which(name)
        if found:
            return found
    for extra in extra_paths:
        for name in names:
            p = Path(extra) / name
            if p.is_file():
                return str(p)
    return None


def _stable_cmd(cmd):
    """A command list with volatile temp paths collapsed.

    Render commands carry absolute temp paths (``%TEMP%\\slide-ppt-xxxx``) that
    differ on every run. Keeping them would make a rerun look "unstable" even
    when the output is identical, so the temp segment is normalised out. The
    executable and its real arguments are untouched.
    """
    import re as _re
    import tempfile as _tempfile
    tmp_root = _tempfile.gettempdir()
    out = []
    for part in cmd:
        s = str(part)
        if tmp_root and tmp_root in s:
            s = s.replace(tmp_root, "<tmp>")
        s = _re.sub(r"slide-(?:ppt|lo|png)-\w+", "slide-<tmp>", s)
        out.append(s)
    return out


def run_cmd(cmd, cwd=None, timeout=600, env=None):
    """Run a command and return a result dict; never raises for a failed process."""
    full_env = os.environ.copy()
    if env:
        full_env.update({k: str(v) for k, v in env.items() if v is not None})
    kwargs = dict(cwd=str(cwd) if cwd else None, env=full_env, timeout=timeout,
                  stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                  encoding="utf-8", errors="replace")
    if os.name == "nt":
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        cp = subprocess.run(cmd, **kwargs)
        return {
            "ok": cp.returncode == 0,
            "returncode": cp.returncode,
            "stdout": cp.stdout or "",
            "stderr": cp.stderr or "",
            "cmd": _stable_cmd([str(x) for x in cmd]),
        }
    except FileNotFoundError as exc:
        return {"ok": False, "returncode": 127, "stdout": "", "stderr": str(exc),
                "cmd": _stable_cmd([str(x) for x in cmd])}
    except subprocess.TimeoutExpired as exc:
        return {"ok": False, "returncode": 124, "stdout": str(exc.stdout or ""),
                "stderr": f"timeout after {timeout}s", "cmd": _stable_cmd([str(x) for x in cmd])}


def rel_to(path, base) -> str:
    try:
        return str(Path(path).resolve().relative_to(Path(base).resolve())).replace("\\", "/")
    except Exception:
        return str(Path(path).resolve()).replace("\\", "/")


def as_list(value):
    if value is None:
        return []
    if isinstance(value, list):
        return value
    return [value]


def slugify(text, fallback="case") -> str:
    s = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff._-]+", "_", str(text or "")).strip("_")
    return (s[:60] or fallback)


def deep_find_first(obj, key_terms):
    """Find the first scalar whose key contains one of key_terms (case-insensitive)."""
    terms = [t.lower() for t in key_terms]
    stack = [(obj, "")]
    while stack:
        cur, path = stack.pop(0)
        if isinstance(cur, dict):
            for k, v in cur.items():
                kp = f"{path}.{k}" if path else str(k)
                if any(t in str(k).lower() for t in terms) and not isinstance(v, (dict, list)):
                    return v, kp
                stack.append((v, kp))
        elif isinstance(cur, list):
            for i, v in enumerate(cur):
                stack.append((v, f"{path}[{i}]"))
    return None, None


def deep_find_paths(obj, key_terms):
    terms = [t.lower() for t in key_terms]
    found = []
    stack = [(obj, "")]
    while stack:
        cur, path = stack.pop(0)
        if isinstance(cur, dict):
            for k, v in cur.items():
                kp = f"{path}.{k}" if path else str(k)
                if any(t in str(k).lower() for t in terms) and not isinstance(v, (dict, list)):
                    found.append((kp, v))
                stack.append((v, kp))
        elif isinstance(cur, list):
            for i, v in enumerate(cur):
                stack.append((v, f"{path}[{i}]"))
    return found


def ensure_empty_dir(path) -> Path:
    p = Path(path)
    if p.exists() and any(p.iterdir()):
        raise RuntimeError(f"output directory is not empty: {p} (use a new version directory)")
    p.mkdir(parents=True, exist_ok=True)
    return p


def zip_ok(path) -> bool:
    import zipfile
    try:
        with zipfile.ZipFile(path) as zf:
            return zf.testzip() is None
    except Exception:
        return False


def print_json(data):
    sys.stdout.write(json.dumps(data, ensure_ascii=False, indent=2) + "\n")
