"""Shared utilities for the evidence-anchored academic slide skill."""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable


def now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def ensure_dir(path: str | os.PathLike[str]) -> Path:
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p


def sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8", errors="replace")).hexdigest()


def sha256_file(path: str | os.PathLike[str]) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def write_json(path: str | os.PathLike[str], data: Any) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    return p


def read_json(path: str | os.PathLike[str], default: Any = None) -> Any:
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception:
        return default


def write_text(path: str | os.PathLike[str], text: str) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(text, encoding="utf-8")
    return p


def safe_filename(name: str, default: str = "file") -> str:
    base = Path(str(name or "")).name
    base = re.sub(r"[^\w.\-()\u4e00-\u9fff]+", "_", base, flags=re.UNICODE).strip("._")
    return base or default


def safe_slug(text: str, max_len: int = 60) -> str:
    slug = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "-", str(text or "")).strip("-")
    return (slug or "item")[:max_len]


def normalize_ws(text: str) -> str:
    s = re.sub(r"\s+", " ", str(text or "")).strip()
    # PDF line breaks inside CJK prose should not become visible spaces.
    s = re.sub(r"(?<=[\u3400-\u9fff])\s+(?=[\u3400-\u9fff])", "", s)
    return s


def clip_text(text: str, limit: int = 180, ellipsis: str = "…") -> str:
    text = normalize_ws(text)
    if len(text) <= limit:
        return text
    cut = text[: max(0, limit - len(ellipsis))]
    if " " in cut and not is_cjk(cut[-20:]):
        cut = cut.rsplit(" ", 1)[0]
    return cut.rstrip(" ,;:，；：") + ellipsis


def is_cjk(text: str) -> bool:
    return bool(re.search(r"[\u3400-\u9fff]", str(text or "")))


def guess_language(text: str) -> str:
    sample = str(text or "")[:5000]
    cjk = len(re.findall(r"[\u3400-\u9fff]", sample))
    latin = len(re.findall(r"[A-Za-z]", sample))
    if cjk >= max(20, latin * 0.25):
        return "zh"
    return "en"


def split_sentences(text: str) -> list[str]:
    """Split prose into sentences without breaking decimals or common abbreviations."""
    text = normalize_ws(text)
    if not text:
        return []
    protected = text
    for abbr in (
        "e.g.", "i.e.", "et al.", "Fig.", "Figs.", "Eq.", "Ref.", "vs.", "approx.",
        "Dr.", "Prof.", "Mr.", "Ms.", "No.", "Vol.", "pp.", "cf.", "ca.",
    ):
        protected = protected.replace(abbr, abbr.replace(".", "<DOT>"))
    protected = re.sub(r"(\d)\.(\d)", r"\1<DOT>\2", protected)
    parts = re.split(r"(?<=[.!?。！？])\s*(?=[A-Z0-9\u3400-\u9fff(\[])", protected)
    out = []
    for part in parts:
        part = part.replace("<DOT>", ".").strip()
        if part:
            out.append(part)
    return out


_NUM_RE = re.compile(
    r"(?<![\w.])[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:\s*(?:%|‰|°C|℃|K|Pa|kPa|MPa|GPa|nm|μm|µm|mm|cm|m|km|ms|s|min|h|Hz|kHz|MHz|GHz|eV|keV|MeV|GeV|mol|mM|μM|nM|×|x))?(?!\w|\.\d)"
)


def extract_number_tokens(text: str) -> list[str]:
    """Extract numeric tokens while ignoring slide numbers in common labels."""
    tokens = []
    for m in _NUM_RE.finditer(str(text or "")):
        token = normalize_ws(m.group(0))
        if token and token not in tokens:
            tokens.append(token)
    return tokens


def normalize_number_token(token: str) -> str:
    return normalize_ws(token).replace(",", "")


def number_present(token: str, corpus: str) -> bool:
    if not token:
        return True
    t = normalize_ws(token)
    c = normalize_ws(corpus)
    if t in c:
        return True
    # Tolerate Unicode minus and spacing variants.
    alt = t.replace("−", "-").replace("–", "-").replace(" ", "")
    c2 = c.replace("−", "-").replace("–", "-").replace(" ", "")
    return alt in c2


def find_executable(*names: str) -> str | None:
    for name in names:
        if not name:
            continue
        found = shutil.which(name)
        if found:
            return found
        p = Path(name)
        if p.exists():
            return str(p)
    return None


def run_command(
    cmd: list[str],
    cwd: str | os.PathLike[str] | None = None,
    timeout: int = 180,
    env: dict[str, str] | None = None,
) -> dict[str, Any]:
    started = time.time()
    try:
        proc = subprocess.run(
            cmd,
            cwd=str(cwd) if cwd else None,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            env=env,
        )
        return {
            "ok": proc.returncode == 0,
            "returncode": proc.returncode,
            "stdout": proc.stdout,
            "stderr": proc.stderr,
            "elapsed_s": round(time.time() - started, 2),
            "cmd": cmd,
        }
    except subprocess.TimeoutExpired as exc:
        return {
            "ok": False,
            "returncode": -1,
            "stdout": exc.stdout or "",
            "stderr": f"timeout after {timeout}s",
            "elapsed_s": round(time.time() - started, 2),
            "cmd": cmd,
        }
    except Exception as exc:
        return {
            "ok": False,
            "returncode": -2,
            "stdout": "",
            "stderr": str(exc),
            "elapsed_s": round(time.time() - started, 2),
            "cmd": cmd,
        }


class Logger:
    """Small append-only run log; never logs environment variables or tokens."""

    def __init__(self, path: str | os.PathLike[str] | None = None):
        self.path = Path(path) if path else None
        if self.path:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            self.path.write_text("", encoding="utf-8")

    def log(self, event: str, message: str = "", **fields: Any) -> None:
        rec = {"ts": now_iso(), "event": event, "message": message}
        rec.update({k: v for k, v in fields.items() if v is not None})
        line = json.dumps(rec, ensure_ascii=False, default=str)
        if self.path:
            with open(self.path, "a", encoding="utf-8") as fh:
                fh.write(line + "\n")
        print(line, flush=True)


def list_files(root: str | os.PathLike[str]) -> list[Path]:
    root = Path(root)
    if not root.exists():
        return []
    if root.is_file():
        return [root]
    out = []
    for p in sorted(root.rglob("*")):
        if p.is_file() and ".git" not in p.parts:
            out.append(p)
    return out


def guess_media_type(path: str | os.PathLike[str]) -> str:
    ext = Path(path).suffix.lower()
    mapping = {
        ".pdf": "application/pdf",
        ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        ".potx": "application/vnd.openxmlformats-officedocument.presentationml.template",
        ".ppt": "application/vnd.ms-powerpoint",
        ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".doc": "application/msword",
        ".md": "text/markdown",
        ".txt": "text/plain",
        ".json": "application/json",
        ".csv": "text/csv",
        ".tsv": "text/tab-separated-values",
        ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".svg": "image/svg+xml",
        ".tex": "text/x-tex",
    }
    return mapping.get(ext, "application/octet-stream")


def relative_to(path: str | os.PathLike[str], base: str | os.PathLike[str]) -> str:
    try:
        return str(Path(path).resolve().relative_to(Path(base).resolve())).replace("\\", "/")
    except Exception:
        return str(path).replace("\\", "/")


def copy_file(src: str | os.PathLike[str], dst: str | os.PathLike[str]) -> Path:
    dst = Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    if Path(src).resolve() != dst.resolve():
        shutil.copy2(src, dst)
    return dst


# ---------------------------------------------------------------------------
# Font discovery
# ---------------------------------------------------------------------------

_FONT_CACHE: dict[str, Any] | None = None

_FONT_EXTENSIONS = {".ttf", ".otf", ".ttc", ".otc"}

_KNOWN_ALIASES = {
    "microsoftyahei": ["msyh", "microsoft yahei", "微软雅黑"],
    "simsun": ["simsun", "宋体", "nsimsun"],
    "simhei": ["simhei", "黑体"],
    "notosanscjksc": ["noto sans cjk sc", "notosanscjk", "source han sans"],
    "notoserifcjksc": ["noto serif cjk sc", "notoserifcjk"],
    "arial": ["arial", "liberation sans"],
    "helvetica": ["helvetica", "arial", "liberation sans"],
    "calibri": ["calibri", "carlito", "liberation sans"],
    "timesnewroman": ["times new roman", "liberation serif", "tinos"],
}


def _norm_font(name: str) -> str:
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", str(name or "").lower())


def _scan_fonts() -> dict[str, Any]:
    global _FONT_CACHE
    if _FONT_CACHE is not None:
        return _FONT_CACHE

    names: set[str] = set()
    files: set[str] = set()

    # fc-list is the most reliable cross-platform discovery route when available.
    fc = find_executable("fc-list")
    if fc:
        res = run_command([fc, ":", "family", "file"], timeout=30)
        if res["ok"]:
            for line in res["stdout"].splitlines():
                if ":" not in line:
                    continue
                file_part, rest = line.split(":", 1)
                files.add(file_part.strip())
                # fc-list output: file: Family1,Family2:style
                family_part = rest.rsplit(":", 1)[0] if ":" in rest else rest
                for family in family_part.split(","):
                    if family.strip():
                        names.add(family.strip())

    dirs = []
    if os.name == "nt":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        dirs += [Path(windir) / "Fonts", Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"]
    else:
        dirs += [
            Path("/usr/share/fonts"),
            Path("/usr/local/share/fonts"),
            Path.home() / ".fonts",
            Path.home() / ".local/share/fonts",
        ]

    for d in dirs:
        try:
            if not d.exists():
                continue
            for p in d.rglob("*"):
                if p.suffix.lower() in _FONT_EXTENSIONS:
                    files.add(str(p))
                    names.add(p.stem)
        except Exception:
            pass

    _FONT_CACHE = {"names": sorted(names), "files": sorted(files), "normalized": {_norm_font(n) for n in names}}
    return _FONT_CACHE


def font_available(font_name: str) -> bool:
    """Return True when a font family is exact-matched or has a documented alias."""
    if not font_name or font_name.startswith("+"):
        return True
    cache = _scan_fonts()
    key = _norm_font(font_name)
    if not key:
        return True
    if key in cache["normalized"]:
        return True
    for alias in _KNOWN_ALIASES.get(key, []):
        if _norm_font(alias) in cache["normalized"]:
            return True
    return False


def fallback_font(prefer_cjk: bool = False) -> str:
    cache = _scan_fonts()
    candidates = []
    if prefer_cjk:
        candidates = [
            "Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC", "WenQuanYi Micro Hei",
            "Microsoft YaHei", "SimHei", "SimSun", "PingFang SC", "Arial Unicode MS",
        ]
    else:
        candidates = [
            "Aptos", "Calibri", "Arial", "Liberation Sans", "DejaVu Sans", "Microsoft YaHei", "SimHei",
        ]
    for c in candidates:
        if _norm_font(c) in cache["normalized"]:
            return c
    # Any font whose name suggests CJK if requested, else first font file stem.
    if prefer_cjk:
        for n in cache["names"]:
            if _norm_font(n) in cache["normalized"] and re.search(r"cjk|han|hei|song|ming|kai|yahei|sim", n, re.I):
                return n
    return cache["names"][0] if cache["names"] else ("Arial" if not prefer_cjk else "Noto Sans CJK SC")


def font_inventory() -> dict[str, Any]:
    cache = _scan_fonts()
    return {"count": len(cache["names"]), "sample": cache["names"][:80], "files_sample": cache["files"][:30]}


def parse_bool(value: Any, default: bool = False) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return bool(value)
    s = str(value).strip().lower()
    if s in {"1", "true", "yes", "y", "on"}:
        return True
    if s in {"0", "false", "no", "n", "off"}:
        return False
    return default


def as_int(value: Any, default: int | None = None) -> int | None:
    try:
        if isinstance(value, bool):
            return default
        if isinstance(value, (int, float)):
            return int(value)
        m = re.search(r"\d+", str(value))
        return int(m.group(0)) if m else default
    except Exception:
        return default


def unique_preserve(items: Iterable[Any]) -> list[Any]:
    seen = set()
    out = []
    for item in items:
        key = json.dumps(item, sort_keys=True, ensure_ascii=False, default=str) if isinstance(item, (dict, list)) else str(item)
        if key not in seen:
            seen.add(key)
            out.append(item)
    return out
