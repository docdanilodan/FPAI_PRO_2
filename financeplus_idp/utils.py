from __future__ import annotations

from pathlib import Path
import hashlib
import os
import re
import shutil
import unicodedata
from datetime import datetime
from typing import Iterable

from .config import MONTHS_IT

def now_iso() -> str:
    return datetime.now().replace(microsecond=0).isoformat()

def sha256_file(path: str | Path, chunk_size: int = 1024 * 1024) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(chunk_size), b""):
            h.update(chunk)
    return h.hexdigest()

def normalize_spaces(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()

def strip_accents(text: str) -> str:
    text = unicodedata.normalize("NFKD", text or "")
    return "".join(c for c in text if not unicodedata.combining(c))

def slugify(value: str, max_len: int = 110, fallback: str = "SENZA_NOME") -> str:
    value = strip_accents(str(value or fallback)).upper()
    value = value.replace("&", " E ")
    value = re.sub(r"[^\w\-. ]+", " ", value, flags=re.UNICODE)
    value = re.sub(r"\s+", "_", value).strip("._- ")
    value = re.sub(r"_+", "_", value)
    if not value:
        value = fallback
    return value[:max_len].strip("._- ")

def safe_filename(value: str, max_len: int = 180) -> str:
    name = slugify(value, max_len=max_len, fallback="DOCUMENTO")
    return name or "DOCUMENTO"

def month_folder_from_date(dt: datetime | None = None) -> str:
    dt = dt or datetime.now()
    return f"{MONTHS_IT[dt.month - 1]} {dt.year}"

def ddmmyyyy(dt: datetime | None = None) -> str:
    dt = dt or datetime.now()
    return dt.strftime("%d-%m-%Y")

def parse_date_any(value: str | None) -> datetime | None:
    if not value:
        return None
    value = value.strip()
    patterns = [
        "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y",
        "%Y-%m-%d", "%Y/%m/%d",
        "%d/%m/%y", "%d-%m-%y",
    ]
    for fmt in patterns:
        try:
            d = datetime.strptime(value, fmt)
            if d.year < 100:
                d = d.replace(year=2000 + d.year)
            return d
        except Exception:
            pass
    return None

def unique_path(path: str | Path) -> Path:
    path = Path(path)
    if not path.exists():
        return path
    stem, suffix = path.stem, path.suffix
    parent = path.parent
    i = 2
    while True:
        candidate = parent / f"{stem}_{i}{suffix}"
        if not candidate.exists():
            return candidate
        i += 1

def copy_file_unique(src: str | Path, dst: str | Path) -> Path:
    dst = unique_path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)
    return dst

def human_bytes(n: int | float | None) -> str:
    if n is None:
        return "0 B"
    n = float(n)
    for unit in ["B", "KB", "MB", "GB", "TB"]:
        if n < 1024:
            return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} PB"

def text_signature(text: str, limit: int = 4000) -> str:
    import hashlib
    compact = normalize_spaces(strip_accents(text or "").lower())[:limit]
    return hashlib.sha256(compact.encode("utf-8", errors="ignore")).hexdigest()
